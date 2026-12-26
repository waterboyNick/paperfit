"""One local interface for Agent workflows. No model APIs or document uploads."""
from __future__ import annotations

import argparse
from copy import deepcopy
import json
import sys
from pathlib import Path

from . import runtime

def emit(value):
    print(json.dumps(value, ensure_ascii=False, indent=2))

def read_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8"))

def output_path(path):
    path = Path(path).expanduser().resolve()
    if path.suffix.lower() != ".docx":
        raise ValueError("输出必须是 .docx 文件。")
    if path.exists():
        raise ValueError("输出文件已存在。为保护原件，请使用新文件名。")
    path.parent.mkdir(parents=True, exist_ok=True)
    return path

def publish(staged, out):
    if out.exists():
        raise ValueError("输出文件已存在，请使用新文件名。")
    staged.replace(out)


def _plain_block_text(block):
    """Return text from a legacy block without changing the authored object."""
    content = block.get("content", "") if isinstance(block, dict) else ""
    if isinstance(content, str):
        return content.strip()
    if isinstance(content, list):
        return "".join(x if isinstance(x, str) else "" for x in content).strip()
    return ""


def _is_course_cover_field(value):
    value = value.strip().lower()
    labels = (
        "课程", "course", "学号", "student id", "指导教师", "supervisor",
        "作者", "author", "日期", "date", "学院", "院系", "专业",
        "student number", "advisor",
    )
    return any(value.startswith(label) for label in labels)


def _apply_builtin_contract(spec, selected):
    """Apply semantic rules that distinguish the three first-party templates.

    The Agent may supply a thesis configuration produced from a course draft.
    Built-ins are responsible for choosing which front matter belongs to the
    requested genre. The source object is deep-copied so the manuscript JSON is
    never rewritten.
    """
    result = deepcopy(spec)
    template_id = selected["id"]
    thesis = result.get("thesis")
    if isinstance(thesis, dict):
        cover = dict(thesis.get("cover") or {})
        fields = list(cover.get("fields") or [])
        if template_id == "cn-report":
            # A course report may retain course and student attribution, while
            # its Chinese front matter remains the only abstract by default.
            thesis.pop("abstract_en", None)
        elif template_id == "cn-paper":
            # Academic papers do not inherit assignment metadata. Keep only an
            # explicit author/affiliation field when the source supplied one.
            cover["label"] = "学术论文"
            cover["fields"] = [
                row for row in fields
                if isinstance(row, dict)
                and any(str(row.get("label", "")).strip().startswith(x)
                        for x in ("作者", "Author", "作者单位", "Affiliation", "单位"))
            ]
            cover.pop("date", None)
            cover.pop("institution", None)
            thesis["cover"] = cover
        elif template_id == "en-paper":
            # English papers use their English abstract and never get a course
            # cover. Authors or affiliations must be explicit in the source.
            cover["label"] = "Academic Paper"
            cover["fields"] = [
                row for row in fields
                if isinstance(row, dict)
                and any(str(row.get("label", "")).strip().lower().startswith(x)
                        for x in ("author", "authors", "affiliation"))
            ]
            cover.pop("date", None)
            cover.pop("institution", None)
            thesis["cover"] = cover
            thesis.pop("abstract", None)
        result["thesis"] = thesis

    # Legacy structured manuscripts sometimes put front matter in blocks. Only
    # inspect the leading block run, so body paragraphs with the same words are
    # never removed.
    blocks = result.get("blocks")
    if isinstance(blocks, list):
        filtered = []
        before_body = True
        for block in blocks:
            if not isinstance(block, dict):
                filtered.append(block)
                continue
            if block.get("type") == "heading":
                before_body = False
            if before_body and block.get("type") == "paragraph":
                text = _plain_block_text(block)
                style = block.get("style", "body")
                if template_id == "cn-report" and style in {"abstract", "keywords"}:
                    if text.lower().startswith(("abstract", "keywords:")) or "英文摘要" in text:
                        continue
                if template_id == "en-paper" and style in {"abstract", "keywords"}:
                    if any("\u4e00" <= char <= "\u9fff" for char in text):
                        continue
                if template_id == "en-paper" and _is_course_cover_field(text):
                    continue
            filtered.append(block)
        result["blocks"] = filtered
    return result

def build_document(source, out, *, template=None, builtin=False, builtin_template=None, metadata=None, csl=None, citation_style=None, root=None):
    from . import bibliography, crossref_gate, released_math, style_extraction, templates, word_engine
    source = Path(source).expanduser().resolve()
    out = output_path(out)
    spec = read_json(source)
    if not isinstance(spec, dict):
        raise ValueError("文稿输入必须是结构化 JSON 对象。")
    spec.setdefault("schema_version", "2.0")
    spec.setdefault("profile", "CN_REPORT")
    selected_builtin = None
    if builtin_template is not None or builtin:
        from . import templates as template_catalog
        selected = template_catalog.builtin_template(builtin_template or "cn-report")
        if template is not None:
            raise ValueError("内置模板与项目模板不能同时使用。")
        builtin = True
        selected_builtin = selected
        spec["profile"] = selected["profile"]
        spec = _apply_builtin_contract(spec, selected)
    if citation_style is not None:
        if csl is not None:
            raise ValueError("请选择内置引文样式或自定义 CSL，不能同时使用。")
        csl = bibliography.registered_style(citation_style)
    if (metadata is None) != (csl is None):
        raise ValueError("使用 CSL 排版时请同时提供文献元数据和 CSL 样式。")
    if "thesis" in spec:
        from . import thesis
        thesis.validate(spec["thesis"], spec)
    bib_report = None
    if metadata is not None:
        spec, bib_report = bibliography.prepare(spec, metadata, csl)
        bib_report["registered_style"] = citation_style
    name = None if builtin else (template or templates.default_name(root))
    learned = templates.get(name, root) if name else None
    if learned and "thesis_plan" in learned:
        from . import thesis_plan
        thesis_plan.validate(learned["thesis_plan"])
        if "thesis" not in spec:raise ValueError("此模板需要完整 thesis 文稿，不能按普通报告生成。")
    if learned and "thesis_layout" in learned:
        from . import thesis_layout
        thesis_layout.validate_layout(learned["thesis_layout"])
    with runtime.staging(out.parent) as td:
        base = Path(td) / "base.docx"
        final = Path(td) / "final.docx"
        report = word_engine.build(spec, source.parent, base)
        if learned:
            layout = style_extraction.apply(base, learned["profile"], final, page_mode="reference")
            if "role_provenance" in learned:
                sources=learned["role_provenance"]
                layout["role_provenance"]={k:sources[k] for k in layout["roles_applied"] if k in sources}
                layout["unconfirmed_roles_used"]=[k for k in layout["roles_applied"] if sources.get(k,{}).get("status","UNCONFIRMED_FALLBACK")=="UNCONFIRMED_FALLBACK"]
                layout["scope_note"]="Approved typography on the generated body before any thesis assembly; no learned school-specific front matter, grid, or list definitions."
            gate = crossref_gate.require_complete(final)
            if report["equations"]:
                released_math.validate_docx(final, report["equations"])
            staged = final
        else:
            layout = None
            gate = report["cross_reference_audit"]
            staged = base
        thesis_report = None
        if "thesis" in spec:
            assembled = Path(td) / "thesis.docx"
            thesis_report = thesis.assemble(staged, assembled, spec, report["equations"], plan=learned.get("thesis_plan") if learned else None, profile=learned["profile"] if learned else None, source_base=source.parent)
            gate = thesis_report["cross_reference_audit"]
            staged = assembled
            if learned and "thesis_layout" in learned:
                styled_thesis = Path(td) / "styled-thesis.docx"
                thesis_report["learned_layout"] = thesis_layout.apply(assembled, styled_thesis, learned["thesis_layout"], cover_fields=spec["thesis"]["cover"].get("fields", []))
                thesis_report["sections"] = ["cover", "front_" + learned["thesis_layout"]["page_formats"][1], "body_decimal"]
                gate = crossref_gate.require_complete(styled_thesis)
                thesis_report["cross_reference_audit"] = gate
                if report["equations"]:
                    released_math.validate_docx(styled_thesis, report["equations"])
                staged = styled_thesis
        publish(staged, out)
    return {
        "status": "PASS", "output": str(out),
        "template": selected_builtin["id"] if selected_builtin else name,
        "template_name": selected_builtin["name"] if selected_builtin else name,
        "template_kind": "builtin" if selected_builtin else ("learned" if name else "none"),
        "template_contract": selected_builtin.get("contract") if selected_builtin else None,
        "word_profile": spec["profile"],
        "scope": "structured generation; learned template requires visual review",
        "word": {k:v for k,v in report.items() if k != "formula_manifest"},
        "layout": layout, "cross_reference_audit": gate,
        "bibliography_formatting": bib_report, "thesis": thesis_report, "desktop_word": "NOT_RUN",
    }

def math_document(source, out):
    from . import released_math
    out = output_path(out)
    cases = read_json(source)
    if not isinstance(cases, list) or not cases:
        raise ValueError("公式输入需要非空的 JSON 数组。")
    backend = released_math.require_backend()
    with runtime.staging(out.parent) as td:
        donor = Path(td) / "donor.docx"
        staged = Path(td) / "equations.docx"
        render_report = runtime.math_collection(cases, donor)
        released_math.normalize_collection_preview(donor, staged, len(cases))
        publish(staged, out)
    return {"status": "PASS", "output": str(out), "equations": len(cases),
            "backend": backend.__version__, "math_rendering": render_report, "desktop_mathtype": "NOT_RUN"}

def audit_document(path):
    from . import crossref_gate, style_extraction
    path = Path(path)
    pack = style_extraction.package(path)
    doc = style_extraction.xml(pack["word/document.xml"])
    ole = doc.xpath('//*[local-name()="OLEObject"]')
    omml = doc.xpath('//*[local-name()="oMath"]')
    crossrefs = crossref_gate.audit(path)
    from . import visual_preflight
    layout_risks=visual_preflight.check_document(path)
    return {
        "status": "BLOCKED" if layout_risks["issues"] else crossrefs["status"], "layout_risk_audit":layout_risks, "scope": "main-story cross-references and object inventory only",
        "ole_objects": len(ole), "mathtype_prog_id": sum(x.get("ProgID") == "Equation.DSMT4" for x in ole),
        "omml": len(omml), "cross_reference_audit": crossrefs,
        "template_conformance": "NOT_CHECKED", "desktop_word": "NOT_RUN",
    }

def doctor(**kwargs):
    return runtime.doctor(**kwargs)

def self_test(with_math=False):
    from . import templates
    with runtime.staging() as td:
        p = Path(td)
        spec = {
            "profile":"CN_REPORT", "schema_version":"2.0", "title":"PaperFit 合成测试",
            "blocks":[{"type":"heading","level":1,"text":"研究概述"},
                      {"type":"paragraph","content":"本段仅用于测试排版引擎。这里使用足够长的合成文字检查正文字体、字号和段落格式，所有内容均为测试数据。"}],
        }
        if with_math:
            corpus = [*runtime.PROBES,
                      {"id":"integral", "latex":r"\int_a^b f(x)\,\mathrm{d}x"},
                      {"id":"sum", "latex":r"\sum_{i=1}^{n}{i^2}=\frac{n(n+1)(2n+1)}{6}"}]
            for case in corpus:
                spec["blocks"].append({"type":"equation","id":case["id"],"latex":case["latex"]})
            spec["blocks"].append({"type":"paragraph","content":["由式（",{"ref":"fraction"},"）可知。"]})
        src = p / "spec.json"
        src.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
        base = build_document(src, p/"reference.docx", builtin=True)
        learned = templates.learn(p/"reference.docx", "self_test", p/"local")
        templates.set_default("self_test", p/"local")
        result = build_document(src, p/"final.docx", root=p/"local")
        return {"status":"PASS", "build":base["status"], "template":learned["status"],
                "template_reuse":result["status"], "math_equations":result["word"]["equations"],
                "math_rendering":result["word"]["math_rendering"],
                "desktop_word":"NOT_RUN", "platform_skill_registration":"NOT_TESTED"}

def parser():
    p=argparse.ArgumentParser(prog="paperfit", description="PaperFit 本地 Word 排版工具（开发版）")
    sub=p.add_subparsers(dest="cmd", required=True)
    fc=sub.add_parser("finish-copy",help="复核并另存已排版副本")
    fc.add_argument("source",type=Path)
    fc.add_argument("--out",type=Path)
    fc.add_argument("--inspect",action="store_true")
    fc.add_argument("--clean-title",action="store_true")
    for key in ("original","reference","plan"):
        fc.add_argument("--"+key,type=Path)
    from . import layout_loop
    layout_loop.register(sub)
    fmt=sub.add_parser("format",help="将 DOCX 初稿排成新副本，默认使用内置中文格式")
    fmt.add_argument("source",type=Path)
    fmt.add_argument("--diagnose",action="store_true")
    fmt.add_argument("--decisions",type=Path)
    for option in ("out","reference","rules","fields","review"):
        fmt.add_argument("--"+option,type=Path)
    fmt.add_argument("--approved-image",action="append",default=[])
    fmt.add_argument("--preview",action="store_true")
    d=sub.add_parser("doctor")
    d.add_argument("--math",action="store_true")
    d.add_argument("--workspace",type=Path)
    d.add_argument("--output-dir",type=Path)
    d.add_argument("--template-dir",type=Path)
    st=sub.add_parser("self-test")
    st.add_argument("--math", action="store_true")
    t=sub.add_parser("template").add_subparsers(dest="action", required=True)
    learn=t.add_parser("learn")
    learn.add_argument("reference",type=Path)
    learn.add_argument("--name",required=True)
    learn.add_argument("--section",type=int)
    learn.add_argument("--review",type=Path)
    ri=t.add_parser("roles-inspect")
    ri.add_argument("reference",type=Path)
    rl=t.add_parser("roles-learn")
    rl.add_argument("reference",type=Path)
    rl.add_argument("--name",required=True)
    rl.add_argument("--review",required=True,type=Path)
    diagnose=t.add_parser("diagnose")
    diagnose.add_argument("reference",type=Path)
    bi=t.add_parser("body-inspect")
    bi.add_argument("reference",type=Path)
    bi.add_argument("--section",type=int,required=True)
    sections=t.add_parser("inspect")
    sections.add_argument("reference",type=Path)
    ti=t.add_parser("thesis-inspect")
    ti.add_argument("reference",type=Path)
    tl=t.add_parser("thesis-learn")
    tl.add_argument("reference",type=Path)
    tl.add_argument("--name",required=True)
    tl.add_argument("--review",required=True,type=Path)
    pi=t.add_parser("thesis-plan-inspect")
    pi.add_argument("reference",type=Path)
    tp=t.add_parser("thesis-plan")
    tp.add_argument("reference",type=Path)
    tp.add_argument("--base",required=True)
    tp.add_argument("--name",required=True)
    tp.add_argument("--review",required=True,type=Path)
    t.add_parser("list")
    show=t.add_parser("show")
    show.add_argument("name")
    default=t.add_parser("default")
    default.add_argument("name")
    b=sub.add_parser("build")
    b.add_argument("source",type=Path,help="structured manuscript JSON")
    b.add_argument("--out",required=True,type=Path)
    group=b.add_mutually_exclusive_group()
    group.add_argument("--template")
    group.add_argument("--builtin",action="store_true")
    b.add_argument("--builtin-template", choices=("cn-report", "cn-paper", "en-paper", "中文课程报告", "中文学术论文", "English Academic Paper"), help="选择内置模板目录中的模板")
    b.add_argument("--metadata",type=Path)
    styles=b.add_mutually_exclusive_group()
    styles.add_argument("--csl",type=Path)
    styles.add_argument("--citation-style",choices=("gbt7714-2015","gbt7714-2025"))
    job=sub.add_parser("run",help="Agent-facing structured manuscript job")
    job.add_argument("request",type=Path,help="Agent task request JSON")
    job.add_argument("--workspace",required=True,type=Path)
    job.add_argument("--out",type=Path)
    m=sub.add_parser("math")
    m.add_argument("source",type=Path)
    m.add_argument("--out",required=True,type=Path)
    i=sub.add_parser("inspect")
    i.add_argument("source",type=Path)
    r=sub.add_parser("reformat")
    r.add_argument("source",type=Path)
    r.add_argument("--out",required=True,type=Path)
    choice=r.add_mutually_exclusive_group()
    choice.add_argument("--template")
    choice.add_argument("--builtin",action="store_true",help="Use the built-in CN_REPORT without a reference")
    r.add_argument("--review",type=Path)
    r.add_argument("--page-layout",action="store_true")
    r.add_argument("--section",type=int)
    w=sub.add_parser("word-probe")
    w.add_argument("--workspace",required=True,type=Path)
    w.add_argument("--confirm-idle",action="store_true")
    w=sub.add_parser("word-finalize")
    w.add_argument("source",type=Path)
    w.add_argument("--out",required=True,type=Path)
    w.add_argument("--confirm-idle",action="store_true")
    w.add_argument("--check-edit",action="store_true")
    score=sub.add_parser("fidelity")
    score.add_argument("reference",type=Path)
    score.add_argument("output",type=Path)
    score.add_argument("locations",type=Path)
    req=sub.add_parser("requirements")
    req.add_argument("reference",type=Path)
    basis=req.add_mutually_exclusive_group()
    basis.add_argument("--packet",choices=("plain","hybrid"))
    basis.add_argument("--rules",type=Path)
    req.add_argument("--assembly",action="store_true")
    req.add_argument("--previous",type=Path)
    req.add_argument("--show-text",action="store_true")
    audit_rules=sub.add_parser("audit-rules")
    audit_rules.add_argument("reference",type=Path)
    audit_rules.add_argument("output",type=Path)
    basis=audit_rules.add_mutually_exclusive_group()
    basis.add_argument("--rules",type=Path)
    basis.add_argument("--expectations",type=Path)
    detect=sub.add_parser("auto-inspect")
    detect.add_argument("reference",type=Path)
    detect.add_argument("--rules",type=Path)
    detect.add_argument("--graphics-dir",type=Path)
    fit=sub.add_parser("auto-fit")
    fit.add_argument("reference",type=Path)
    fit.add_argument("source",type=Path)
    fit.add_argument("--rich",action="store_true",help="Use hybrid structure and reconstruct supported figures, notes and end matter")
    fit.add_argument("--preserve",action="store_true",help="Apply typography only, keeping existing structure and objects")
    fit.add_argument("--rules",type=Path)
    fit.add_argument("--fields",type=Path)
    fit.add_argument("--approved-image",action="append",default=[])
    fit.add_argument("--out",required=True,type=Path)
    fit.add_argument("--preview",action="store_true")
    fit.add_argument("--sheet",type=Path)
    al=sub.add_parser("align")
    al.add_argument("reference",type=Path)
    al.add_argument("source",type=Path)
    al.add_argument("--out",required=True,type=Path)
    al.add_argument("--numbering",choices=("keep","decimal3","decimal4","chinese4"),default="keep")
    al.add_argument("--sheet",type=Path)
    al.add_argument("--preview",action="store_true")
    pages=sub.add_parser("check-toc",help="核对排版稿目录，可另存为适合本机分页的副本")
    pages.add_argument("source",type=Path)
    pages.add_argument("--preview",action="store_true",help="与 --out 同时使用，保留同次核对的 PDF")
    other=pages.add_mutually_exclusive_group()
    other.add_argument("--pdf",type=Path)
    other.add_argument("--out",type=Path)
    a=sub.add_parser("audit")
    a.add_argument("source",type=Path)
    return p

def main(argv=None):
    # Keep JSON readable on Windows and with Agent stdout capture.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream,"reconfigure"):
            stream.reconfigure(encoding="utf-8",errors="backslashreplace")
    a=parser().parse_args(argv)
    try:
        if a.cmd=="format":
            from . import delivery
            result=delivery.run(a)
        elif a.cmd=="layout":
            from . import layout_loop
            result=layout_loop.run(a)
        elif a.cmd=="finish-copy":
            from . import finish_copy
            result=finish_copy.run(a)
        elif a.cmd=="check-toc":
            from .rich_fit import audit_toc
            result=audit_toc(a.source,a.pdf,out=a.out,preview=a.preview)
        elif a.cmd=="fidelity":
            from . import fidelity
            result=fidelity.score(a.reference,a.output,read_json(a.locations))
        elif a.cmd in ("auto-fit","auto-inspect","requirements","audit-rules"):
            from . import auto_fit
            result=auto_fit.run(a)
        elif a.cmd=="align":
            from .align import align
            result=align(a.reference,a.source,a.out,a.numbering,a.preview,a.sheet)
        elif a.cmd=="doctor":
            result=doctor(math=a.math,work_dir=a.workspace,output_dir=a.output_dir,template_dir=a.template_dir)
        elif a.cmd=="self-test":
            result=self_test(a.math)
        elif a.cmd=="template":
            from . import templates, style_extraction
            if a.action=="learn":
                if a.review:
                    from . import template_diagnosis
                    review=read_json(a.review)
                    if a.section is not None and a.section!=review.get("section"):
                        raise ValueError("分节参数与审阅映射不一致。")
                    result=template_diagnosis.reviewed_body(a.reference,a.name,review)
                else:
                    result=templates.learn(a.reference,a.name,section_index=a.section)
            elif a.action=="roles-inspect":
                from . import role_learning
                result=role_learning.inspect(a.reference)
            elif a.action=="roles-learn":
                from . import role_learning
                result=role_learning.learn(a.reference,a.name,read_json(a.review))
            elif a.action=="diagnose":
                from . import template_diagnosis
                result=template_diagnosis.diagnose(a.reference)
            elif a.action=="body-inspect":
                from . import template_diagnosis
                result=template_diagnosis.body_inspect(a.reference,a.section)
            elif a.action=="inspect":
                result=style_extraction.inspect_sections(a.reference)
            elif a.action=="thesis-inspect":
                from . import thesis_layout
                result=thesis_layout.inspect(a.reference)
            elif a.action=="thesis-learn":
                from . import thesis_layout
                result=thesis_layout.learn(a.reference,a.name,read_json(a.review))
            elif a.action=="thesis-plan-inspect":
                from . import thesis_plan
                result=thesis_plan.inspect(a.reference)
            elif a.action=="thesis-plan":
                from . import thesis_plan
                result=thesis_plan.learn(a.reference,a.base,a.name,read_json(a.review))
            elif a.action=="list":
                result={"status":"PASS","templates":templates.list_catalog(),"default":templates.default_name(),"builtin_default":"cn-report"}
            elif a.action=="show":
                result=templates.get(a.name)
            else:
                result={"status":"PASS","default":templates.set_default(a.name)}
        elif a.cmd=="build":
            result=build_document(a.source,a.out,template=a.template,builtin=a.builtin,builtin_template=a.builtin_template,metadata=a.metadata,csl=a.csl,citation_style=a.citation_style)
        elif a.cmd=="run":
            from .orchestration import run_structured_job
            result=run_structured_job(read_json(a.request), a.workspace, a.out)
        elif a.cmd in ("word-probe","word-finalize"):
            from . import word_desktop
            result=word_desktop.run("probe",workspace=a.workspace,confirm_idle=a.confirm_idle) if a.cmd=="word-probe" else word_desktop.run("edit" if a.check_edit else "finalize",source=a.source,out=a.out,confirm_idle=a.confirm_idle)
        elif a.cmd=="math":
            result=math_document(a.source,a.out)
        elif a.cmd=="inspect":
            from . import reformat
            result=reformat.inspect(a.source)
        elif a.cmd=="reformat":
            from . import templates, reformat
            name=None if a.builtin else (a.template or templates.default_name())
            item=templates.get(name) if name else None
            if item is not None and "thesis_plan" in item:raise ValueError("完整论文组装模板仅支持新建论文；重排请选择正文模板。")
            result=reformat.apply(a.source,item["profile"] if item is not None else None,a.out,
                                  review=read_json(a.review) if a.review else None,page_layout=a.page_layout,
                                  section_index=a.section)
            result["template"]=name
            if item is None:
                result.update(word_profile="CN_REPORT",layout_source="built-in")
        else:
            result=audit_document(a.source)
        emit(result)
        if a.cmd=="audit-rules" and result.get("status")!="MATCH":
            return 1
        return 1 if result.get("status")=="BLOCKED" else 0
    except Exception as exc:
        result=runtime.failure(exc)
        if a.cmd=='format':
            result['message']='未能生成可验证的副本，原稿已保留。'
            if isinstance(exc,FileExistsError) or '另存为新文件' in str(exc):
                result['message']='已有同名文件，请让助手另存为新的排版稿。'
            elif 'Missing or ambiguous draft marker' in str(exc) or 'Missing or ambiguous keywords' in str(exc):
                result['message']='初稿缺少清晰的中英文摘要、关键词或参考文献标题，无法自动分节。'
            elif 'cover' in str(exc).lower() or 'template hash' in str(exc).lower():
                result['message']='模板或封面信息与本次复核不一致，请先让助手重新核对模板。'
        else:
            result['message']='操作未完成，请查看具体原因；不要重复尝试或修改系统权限。'
        emit(result)
        return 1

if __name__ == "__main__":
    raise SystemExit(main())
