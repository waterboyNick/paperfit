"""One local interface for Agent workflows. No model APIs or document uploads."""
from __future__ import annotations

import argparse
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
    if builtin_template is not None:
        from . import templates as template_catalog
        selected = template_catalog.builtin_template(builtin_template)
        if template is not None:
            raise ValueError("内置模板与项目模板不能同时使用。")
        builtin = True
        selected_builtin = selected
        spec["profile"] = selected["profile"]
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
  �_y����k�w��pace"]),
        status=JobStatus(data["status"]),
        artifacts=list(data.get("artifacts") or []),
        evidence=list(data.get("evidence") or []),
        warnings=list(data.get("warnings") or []),
        questions=list(data.get("questions") or []),
        next_action=data.get("next_action"),
        tool_calls=list(data.get("tool_calls") or []),
        error=data.get("error"),
        created_at=data.get("created_at", _utc_now()),
        updated_at=data.get("updated_at", _utc_now()),
    )
    if job.manifest_path != path:
        raise ValueError("manifest path does not match workspace")
    return job


def run_structured_job(request: AgentRequest | Mapping[str, Any], workspace: str | Path,
                       output: str | Path | None = None) -> dict[str, Any]:
    """Run the first thin vertical slice for an Agent-produced manuscript JSON.

    This deliberately handles only the no-reference, built-in-template path.  A
    supplied reference is returned as ``REVIEW_REQUIRED`` so the Agent can call
    template understanding before any document is generated.
    """
    from .cli import audit_document, build_document
    from . import templates

    req = request if isinstance(request, AgentRequest) else AgentRequest.from_dict(request)
    job = create_job(req, workspace)

    def blocked(code: str, message: str) -> dict[str, Any]:
        job.error = {"code": code, "message": message}
        job.transition(JobStatus.BLOCKED, reason=message, next_action=None)
        job.save()
        return job.to_dict()

    if len(req.source_files) != 1:
        return blocked("SOURCE_COUNT", "structured job requires exactly one manuscript JSON source")
    source = req.source_files[0].expanduser().resolve()
    if not source.exists() or not source.is_file():
        return blocked("MISSING_SOURCE", f"manuscript source does not exist: {source}")
    if source.suffix.lower() != ".json":
        return blocked("UNSUPPORTED_MANUSCRIPT", "structured job requires a .json manuscript source")

    job.transition(JobStatus.MANUSCRIPT_READY, next_action="resolve_template")
    if req.reference_files:
        job.questions.append("请先理解并确认外部模板，再执行文档生成。")
        job.evidence.append({"kind": "template", "support": "REVIEW_REQUIRED",
                             "reference_files": [str(p) for p in req.reference_files]})
        job.transition(JobStatus.REVIEW_REQUIRED, next_action="inspect_template",
                       reason="external reference requires template understanding")
        job.save()
        return job.to_dict()

    selected = templates.builtin_template(language=req.language, genre=req.genre)
    job.evidence.append({"kind": "template", "support": "FULL_TEMPLATE",
                         "selection": "automatic", "template": selected["id"],
                         "template_name": selected["name"],
                         "profile": selected["profile"]})
    job.transition(JobStatus.TEMPLATE_RESOLVED, next_action="plan_layout")
    job.transition(JobStatus.PLAN_READY, next_action="render_document")

    if output is None:
        destination = job.workspace / "paperfit-output.docx"
    else:
        destination = Path(output).expanduser().resolve()
    protected = {p.expanduser().resolve() for p in (*req.source_files, *req.reference_files)}
    if destination in protected:
        return blocked("OUTPUT_OVERWRITES_INPUT", "output cannot overwrite a source or reference file")
    if destination.exists():
        return blocked("OUTPUT_EXISTS", f"output already exists: {destination}")

    try:
        result = build_document(source, destination, builtin_template=selected["id"])
    except Exception as exc:
        return blocked("BUILD_FAILED", str(exc))
    job.add_tool_call("paperfit.document.render",
                      inputs={"template": selected["id"], "profile": selected["profile"]},
                      outputs={"status": result.get("status", "PASS"),
                               "template": selected["id"]})
    job.transition(JobStatus.BUILT, next_action="audit_document")

    try:
        audit = audit_document(destination)
    except Exception as exc:
        return blocked("AUDIT_FAILED", str(exc))
    job.add_tool_call("paperfit.document.audit", inputs={"output": str(destination)},
                      outputs={"status": audit.get("status", "UNKNOWN")})
    job.evidence.append({"kind": "audit", "status": audit.get("status"),
                         "scope": audit.get("scope")})
    if audit.get("status") != "PASS":
        job.warnings.append("document audit did not pass")
        job.transition(JobStatus.REVIEW_REQUIRED, next_action="review_audit",
                       reason="generated document requires review")
        job.save()
        return job.to_dict()
    job.transition(JobStatus.AUDITED, next_action="deliver")
    job.add_artifact(destination, kind="docx", label="PaperFit generated document", role="delivery")
    job.transition(JobStatus.DELIVERED, next_action=None)
    job.save()
    return job.to_dict()
