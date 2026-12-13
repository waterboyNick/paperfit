"""One local interface for Agent workflows. No model APIs or document uploads."""
from __future__ import annotations

import argparse
import json
import shutil
import sys
import tempfile
from importlib.metadata import PackageNotFoundError, version
from pathlib import Path
from zipfile import ZipFile

from . import __version__, bibliography, crossref_gate, released_math, style_extraction, templates, word_engine, reformat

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

def build_document(source, out, *, template=None, builtin=False, metadata=None, csl=None, root=None):
    source = Path(source).expanduser().resolve()
    out = output_path(out)
    spec = read_json(source)
    if not isinstance(spec, dict):
        raise ValueError("文稿输入必须是结构化 JSON 对象。")
    spec.setdefault("schema_version", "2.0")
    spec.setdefault("profile", "CN_REPORT")
    if (metadata is None) != (csl is None):
        raise ValueError("使用 CSL 排版时请同时提供文献元数据和 CSL 样式。")
    bib_report = None
    if metadata is not None:
        spec, bib_report = bibliography.prepare(spec, metadata, csl)
    name = None if builtin else (template or templates.default_name(root))
    learned = templates.get(name, root) if name else None
    with tempfile.TemporaryDirectory(dir=out.parent) as td:
        base = Path(td) / "base.docx"
        final = Path(td) / "final.docx"
        report = word_engine.build(spec, source.parent, base)
        if learned:
            layout = style_extraction.apply(base, learned["profile"], final, page_mode="reference")
            gate = crossref_gate.require_complete(final)
            if report["equations"]:
                released_math.validate_docx(final, report["equations"])
            staged = final
        else:
            layout = None
            gate = report["cross_reference_audit"]
            staged = base
        publish(staged, out)
    return {
        "status": "PASS", "output": str(out), "template": name,
        "scope": "structured generation; learned template requires visual review",
        "word": {k:v for k,v in report.items() if k != "formula_manifest"},
        "layout": layout, "cross_reference_audit": gate,
        "bibliography_formatting": bib_report, "desktop_word": "NOT_RUN",
    }

def math_document(source, out):
    out = output_path(out)
    cases = read_json(source)
    if not isinstance(cases, list) or not cases:
        raise ValueError("公式输入需要非空的 JSON 数组。")
    backend = released_math.require_backend()
    with tempfile.TemporaryDirectory(dir=out.parent) as td:
        donor = Path(td) / "donor.docx"
        staged = Path(td) / "equations.docx"
        backend.build_docx(cases, donor)
        released_math.normalize_collection_preview(donor, staged, len(cases))
        publish(staged, out)
    return {"status": "PASS", "output": str(out), "equations": len(cases),
            "backend": backend.__version__, "desktop_mathtype": "NOT_RUN"}

def audit_document(path):
    path = Path(path)
    pack = style_extraction.package(path)
    doc = style_extraction.xml(pack["word/document.xml"])
    ole = doc.xpath('//*[local-name()="OLEObject"]')
    omml = doc.xpath('//*[local-name()="oMath"]')
    crossrefs = crossref_gate.audit(path)
    return {
        "status": crossrefs["status"], "scope": "main-story explicit global cross-references and inventory only",
        "ole_objects": len(ole), "mathtype_prog_id": sum(x.get("ProgID") == "Equation.DSMT4" for x in ole),
        "omml": len(omml), "cross_reference_audit": crossrefs,
        "template_conformance": "NOT_CHECKED", "desktop_word": "NOT_RUN",
    }

def doctor():
    try:
        math_version = version("academic-mathtype-engine")
    except PackageNotFoundError:
        math_version = None
    return {"status": "PASS", "paperfit": __version__, "python": sys.version.split()[0],
            "home": str(templates.home()), "math_installed": math_version,
            "math_version_matches": math_version == released_math.PIN,
            "pandoc": shutil.which("pandoc"), "latex": shutil.which("latex"),
            "dvipng": shutil.which("dvipng"), "note": "Environment inventory only; run self-test for execution."}

def self_test(with_math=False):
    with tempfile.TemporaryDirectory() as td:
        p = Path(td)
        spec = {
            "profile":"CN_REPORT", "schema_version":"2.0", "title":"PaperFit 合成测试",
            "blocks":[{"type":"heading","level":1,"text":"研究概述"},
                      {"type":"paragraph","content":"本段仅用于测试排版引擎。这里使用足够长的合成文字检查正文字体、字号和段落格式，所有内容均为测试数据。"}],
        }
        if with_math:
            spec["blocks"].extend([{"type":"equation","id":"q","latex":r"\frac{x^2+1}{2}"},
                                   {"type":"paragraph","content":["由式（",{"ref":"q"},"）可知。"]}])
        src = p / "spec.json"
        src.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
        base = build_document(src, p/"reference.docx", builtin=True)
        learned = templates.learn(p/"reference.docx", "self_test", p/"local")
        templates.set_default("self_test", p/"local")
        result = build_document(src, p/"final.docx", root=p/"local")
        return {"status":"PASS", "build":base["status"], "template":learned["status"],
                "template_reuse":result["status"], "math_equations":result["word"]["equations"],
                "desktop_word":"NOT_RUN", "platform_skill_registration":"NOT_TESTED"}

def parser():
    p=argparse.ArgumentParser(prog="paperfit", description="PaperFit 本地 Word 排版工具（开发版）")
    sub=p.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor")
    st=sub.add_parser("self-test")
    st.add_argument("--math", action="store_true")
    t=sub.add_parser("template").add_subparsers(dest="action", required=True)
    learn=t.add_parser("learn")
    learn.add_argument("reference",type=Path)
    learn.add_argument("--name",required=True)
    learn.add_argument("--section",type=int)
    sections=t.add_parser("inspect")
    sections.add_argument("reference",type=Path)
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
    b.add_argument("--metadata",type=Path)
    b.add_argument("--csl",type=Path)
    m=sub.add_parser("math")
    m.add_argument("source",type=Path)
    m.add_argument("--out",required=True,type=Path)
    i=sub.add_parser("inspect")
    i.add_argument("source",type=Path)
    r=sub.add_parser("reformat")
    r.add_argument("source",type=Path)
    r.add_argument("--out",required=True,type=Path)
    r.add_argument("--template")
    r.add_argument("--review",type=Path)
    r.add_argument("--page-layout",action="store_true")
    r.add_argument("--section",type=int)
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
        if a.cmd=="doctor":
            result=doctor()
        elif a.cmd=="self-test":
            result=self_test(a.math)
        elif a.cmd=="template":
            if a.action=="learn":
                result=templates.learn(a.reference,a.name,section_index=a.section)
            elif a.action=="inspect":
                result=style_extraction.inspect_sections(a.reference)
            elif a.action=="list":
                result={"status":"PASS","templates":templates.list_templates(),"default":templates.default_name()}
            elif a.action=="show":
                result=templates.get(a.name)
            else:
                result={"status":"PASS","default":templates.set_default(a.name)}
        elif a.cmd=="build":
            result=build_document(a.source,a.out,template=a.template,builtin=a.builtin,metadata=a.metadata,csl=a.csl)
        elif a.cmd=="math":
            result=math_document(a.source,a.out)
        elif a.cmd=="inspect":
            result=reformat.inspect(a.source)
        elif a.cmd=="reformat":
            name=a.template or templates.default_name()
            if not name:
                raise ValueError("请先学习或选择参考 Word 模板。")
            item=templates.get(name)
            result=reformat.apply(a.source,item["profile"],a.out,review=read_json(a.review) if a.review else None,page_layout=a.page_layout,section_index=a.section)
            result["template"]=name
        else:
            result=audit_document(a.source)
        emit(result)
        return 1 if result.get("status")=="BLOCKED" else 0
    except Exception as exc:
        emit({"status":"BLOCKED","message":"操作未完成，原文件保持不变。请查看具体原因。","detail":str(exc)})
        return 1

if __name__ == "__main__":
    raise SystemExit(main())
