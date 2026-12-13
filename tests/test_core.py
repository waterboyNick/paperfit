"""Synthetic tests only; no personal or private manuscript fixtures."""
import hashlib
import importlib.util
import json
from pathlib import Path
import shutil
import tempfile
import unittest
from zipfile import ZipFile

from docx import Document
from docx.shared import Inches, Pt
from docx.oxml.ns import qn
from lxml import etree

from paperfit import bibliography, cli, crossref_gate, templates
from paperfit.report_layout import set_report_style

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
O = "{urn:schemas-microsoft-com:office:office}"
def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()

def json_file(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False), encoding="utf-8")
    return path

def manuscript():
    return {
        "schema_version":"2.0", "profile":"CN_REPORT", "title":"排版测试文稿",
        "blocks":[
            {"type":"heading","level":1,"text":"1 研究概述"},
            {"type":"paragraph","content":"这一段合成测试文字用于检查报告排版的字体、段落、页面边距以及模板迁移功能；此处不存在真实科研数据，也不表示真实的研究结果。"},
            {"type":"table","id":"t1","caption":"合成数据","rows":[["A","B"],["1","2"]]},
            {"type":"paragraph","content":["如表",{"ref":"t1"},"所示。"]},
        ],
    }

def package(path):
    with ZipFile(path) as z:
        return {n:z.read(n) for n in z.namelist()}

def style(path, sid):
    root=etree.fromstring(package(path)["word/styles.xml"])
    return next(e for e in root.findall(W+"style") if e.get(W+"styleId")==sid)

class Core(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.p=Path(self.tmp.name)
        self.home=self.p/"templates-home"

    def test_build_and_crossrefs(self):
        source=json_file(self.p/"source.json", manuscript())
        out=self.p/"test.docx"
        original=digest(source)
        report=cli.build_document(source,out,builtin=True)
        self.assertEqual(report["status"],"PASS")
        self.assertEqual(report["word"]["backend_status"],"NOT_REQUIRED")
        self.assertEqual(report["word"]["seq_fields"],1)
        self.assertEqual(report["word"]["ref_fields"],1)
        self.assertEqual(digest(source),original)
        self.assertEqual(cli.audit_document(out)["status"],"PASS")
        doc=Document(out)
        self.assertEqual(doc.styles["Normal"].font.name,"Times New Roman")
        self.assertEqual(doc.styles["Normal"].font.size.pt,12)
        self.assertEqual(doc.styles["Normal"].element.rPr.rFonts.get(qn("w:eastAsia")),"宋体")
        self.assertEqual(doc.styles["Normal"].paragraph_format.line_spacing,1.5)
        old=digest(out)
        with self.assertRaises(ValueError):
            cli.build_document(source,out,builtin=True)
        self.assertEqual(digest(out),old)

    def test_reference_learn_default_and_switch(self):
        # Build two entirely synthetic references with intentionally distinct styles.
        s=json_file(self.p/"source.json", manuscript())
        a=self.p/"ref-a.docx"
        cli.build_document(s,a,builtin=True)
        b=self.p/"ref-b.docx"
        doc=Document(a)
        normal=doc.styles["Normal"]
        normal.font.size=Pt(14)
        normal.paragraph_format.line_spacing=2.0
        set_report_style(normal, {"latin":"Arial","cjk":"楷体","heading":"黑体"})
        doc.sections[0].left_margin=Inches(1.2)
        doc.paragraphs[0].text="REFERENCE_ONLY_SENTINEL"
        doc.save(b)
        h=digest(b)
        ta=templates.learn(a,"课程报告",self.home)
        tb=templates.learn(b,"学校模板",self.home)
        self.assertEqual(len(templates.list_templates(self.home)),2)
        self.assertEqual(ta["profile"]["roles"]["body"]["r"]["sz"]["val"],"24")
        self.assertEqual(tb["profile"]["roles"]["body"]["r"]["sz"]["val"],"28")
        self.assertNotIn("REFERENCE_ONLY_SENTINEL",json.dumps(tb,ensure_ascii=False))
        templates.set_default("学校模板",self.home)
        self.assertEqual(templates.default_name(self.home),"学校模板")
        out=self.p/"learned.docx"
        report=cli.build_document(s,out,root=self.home)
        self.assertEqual(report["template"],"学校模板")
        self.assertEqual(report["layout"]["status"],"PASS")
        x=style(out,"AWLearnedBody")
        self.assertEqual(x.find(W+"rPr/"+W+"sz").get(W+"val"),"28")
        self.assertEqual(x.find(W+"rPr/"+W+"rFonts").get(W+"eastAsia"),"楷体")
        self.assertEqual(x.find(W+"pPr/"+W+"spacing").get(W+"line"),"480")
        self.assertAlmostEqual(Document(out).sections[0].left_margin.inches,1.2,places=2)
        self.assertNotIn("REFERENCE_ONLY_SENTINEL",package(out)["word/document.xml"].decode())
        self.assertEqual(digest(b),h)
        self.assertEqual(cli.audit_document(out)["status"],"PASS")
        other=self.p/"other.docx"
        cli.build_document(s,other,template="课程报告",root=self.home)
        self.assertEqual(style(other,"AWLearnedBody").find(W+"rPr/"+W+"sz").get(W+"val"),"24")
        with self.assertRaises(ValueError):
            templates.learn(a,"课程报告",self.home)
        with self.assertRaises(ValueError):
            templates.learn(a,"../private",self.home)

    def test_reference_cell_format_and_printed_heading_preserved(self):
        source=json_file(self.p/"source.json",manuscript())
        base=self.p/"base.docx"
        cli.build_document(source,base,builtin=True)
        d=Document(base)
        cell_style=d.styles["AW Cell"]
        cell_style.font.size=Pt(13)
        cell_style.paragraph_format.line_spacing=1.5
        set_report_style(cell_style,{"latin":"Arial","cjk":"楷体","heading":"黑体"})
        ref=self.p/"reference.docx"
        d.save(ref)
        learned=templates.learn(ref,"cell-template",self.home)
        cell=learned["profile"]["roles"]["cell"]
        self.assertEqual(cell["origin"],"observed")
        self.assertEqual(cell["samples"],2)
        self.assertEqual(cell["r"]["sz"]["val"],"26")
        self.assertEqual(learned["profile"]["numbering"],[])
        out=self.p/"styled.docx"
        result=cli.build_document(source,out,template="cell-template",root=self.home)
        s=style(out,"AWLearnedCell")
        self.assertEqual(s.find(W+"rPr/"+W+"sz").get(W+"val"),"26")
        self.assertEqual(s.find(W+"rPr/"+W+"rFonts").get(W+"eastAsia"),"楷体")
        self.assertEqual(s.find(W+"pPr/"+W+"spacing").get(W+"line"),"360")
        self.assertEqual(result["layout"]["native_numbered_headings"],[])
        p=next(p for p in Document(out).paragraphs if p.text.startswith("1 "))
        self.assertEqual(p.text,"1 研究概述")
        self.assertIsNone(p._p.find(W+"pPr/"+W+"numPr"))
        self.assertTrue(Document(out).tables[0].cell(0,0).paragraphs[0].runs[0].bold)

    def test_observed_native_heading_list_is_recreated(self):
        from paperfit import style_extraction
        source=json_file(self.p/"source.json",manuscript())
        base=self.p/"base.docx"
        cli.build_document(source,base,builtin=True)
        ref=self.p/"native.docx"
        style_extraction.apply(base,style_extraction.extract(base),ref,page_mode="manuscript")
        learned=templates.learn(ref,"native-template",self.home)
        self.assertTrue(any(x["level"]==0 for x in learned["profile"]["numbering"]))
        out=self.p/"styled.docx"
        r=cli.build_document(source,out,template="native-template",root=self.home)
        self.assertEqual(r["layout"]["native_numbered_headings"],["1"])
        p=next(p for p in Document(out).paragraphs if p.text=="研究概述")
        self.assertIsNotNone(p._p.find(W+"pPr/"+W+"numPr"))
        original=digest(out)
        with self.assertRaises(ValueError):
            style_extraction.apply(base,learned["profile"],out,page_mode="reference")
        self.assertEqual(digest(out),original)

    @unittest.skipIf(importlib.util.find_spec("academic_mathtype"), "Requires missing optional math backend")
    def test_missing_math_backend_fails_without_output(self):
        spec=manuscript()
        spec["blocks"].append({"type":"equation","id":"q","latex":"x+1"})
        src=json_file(self.p/"source.json",spec)
        out=self.p/"missing.docx"
        with self.assertRaisesRegex(RuntimeError,"MathType dependency unavailable"):
            cli.build_document(src,out,builtin=True)
        self.assertFalse(out.exists())

    def test_multisection_reference_rejected(self):
        p=self.p/"multi.docx"
        d=Document()
        d.add_paragraph("A reference paragraph long enough for template detection.")
        d.add_section()
        d.save(p)
        with self.assertRaises(ValueError):
            templates.learn(p,"multi",self.home)
        self.assertEqual(templates.list_templates(self.home),[])

    def test_unknown_reference_no_partial_output(self):
        spec=manuscript()
        spec["blocks"].append({"type":"paragraph","content":[{"ref":"missing"}]})
        s=json_file(self.p/"bad.json",spec)
        o=self.p/"invalid.docx"
        with self.assertRaises(ValueError):
            cli.build_document(s,o,builtin=True)
        self.assertFalse(o.exists())

    def test_manual_bibliography(self):
        spec=manuscript()
        spec["blocks"].append({"type":"paragraph","content":["合成引文",{"cite":["r2","r1"]},"，再次引用",{"cite":"r2"},"。"]})
        spec["references"]=[{"id":"r1","text":"Synthetic reference A."},{"id":"r2","text":"Synthetic reference B."}]
        p=json_file(self.p/"refs.json",spec)
        out=self.p/"cited.docx"
        report=cli.build_document(p,out,builtin=True)
        self.assertEqual(report["word"]["bibliography"],2)
        lines=[x.text for x in Document(out).paragraphs]
        self.assertIn("[1] Synthetic reference B.",lines)
        self.assertIn("[2] Synthetic reference A.",lines)

    @unittest.skipUnless(shutil.which("pandoc"), "Pandoc not installed")
    def test_csl_synthetic(self):
        spec=manuscript()
        spec["blocks"].append({"type":"paragraph","content":["合成引文",{"cite":["r2","r1"]},"。"]})
        p=json_file(self.p/"source.json",spec)
        records=[{"id":k,"type":"book","title":title,"author":[{"family":"Synthetic","given":k}],"issued":{"date-parts":[[2020]]}}
                 for k,title in [("r1","Example A"),("r2","Example B")]]
        metadata=json_file(self.p/"metadata.json",records)
        csl=Path(__file__).parent/"fixtures"/"synthetic-numeric.csl"
        out=self.p/"csl.docx"
        r=cli.build_document(p,out,builtin=True,metadata=metadata,csl=csl)
        self.assertEqual(r["bibliography_formatting"]["entries"],2)
        paras=Document(out).paragraphs
        self.assertTrue(any(x.text.startswith("[1] Example B") and any(run.italic for run in x.runs) for x in paras))

@unittest.skipUnless(importlib.util.find_spec("academic_mathtype"), "Optional MathType package not installed")
class NativeMath(unittest.TestCase):
    def test_math_and_template_preserve_payload(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td)
            spec=manuscript()
            spec["blocks"].extend([
                {"type":"equation","id":"eq1","latex":r"\frac{x^2+1}{2}"},
                {"type":"paragraph","content":["由式（",{"ref":"eq1"},"）可见，行内公式",{"math":"x_i","id":"inline1"},"用于合成测试。"]}
            ])
            s=json_file(p/"source.json",spec)
            a=p/"base.docx"
            r=cli.build_document(s,a,builtin=True)
            self.assertEqual(r["word"]["equations"],2)
            self.assertEqual(r["word"]["backend_version"],"1.1.0")
            from paperfit import released_math, style_extraction
            prof=style_extraction.extract(a)
            b=p/"learned.docx"
            style_extraction.apply(a,prof,b,page_mode="reference")
            x,y=package(a),package(b)
            ole=[k for k in x if k.startswith("word/embeddings/")]
            self.assertEqual(len(ole),2)
            self.assertTrue(all(x[k]==y[k] for k in ole))
            self.assertEqual(crossref_gate.audit(b)["status"],"PASS")
            released_math.validate_docx(b,2)
            root=etree.fromstring(y["word/document.xml"])
            self.assertEqual(len(root.findall(".//"+O+"OLEObject")),2)
            self.assertTrue(all(o.get("ProgID")=="Equation.DSMT4" for o in root.findall(".//"+O+"OLEObject")))

    def test_standalone_math_collection_preview_and_native_payloads(self):
        from paperfit import released_math
        with tempfile.TemporaryDirectory() as td:
            p=Path(td)
            cases=[{"id":"q","label":"Quadratic","latex":r"x=\frac{-b\pm\sqrt{b^2-4ac}}{2a}"},
                   {"id":"int","label":"Integral","latex":r"\int_{a}^{b}{f(x)\,dx}=F(b)-F(a)"},
                   {"id":"mat","label":"Matrix","latex":r"\begin{pmatrix}a&b\\c&d\end{pmatrix}"},
                   {"id":"sum","label":"Sum","latex":r"\sum_{i=1}^{n}{a_i}"}]
            source=json_file(p/"cases.json",cases)
            donor=p/"donor.docx"
            released_math.build_docx(cases,donor)
            direct=p/"direct.docx"
            released_math.normalize_collection_preview(donor,direct,4)
            out=p/"math.docx"
            report=cli.math_document(source,out)
            self.assertEqual(report["equations"],4)
            original,changed=package(donor),package(direct)
            self.assertEqual(set(original),set(changed))
            self.assertTrue(all(original[n]==changed[n] for n in original if n!="word/document.xml"))
            result=package(out)
            ole=[n for n in original if n.startswith("word/embeddings/")]
            self.assertEqual(len(ole),4)
            self.assertTrue(all(original[n]==result[n] for n in ole))
            root=etree.fromstring(result["word/document.xml"])
            objects=root.findall(".//"+W+"object")
            self.assertEqual(len(objects),4)
            for obj in objects:
                self.assertEqual(obj.find(O+"OLEObject").get("ProgID"),"Equation.DSMT4")
                shape=obj.find("{urn:schemas-microsoft-com:vml}shape")
                self.assertTrue(all(attr not in shape.attrib for attr in ("path","coordsize","filled","stroked")))
                self.assertIsNotNone(shape.find("{urn:schemas-microsoft-com:vml}imagedata"))
            released_math.validate_docx(out,4)

    def test_invalid_formula_does_not_publish(self):
        with tempfile.TemporaryDirectory() as td:
            p=Path(td)
            spec=manuscript()
            spec["blocks"].append({"type":"equation","id":"invalid","latex":r"\definitelyUnsupportedMacro{x}"})
            source=json_file(p/"source.json",spec)
            out=p/"failed.docx"
            with self.assertRaises(ValueError):
                cli.build_document(source,out,builtin=True)
            self.assertFalse(out.exists())

if __name__=="__main__":
    unittest.main()
