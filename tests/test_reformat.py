"""Regression cases for conservative formatting of documents not built by PaperFit."""
import importlib.util
import json
from pathlib import Path
import tempfile
import unittest
from zipfile import ZipFile, ZIP_DEFLATED

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from PIL import Image
from lxml import etree as E

from paperfit import cli, reformat, style_extraction as sx, templates
from paperfit.report_layout import set_report_style


def make_reference(path):
    d=Document()
    for name, size in [('Normal',14),('Title',24),('Heading 1',18),('Caption',11)]:
        st=d.styles[name]
        st.font.size=Pt(size)
        st.paragraph_format.line_spacing=1.5
        set_report_style(st,{'latin':'Arial','cjk':'楷体','heading':'黑体'})
    d.styles['Normal'].paragraph_format.first_line_indent=Pt(28)
    d.add_paragraph('Synthetic reference title',style='Title')
    d.add_heading('1 First chapter',1)
    d.add_paragraph('This reference paragraph is long enough to establish the body formatting and must never be copied into the target document.')
    d.add_paragraph('Table 1 Synthetic caption',style='Caption')
    t=d.add_table(rows=2,cols=2)
    for cell in t._cells:
        cell.text='Sample cell'
    d.save(path)
    return sx.extract(path)


def package(path):
    return sx.package(path)


def same_parts(test, a, b):
    x,y=package(a),package(b)
    test.assertEqual(set(x),set(y))
    test.assertTrue(all(x[k]==y[k] for k in x if k!=reformat.PART))


def add_field(p,code,cache):
    for kind,value in [('fldChar','begin'),('instrText',code),('fldChar','separate'),('t',cache),('fldChar','end')]:
        r=p.add_run();e=OxmlElement('w:'+kind)
        if kind=='fldChar':e.set(qn('w:fldCharType'),value)
        else:e.text=value
        r._r.append(e)


class ExistingWord(unittest.TestCase):
    def setUp(self):
        t=tempfile.TemporaryDirectory();self.addCleanup(t.cleanup)
        self.root=Path(t.name)
        self.profile=make_reference(self.root/'reference.docx')

    def mixed(self):
        d=Document()
        d.add_paragraph('External manuscript',style='Title')
        d.add_heading('Chapter one',1)
        p=d.add_paragraph('Body: ')
        p.add_run('bold').bold=True
        p.add_run(' italic').italic=True
        r=p.add_run('1');r.font.superscript=True;r.font.size=Pt(8)
        add_field(p,' REF sample \\h ','1')
        d.add_paragraph('1. Manual heading')
        d.styles.add_style('CustomUnknown',WD_STYLE_TYPE.PARAGRAPH)
        d.add_paragraph('Unknown styled paragraph',style='CustomUnknown')
        d.add_paragraph('Native list item',style='List Number')
        d.add_paragraph('Table 1 Data',style='Caption')
        t=d.add_table(rows=2,cols=2)
        for i,c in enumerate(t._cells):c.text=str(i)
        pic=self.root/'image.png';Image.new('RGB',(100,50),'#cccccc').save(pic)
        d.add_picture(str(pic),width=Inches(1))
        p=d.add_paragraph('Equation: ')
        math=OxmlElement('m:oMath');r=OxmlElement('m:r');text=OxmlElement('m:t');text.text='x+1';r.append(text);math.append(r);p._p.append(math)
        d.sections[0].header.paragraphs[0].text='Original header'
        d.sections[0].footer.paragraphs[0].text='Original footer'
        d.add_section();d.add_paragraph('Second section body')
        src=self.root/'source.docx';d.save(src);return src

    def test_external_document_and_review(self):
        src=self.mixed();before=src.read_bytes()
        review=reformat.inspect(src)
        idx={x['preview']:x for x in review['paragraphs']}
        self.assertEqual(idx['1. Manual heading']['reason'],'ambiguous_role')
        self.assertEqual(idx['Unknown styled paragraph']['reason'],'unknown_style')
        review['overrides']={str(idx['1. Manual heading']['index']):'heading1',str(idx['Unknown styled paragraph']['index']):'body'}
        out=self.root/'out.docx';result=reformat.apply(src,self.profile,out,review=review)
        self.assertTrue(result['nonformat_xml_equal']);self.assertEqual(src.read_bytes(),before)
        same_parts(self,src,out)
        a,b=Document(src),Document(out)
        self.assertEqual([p.text for p in a.paragraphs],[p.text for p in b.paragraphs])
        self.assertEqual(len(b.sections),2)
        self.assertEqual(b.paragraphs[2].runs[0].font.size.pt,14)
        self.assertTrue(b.paragraphs[2].runs[1].bold)
        self.assertTrue(b.paragraphs[2].runs[2].italic)
        self.assertEqual(b.paragraphs[2].runs[3].font.size.pt,8)
        self.assertTrue(b.paragraphs[2].runs[3].font.superscript)
        self.assertEqual(b.paragraphs[3].runs[0].font.size.pt,18)
        self.assertEqual(b.paragraphs[4].runs[0].font.size.pt,14)
        self.assertIsNone(b.paragraphs[5].runs[0].font.size)
        self.assertEqual(b.tables[0].cell(0,0).paragraphs[0].runs[0].font.size.pt,14)
        x,y=sx.xml(package(src)[reformat.PART]),sx.xml(package(out)[reformat.PART])
        self.assertEqual(x.xpath('//*[local-name()="instrText"]/text()'),y.xpath('//*[local-name()="instrText"]/text()'))
        self.assertEqual(E.tostring(next(x.iter('{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath'))),E.tostring(next(y.iter('{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath'))))
        self.assertGreaterEqual(result['preserved_paragraphs']['object_or_math_paragraph'],2)
        with self.assertRaises(ValueError):reformat.apply(src,self.profile,out)

    def test_no_mapping_preserves_ambiguous(self):
        src=self.mixed();out=self.root/'out.docx';r=reformat.apply(src,self.profile,out)
        self.assertEqual(r['preserved_paragraphs']['ambiguous_role'],1)
        self.assertEqual(r['preserved_paragraphs']['unknown_style'],1)
        self.assertEqual(r['preserved_paragraphs']['list_preserved'],1)
        self.assertIsNone(Document(out).paragraphs[3].runs[0].font.size)

    def test_stale_or_unsafe_review_blocked(self):
        src=self.mixed();r=reformat.inspect(src)
        idx=next(x['index'] for x in r['paragraphs'] if x['reason']=='object_or_math_paragraph')
        r['overrides']={str(idx):'body'}
        out=self.root/'out.docx'
        with self.assertRaises(ValueError):reformat.apply(src,self.profile,out,review=r)
        r['overrides']={};r['source_sha256']='wrong'
        with self.assertRaises(ValueError):reformat.apply(src,self.profile,out,review=r)
        self.assertFalse(out.exists())

    def test_target_section_scope(self):
        src=self.mixed();out=self.root/'out.docx'
        info=reformat.inspect(src)
        self.assertEqual(info['paragraphs'][0]['section'],1)
        self.assertEqual(info['paragraphs'][-1]['section'],2)
        r=reformat.apply(src,self.profile,out,section_index=2)
        self.assertEqual(r['roles_formatted'],{'body':1})
        self.assertGreater(r['preserved_paragraphs']['outside_selected_section'],0)
        d=Document(out)
        self.assertIsNone(d.paragraphs[0].runs[0].font.size)
        self.assertEqual(d.paragraphs[-1].runs[0].font.size.pt,14)
        same_parts(self,src,out)

    def test_multisection_page_layout_blocked(self):
        src=self.mixed();out=self.root/'out.docx'
        with self.assertRaisesRegex(ValueError,'多节'):reformat.apply(src,self.profile,out,page_layout=True)
        self.assertFalse(out.exists())

    def test_page_layout_text_only(self):
        d=Document();d.add_paragraph('Original prose');d.sections[0].left_margin=Inches(1.5)
        src=self.root/'src.docx';d.save(src)
        out=self.root/'out.docx';r=reformat.apply(src,self.profile,out,page_layout=True)
        self.assertTrue(r['page_layout_changed']);same_parts(self,src,out)
        self.assertAlmostEqual(Document(out).sections[0].left_margin.inches,1.25)

    def test_narrower_page_with_table_blocked(self):
        d=Document();d.add_paragraph('Original prose');d.sections[0].left_margin=Inches(.5)
        d.add_table(rows=1,cols=1).cell(0,0).text='Data'
        src=self.root/'src.docx';d.save(src);out=self.root/'out.docx'
        with self.assertRaisesRegex(ValueError,'缩窄'):reformat.apply(src,self.profile,out,page_layout=True)
        self.assertFalse(out.exists())

    def test_protected_document_blocked(self):
        d=Document();d.add_paragraph('Original prose')
        protection=OxmlElement('w:documentProtection');protection.set(qn('w:enforcement'),'1')
        d.settings.element.append(protection)
        src=self.root/'src.docx';d.save(src)
        with self.assertRaisesRegex(ValueError,'编辑保护'):reformat.inspect(src)

    @unittest.skipUnless(importlib.util.find_spec('academic_mathtype'), 'Optional MathType package not installed')
    def test_native_ole_and_fields_preserved(self):
        from paperfit import released_math, crossref_gate
        spec={'schema_version':'2.0','profile':'CN_REPORT','title':'Synthetic',
              'blocks':[{'type':'paragraph','content':'Long synthetic body paragraph used for formatting and equation tests.'},
                        {'type':'equation','id':'q','latex':'x+1'},
                        {'type':'paragraph','content':['由式（',{'ref':'q'},'）可知。']},
                        {'type':'paragraph','content':['行内公式',{'math':'x_i','id':'m'},'保持不变。']}]}
        source=self.root/'spec.json';source.write_text(json.dumps(spec),encoding='utf-8')
        a=self.root/'a.docx';cli.build_document(source,a,builtin=True)
        b=self.root/'b.docx';r=reformat.apply(a,self.profile,b)
        self.assertEqual(r['native_ole_parts_preserved'],2)
        same_parts(self,a,b)
        self.assertEqual(crossref_gate.audit(a),crossref_gate.audit(b))
        released_math.validate_docx(b,2)



class BuiltinReport(unittest.TestCase):
    def test_basic_docx_needs_no_template(self):
        from unittest.mock import patch
        from paperfit.report_layout import CN_REPORT_LAYOUT
        with tempfile.TemporaryDirectory() as td, patch.dict('os.environ',{'PAPERFIT_HOME':td}):
            root=Path(td)
            src=root/'draft.docx'
            d=Document()
            d.add_heading('测试报告',0)
            d.add_heading('研究问题',1)
            d.add_paragraph('一段含有 English 的中文正文。')
            d.save(src)
            original=src.read_bytes()
            out=root/'new.docx'
            with patch.object(cli,'emit') as emit:
                self.assertEqual(cli.main(['reformat',str(src),'--out',str(out)]),0)
            self.assertEqual(emit.call_args.args[0]['word_profile'],'CN_REPORT')
            self.assertEqual(src.read_bytes(),original)
            result=Document(out)
            p=CN_REPORT_LAYOUT['settings']
            self.assertEqual(result.paragraphs[0].runs[0].font.size.pt,p['title'])
            self.assertEqual(result.paragraphs[1].runs[0].font.size.pt,p['heading_sizes'][0])
            body=result.paragraphs[2]
            self.assertEqual(body.runs[0].font.size.pt,p['size'])
            self.assertEqual(body.runs[0]._r.rPr.rFonts.get(qn('w:eastAsia')),p['cjk'])
            self.assertEqual(body.paragraph_format.line_spacing,p['leading'])
            self.assertEqual(body.paragraph_format.first_line_indent.pt,p['indent'])
            self.assertAlmostEqual(result.sections[0].left_margin.inches,p['margin'],places=2)

    def test_explicit_builtin_ignores_saved_school_and_protects_complex_layout(self):
        from unittest.mock import patch
        with tempfile.TemporaryDirectory() as td, patch.dict('os.environ',{'PAPERFIT_HOME':td}):
            root=Path(td)
            src=root/'source.docx'
            make_reference(src)
            templates.learn(src,'saved',root)
            templates.set_default('saved',root)
            doc=Document()
            doc.add_paragraph('普通正文')
            doc.add_table(rows=2,cols=2)
            doc.save(src)
            out=root/'basic.docx'
            with patch.object(cli,'emit'):
                self.assertEqual(cli.main(['reformat',str(src),'--builtin','--out',str(out)]),0)
                self.assertNotEqual(cli.main(['reformat',str(src),'--template','missing','--out',str(root/'bad.docx')]),0)
            self.assertFalse((root/'bad.docx').exists())
            self.assertEqual(templates.default_name(root),'saved')
            self.assertEqual(Document(out).paragraphs[0].runs[0].font.size.pt,12)
            self.assertEqual(Document(out).sections[0].page_width,doc.sections[0].page_width)


if __name__=='__main__':unittest.main()
