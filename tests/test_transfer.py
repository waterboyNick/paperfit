"""Synthetic input only. Exercise structural cues independently of institution or position."""
from io import BytesIO
import json
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.shared import Pt
from docx.oxml import parse_xml
from PIL import Image

from paperfit import auto_fit, cli, style_extraction as sx, thesis_structure as ts


class Transfer(unittest.TestCase):
    def setUp(self):
        td = tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.root = Path(td.name)
        self.ref = self.root/'reference.docx'
        self.src = self.root/'draft.docx'
        self.out = self.root/'result.docx'

    def reference(self,shift=0,split=False):
        d = Document()
        for i in range(shift):
            d.add_paragraph('Extra page')
            d.add_section()
        for i in range(2):
            d.add_paragraph('未知大学' if not shift else '虚构大学')
            d.add_paragraph('本科毕业论文')
            fields = ['指导教师','姓名','论文题目']
            if shift:
                fields.reverse()
            for label in fields:
                d.add_paragraph(label+'：SECRET')
            d.add_section()
        d.add_paragraph('原创性声明')
        d.add_paragraph('SECRET sample text for declaration')
        if split:
            d.add_page_break()
        d.add_paragraph('使用授权书')
        d.add_paragraph('SECRET sample text for permissions')
        d.add_section()
        for t in ['摘要','中文摘要样例。','Abstract','English sample text.','目录']:
            d.add_paragraph(t)
        d.styles.add_style('TOC 1',1)
        d.add_paragraph('SECRET cached entry','TOC 1').runs[0].font.size=Pt(16)
        d.add_section()
        d.sections[-1].header.paragraphs[0].add_run('SECRET').font.size=Pt(14)
        d.sections[-1].footer.paragraphs[0].add_run('1').font.size=Pt(11)
        for level,label in enumerate(['第一章 概述','1.1 方法','1.1.1 处理','（1）样例'],1):
            d.add_heading(label,level)
        d.add_paragraph('This is a paragraph for formatting.')
        d.save(self.ref)

    def fit(self,*extra):
        args=cli.parser().parse_args(['auto-fit',str(self.ref),str(self.src),'--out',str(self.out),*extra])
        return auto_fit.run(args)

    def test_transfer_distinct_institutions_and_shuffled_fields(self):
        for shift in (0,3):
            with self.subTest(shift=shift):
                self.reference(shift,split=bool(shift))
                d=Document()
                for line in ['New title','姓名：Alice   指导教师：Bob','原创性声明','My own statement.',
                             '使用授权书','My own permissions.','摘要','新摘要。','关键词：关键词',
                             'Abstract','New abstract.','Keywords: new','1 Background','1.1 Method',
                             '1.1.1 Unit','1.1.1.1 Detail','Example [1].','参考文献','[1] Test.']:
                    d.add_paragraph(line)
                d.save(self.src)
                fields=self.root/'fields.json'
                fields.write_text(json.dumps(dict(body_header='New header')))
                before=self.src.read_bytes()
                r=self.fit('--fields',str(fields))
                self.assertEqual(before,self.src.read_bytes())
                self.assertEqual(r['heading_policy']['scheme'],'chapter_cn4_paren')
                self.assertEqual(r['front_matter']['declaration_pages'],[3,4 if shift else 3])
                self.assertIn('inner_cover',r['front_matter'])
                out=Document(self.out)
                self.assertEqual(out.sections[-1].header.paragraphs[0].text,'New header')
                self.assertEqual(out.styles['TOC 1'].font.size.pt,16)
                self.assertEqual(out.sections[-1].header.paragraphs[0].style.font.size.pt,14)
                self.assertEqual(out.sections[-1].footer.paragraphs[0].style.font.size.pt,11)
                self.assertGreaterEqual(out._element.xml.count('New title'),2)
                self.assertFalse(any(b'SECRET' in b for b in sx.package(self.out).values()))
                self.out.unlink()

    def test_complex_material_preserved(self):
        self.reference()
        d=Document()
        d.add_paragraph('This is ordinary body text to reformat.')
        b=BytesIO()
        Image.new('RGB',(5,8),'red').save(b,format='PNG')
        d.add_picture(b)
        t=d.add_table(3,3)
        t.cell(0,0).merge(t.cell(0,1)).text='Merged'
        t.cell(1,0).merge(t.cell(2,0)).text='Vertical'
        t.cell(1,1).add_table(2,1).cell(0,0).text='Nested'
        p=d.add_paragraph('Inline')
        p._p.append(parse_xml('<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>'))
        d.save(self.src)
        report=self.fit('--preserve')
        self.assertTrue(report['nonformat_xml_equal'])
        self.assertEqual(report['objects']['drawing'],1)
        self.assertEqual(report['objects']['oMath'],1)
        self.assertEqual(report['objects']['tbl'],2)
        self.assertEqual(report['objects']['gridSpan'],1)
        self.assertEqual(report['objects']['vMerge'],2)
        self.assertEqual(Document(self.out).tables[0].cell(1,1).tables[0].cell(0,0).text,'Nested')
        with self.assertRaises(ValueError):
            self.fit('--preserve')

    def test_fourth_level_patterns(self):
        spec=dict(blocks=[dict(type='heading',level=i,text='Heading') for i in (1,2,3,4,4,3,4)])
        labels=[x[-1] for x in ts.headings(spec,'chapter_cn4_paren')]
        self.assertEqual(labels,['第一章','1.1','1.1.1','（1）','（2）','1.1.2','（1）'])
        self.assertEqual(ts.headings(spec,'decimal4')[-1][-1],'1.1.2.1')

    def test_page_number_switch(self):
        self.reference()
        d=Document(self.ref)
        toc=next(p for p in d.paragraphs if p.text=='目录')
        from docx.oxml import OxmlElement
        before=toc.insert_paragraph_before()
        sec=OxmlElement('w:sectPr')
        from copy import deepcopy
        for tag in ('pgSz','pgMar'):
            sec.append(deepcopy(d.sections[-1]._sectPr.find(sx.q(tag))))
        sec.append(sx.elt('pgNumType',dict(fmt='upperRoman')))
        before._p.get_or_add_pPr().append(sec)
        d.sections[-2]._sectPr.append(sx.elt('pgNumType',dict(fmt='lowerRoman',start='1')))
        d.save(self.ref)
        plan,_=auto_fit.infer(self.ref,1)
        self.assertEqual(plan['thesis_plan']['structure']['page_numbers']['toc'],
                         dict(format='lowerRoman',start=1))
