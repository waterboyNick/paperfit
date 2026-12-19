"""Only a corroborated template directive may supply an institutional header."""
from pathlib import Path
import tempfile
import unittest
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from paperfit import section_stories as stories
from paperfit.style_extraction import q


class HeaderEvidence(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.ref=Path(tmp.name)/'template.docx'
        self.out=Path(tmp.name)/'out.docx'
        self.value='明川大学硕士学位论文'

    def build(self,value,directive,override=True):
        template=Document()
        template.add_paragraph(directive)
        template.sections[0].header.paragraphs[0].text=value
        template.styles['Header'].element.get_or_add_pPr().append(
            parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6"/></w:pBdr>'))
        template.save(self.ref)
        doc=Document()
        for _ in range(4):
            doc.add_section()
        target=doc.sections[-1].header
        target.is_linked_to_previous=False
        target.paragraphs[0].text='我的论文'
        policy={'header':{'align':'center'}} if override else {}
        zones=dict(cover=1,abstract=1,abstract_en=1,toc=1,body=1)
        items=stories.apply(self.ref,doc,zones,'我的论文',policy)
        doc.save(self.out)
        stories.audit(self.out,items)
        return doc,items

    def test_literal_header_and_inherited_border(self):
        for override in (True,False):
            doc,items=self.build(self.value,'页眉的文字是“'+self.value+'”',override)
            p=doc.sections[-1].header.paragraphs[0]
            self.assertEqual(p.text,self.value)
            self.assertEqual(items[-1]['variants']['default_header'],'fixed_designation')
            self.assertEqual(p._p.xpath('./w:pPr/w:pBdr/w:bottom')[0].get(q('sz')),'6')
            p.text='意外内容'
            doc.save(self.out)
            with self.assertRaisesRegex(ValueError,'Fixed header changed'):
                stories.audit(self.out,items)

    def test_title_and_personal_information_are_never_sample_text(self):
        for value,directive in ((self.value,'页眉为论文题目'),(self.value,'页眉内容为“其他大学毕业论文”'),
                                 ('姓名张某大学毕业论文','页眉为“姓名张某大学毕业论文”'),
                                 ('测试数据的收集','页眉为“测试数据的收集”')):
            doc,items=self.build(value,directive)
            self.assertEqual(doc.sections[-1].header.paragraphs[0].text,'我的论文')
            self.assertNotIn('fixed_headers',items[-1])
