"""End-user formatting of unstyled manuscripts and existing DOCX stories."""
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from paperfit import crossref_gate, reformat, style_extraction as sx
from paperfit.word_engine import field


class BuiltinDraft(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.src=Path(tmp.name)/'初稿.docx'
        self.dst=self.src.with_name('新稿.docx')

    def format_copy(self,doc,**kwargs):
        doc.save(self.src)
        before=self.src.read_bytes()
        self.result=reformat.apply(self.src,None,self.dst,**kwargs)
        self.assertEqual(self.src.read_bytes(),before)
        out=Document(self.dst)
        self.assertEqual([p.text for p in doc.paragraphs],[p.text for p in out.paragraphs])
        return out

    def test_plain_title_hierarchy_abstract_and_byline(self):
        d=Document()
        for line in ['城市交通流量预测研究','王某某','学号：202601','摘 要','摘要第一段。','摘要第二段。',
                     '关 键 词：公交；客流','第一章 绪论','1.1 背景','1.1.1 总体思路',
                     '1.1.1.1 分析方法','第一章给出了预测问题的定义。','1.5 kg 的样品。']:
            d.add_paragraph(line)
        out=self.format_copy(d)
        ps=out.paragraphs
        self.assertEqual(ps[0].alignment,WD_ALIGN_PARAGRAPH.CENTER)
        self.assertEqual(ps[0].runs[0].font.size.pt,22)
        self.assertEqual([ps[i].runs[0].font.size for i in [1,2]],[None,None])
        self.assertEqual([ps[i].runs[0].font.size.pt for i in [4,5,6]],[10.5]*3)
        self.assertEqual([ps[i].runs[0].font.size.pt for i in range(7,11)],[15,14,12,12])
        for index,para in enumerate(ps[7:11]):
            self.assertTrue(para.runs[0].bold)
            self.assertEqual(para._p.pPr.find(qn('w:outlineLvl')).get(qn('w:val')),str(index))
        for para in ps[11:]:
            self.assertFalse(para._p.xpath('./w:pPr/w:outlineLvl'))
        self.assertTrue(self.result['page_number_added'])
        p=out.sections[0].footer.paragraphs[0]
        self.assertEqual(p.alignment,WD_ALIGN_PARAGRAPH.CENTER)
        self.assertEqual(p._p.xpath('.//w:instrText/text()'),[' PAGE '])

    def test_ambiguous_numbered_text_does_not_create_headings(self):
        d=Document()
        for line in ['普通正文','1. 按时到会','2. 携带材料','1.5 kg','第二章主要研究实验方法。','1.1 样本']:
            d.add_paragraph(line)
        out=self.format_copy(d)
        self.assertFalse(out._element.xpath('.//w:outlineLvl'))
        self.assertNotIn('title',self.result['roles_formatted'])

    def test_manual_decimal_levels_and_english_abstract(self):
        d=Document()
        for t in ['材料磨损研究','ABSTRACT','The observed results are discussed.','Key words: wear',
                  '1 实验准备','1.1 材料','1.2 条件','2 结果','2.1 分析']:
            d.add_paragraph(t)
        self.format_copy(d)
        counts=self.result['roles_formatted']
        self.assertEqual(counts['heading1'],3)
        self.assertEqual(counts['heading2'],3)
        self.assertEqual(counts['abstract'],1)
        self.assertEqual(counts['keywords'],1)
        self.assertEqual(counts['title'],1)

    def test_add_footer_without_touching_header_and_link_table(self):
        d=Document()
        d.sections[0].header.paragraphs[0].text='原有页眉'
        d.add_paragraph('表1列出三个数值。')
        d.add_paragraph('表1 样本组（甲，乙，丙）')
        d.add_table(rows=2,cols=3).cell(0,0).text='数据'
        out=self.format_copy(d)
        self.assertEqual(self.result['roles_formatted']['caption'],1)
        self.assertEqual(self.result['reference_conversion'],'LINKED')
        self.assertTrue(self.result['page_number_added'])
        self.assertEqual(crossref_gate.audit(self.dst)['status'],'PASS')
        self.assertEqual(out.sections[0].header.paragraphs[0].text,'原有页眉')
        old,new=map(sx.package,(self.src,self.dst))
        self.assertEqual(new.keys()-old.keys(),{'word/footer1.xml'})
        for name in old.keys()-{'[Content_Types].xml','word/_rels/document.xml.rels','word/document.xml'}:
            self.assertEqual(old[name],new[name])
        again=self.src.with_name('再次排版.docx')
        result=reformat.apply(self.dst,None,again)
        self.assertFalse(result['page_number_added'])
        self.assertEqual(result['reference_conversion'],'NOT_PERFORMED')
        self.assertEqual(crossref_gate.audit(again)['status'],'PASS')

    def test_existing_stories_and_section_policy_preserved(self):
        for i in ('header_page','footer','multi_section','first_page','odd_even','selected'):
            with self.subTest(case=i):
                d=Document()
                d.add_paragraph('正文。')
                opts={}
                if i=='header_page':
                    field(d.sections[0].header.paragraphs[0],'PAGE',1)
                elif i=='footer':
                    d.sections[0].footer.paragraphs[0].text='自定义页脚'
                elif i=='multi_section':
                    d.add_section()
                elif i=='first_page':
                    d.sections[0].different_first_page_header_footer=True
                elif i=='odd_even':
                    d.settings.odd_and_even_pages_header_footer=True
                else:
                    opts['section_index']=1
                self.format_copy(d,**opts)
                self.assertFalse(self.result['page_number_added'])
                old,new=map(sx.package,(self.src,self.dst))
                self.assertEqual(old.keys(),new.keys())
                for name in old.keys()-{'word/document.xml'}:
                    self.assertEqual(old[name],new[name])
                self.dst.unlink()

    def test_unresolved_target_stays_unchanged_and_flagged(self):
        d=Document()
        d.add_paragraph('详见表1。')
        self.format_copy(d)
        self.assertEqual(self.result['reference_review']['status'],'REVIEW_REQUIRED')
        self.assertEqual(self.result['reference_conversion'],'NOT_PERFORMED')
        self.assertEqual(crossref_gate.audit(self.dst)['status'],'BLOCKED')
