"""Synthetic checks for appendix numbering and scoped agent decisions."""
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from docx import Document

from paperfit import appendix, harness_rules, rich_fit, style_extraction as sx


class AppendixLabels(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root=Path(temp.name)
        self.template=self.root/'template.docx'

    def template_with(self,*lines):
        d=Document()
        for line in ['论文题目','姓名','导师','声明','摘要','正文样例',*lines]:
            d.add_paragraph(line)
        d.save(self.template)
        return dict(mode='hybrid',source_sha256=sx.digest(self.template.read_bytes()),rows=[],
                    structure=dict(title='d0',name='d1',advisor='d2',declaration='d3',abstract='d4',body='d5'))

    def test_real_assembly_updates_multiple_titles_toc_and_in_text_notes(self):
        review=self.template_with('附录分别按“附录1、附录2……”编号。')
        d=Document()
        for line in ['样本研究','姓名：甲方   指导教师：乙方','摘要','样本文字。','关键词：样本',
                     'Abstract','Sample text.','Keywords: sample','1 研究背景','详见附录 A、附录B，引用[1]。',
                     '参考文献','[1] 本稿自编资料，见附录 A。','附录 A 数据记录','原始数据。',
                     '附录 B 计算步骤','详见附录 A。','致谢','致谢内容。']:
            d.add_paragraph(line)
        src=self.root/'draft.docx'
        d.save(src)
        original=src.read_bytes()
        out=self.root/'result.docx'
        with patch.object(rich_fit,'paginate',side_effect=OSError('No renderer')):
            result=rich_fit.build(self.template,src,out,review,{})
        report=result['appendix']
        self.assertEqual(report['mapping'],{'A':'1','B':'2'})
        self.assertTrue(report['verified'])
        # Blank page fields have a tab stop, never a guessed page value.
        ps=[p.text.removesuffix('\t') if p.style.style_id.startswith('TOC') else p.text
            for p in Document(out).paragraphs]
        self.assertEqual(ps.count('附录1 数据记录'),2)
        self.assertEqual(ps.count('附录2 计算步骤'),2)
        self.assertIn('见附录1、附录2，',''.join(ps))
        self.assertIn('本稿自编资料，见附录1。',''.join(ps))
        self.assertEqual(src.read_bytes(),original)
        modified=Document(out)
        next(p for p in modified.paragraphs if p.text=='附录1 数据记录').text='附录A 数据记录'
        with self.assertRaises(ValueError):
            appendix.verify(modified,report)

    def test_agent_evidence_and_conflict(self):
        review=self.template_with('附录应采用阿拉伯数字。','附录序号用大写字母。')
        self.assertTrue(appendix.plan(self.template,review)['conflict'])
        ref=sx.Reference(self.template)
        def validate(**decision):
            response=dict(review,appendix=decision)
            harness_rules.validated(ref,review['source_sha256'],response)
            return appendix.plan(self.template,response)
        self.assertEqual(validate(style='preserve')['style'],'preserve')
        self.assertEqual(validate(style='latin',evidence='d7')['origin'],'agent')
        self.assertEqual(validate(style='decimal',evidence='d6')['style'],'decimal')
        for decision in [dict(style='decimal',evidence='d7'),dict(style='chinese',evidence='d1'),
                         dict(style='insert'),dict(style='latin',evidence='d99')]:
            with self.assertRaises(ValueError):
                validate(**decision)

    def test_a_supported_choice_can_preserve_the_source_numbering(self):
        self.template_with('附录按阿拉伯数字编号。')
        report=appendix.plan(self.template,dict(appendix=dict(style='preserve')))
        tail=['附录 A','补充说明。']
        appendix.apply(Document(),tail,rich_fit.end_sections(tail),None,report)
        self.assertEqual(report['status'],'PRESERVED')
        self.assertEqual(tail[0],'附录 A')

    def test_no_numbering_from_pages_or_internal_figures(self):
        self.template_with('附录9','附录另起页，页码采用阿拉伯数字。','附录中图表的编号使用1,2,3。')
        self.assertIsNone(appendix.plan(self.template,{})['style'])
        self.template_with('附录编号不得使用阿拉伯数字。')
        self.assertTrue(appendix.plan(self.template,{})['conflict'])
        with self.assertRaises(ValueError):
            appendix.plan(self.template,dict(appendix=dict(style='decimal',evidence='d6')))
        self.template_with('附录一：材料','附录二 示例')
        self.assertEqual(appendix.plan(self.template,{})['style'],'chinese')

    def test_ambiguity_prevents_partial_reference_edits(self):
        for problem in ['参考附录B。','文献《样本论》的附录 A。','详见附录A、B。','附录A.1']:
            d=Document()
            d.add_paragraph('摘要')
            d.add_paragraph('参见附录A。')
            d.add_paragraph(problem)
            tail=['附录 A','补充说明。']
            report={'style':'decimal'}
            appendix.apply(d,tail,rich_fit.end_sections(tail),None,report)
            self.assertEqual(report['status'],'REVIEW_REQUIRED')
            self.assertEqual(d.paragraphs[1].text,'参见附录A。')
            self.assertEqual(tail[0],'附录 A')

    def test_protected_table_and_bibliographic_title(self):
        for table in [False,True]:
            d=Document()
            d.add_paragraph('摘要')
            if table:
                d.add_table(1,1).cell(0,0).text='附录A'
            d.add_paragraph('参考文献')
            d.add_paragraph('[1] 文献题目。' if table else '[1] 文献附录A研究。')
            tail=['附录A','补充说明。']
            report={'style':'decimal'}
            appendix.apply(d,tail,rich_fit.end_sections(tail),None,report)
            self.assertEqual(report['status'],'REVIEW_REQUIRED')
            self.assertEqual(tail[0],'附录A')
