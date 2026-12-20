"""Synthetic checks for thesis detection, protected inputs and agent review."""
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from paperfit import cli, align, reformat, word_desktop, harness_rules, style_extraction as sx


class Structure(TestCase):
    def setUp(self):
        tmp=TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root=Path(tmp.name)
        self.src=self.root/'稿件.docx'

    def source(self,cover=True):
        d=Document()
        d.add_heading('随机试验',0)
        if cover:
            d.add_paragraph('指导教师：甲')
            d.add_paragraph('独创性声明')
            d.add_paragraph('声明内容。')
        for t in ['摘要','摘要内容','关键词：样本','Abstract','Short text.','Keywords: sample']:
            d.add_paragraph(t)
        d.add_heading('1 起点',1)
        p=d.add_paragraph()
        p._p.append(parse_xml('<m:oMath '+nsdecls('m')+'><m:r><m:t>x=1</m:t></m:r></m:oMath>'))
        d.add_heading('2 终点',1)
        for t in ('计算结果。','参考文献','[1] 资料','附录 B 算法','写法。','致谢','谢谢。'):
            d.add_paragraph(t)
        d.save(self.src)

    def run_basic(self,choice=None):
        params=['format',str(self.src)]
        if choice:
            review=reformat.inspect(self.src)
            review['structure']=choice
            data=self.root/'review.json'
            data.write_text(json.dumps(review),encoding='utf8')
            params+=['--review',str(data)]
        before=self.src.read_bytes()
        with patch.object(cli,'emit') as emit,patch.object(align,'office_command',return_value=None):
            result=cli.main(params)
            reply=emit.call_args.args[0]
            self.assertEqual(result,0,reply)
        self.assertEqual(self.src.read_bytes(),before)
        word_desktop.gate(reply['output'])
        return Document(reply['output']),reply

    def test_structured_draft_without_renderer(self):
        self.source()
        d,r=self.run_basic()
        self.assertEqual(len(d.sections),3)
        self.assertFalse(d.sections[0]._sectPr.xpath('w:footerReference'))
        self.assertEqual(d._element.xpath('.//w:pgNumType/@w:fmt'),['upperRoman','decimal'])
        self.assertEqual(r['toc'],'UPDATE_REQUIRED')
        self.assertEqual(r['toc_links'],5)
        self.assertTrue(all(p.text.endswith('\t') for p in align.rows(d)))
        self.assertEqual(d.settings.element.xpath('./w:updateFields/@w:val'),['true'])
        self.assertEqual([p.text[:-1] for p in align.rows(d)],['1 起点','2 终点','参考文献','附录 B 算法','致谢'])
        self.assertFalse(align.rows(d)[-1]._p.xpath('./w:pPr/w:sectPr'))
        self.assertEqual(d._element.xpath('.//m:t/text()'),['x=1'])
        self.assertEqual(r['audit']['cross_reference_audit']['labels']['Equation'],1)
        self.assertTrue(next(p for p in d.paragraphs if p.text=='独创性声明').paragraph_format.page_break_before)

    def test_keep_figure_and_caption_in_structured_copy(self):
        from PIL import Image
        self.source()
        d=Document(self.src)
        f=self.root/'local.png'
        Image.new('RGB',(100,50),'teal').save(f)
        p=next(p for p in d.paragraphs if p.text=='2 终点')
        p.insert_paragraph_before().add_run().add_picture(str(f))
        p.insert_paragraph_before('图1 实验结果')
        d.save(self.src)
        doc,r=self.run_basic()
        figure=next(p for p in doc.paragraphs if p._p.xpath('.//w:drawing'))
        self.assertTrue(figure.paragraph_format.keep_with_next)
        self.assertEqual(r['audit']['cross_reference_audit']['labels']['Figure'],1)

    def test_preserve_and_semantic_choice(self):
        self.source()
        self.assertEqual(len(self.run_basic('preserve')[0].sections),1)
        self.source(False)
        self.assertEqual(len(self.run_basic()[0].sections),1)
        self.assertEqual(len(self.run_basic('thesis')[0].sections),3)

    def test_toc_independent_of_bibliography(self):
        d=Document()
        d.add_heading('题名',0)
        for text in ['内容提要','摘要内容','关键词：示例']:
            d.add_paragraph(text)
        for i in range(1,4):
            d.add_heading(str(i)+' 主题',1)
            d.add_paragraph('示例内容。')
        d.save(self.src)
        short,_=self.run_basic()
        self.assertEqual(len(short.sections),1)
        self.assertEqual(short.paragraphs[0]._p.xpath('./w:pPr/w:pBdr/w:bottom/@w:val'),['nil'])
        full,report=self.run_basic('thesis')
        self.assertEqual(report['toc_links'],3)
        self.assertEqual(len(full.sections),3)
        self.assertNotIn('参考文献',full._element.xml)

    def test_existing_stories_win(self):
        self.source()
        d=Document(self.src)
        d.sections[0].footer.paragraphs[0].text='原有内容'
        d.save(self.src)
        doc,r=self.run_basic('thesis')
        self.assertEqual(len(doc.sections),1)
        self.assertEqual(doc.sections[0].footer.paragraphs[0].text,'原有内容')
        self.assertEqual(r['structure']['reason'],'existing_layout')

    def test_family_decisions_require_evidence(self):
        d=Document()
        for line in ('题目','正文样例','图3-1 说明','表3.1 记录','公式按章编号，例如（2.3）。'):
            d.add_paragraph(line)
        d.save(self.src)
        ref=sx.Reference(self.src)
        sha=sx.digest(self.src.read_bytes())
        choices={'figure':{'mode':'-','evidence':'d2'},'table':{'mode':'.','evidence':'d3'},
                 'equation':{'mode':'.','evidence':'d4'}}
        packet=dict(mode='hybrid',source_sha256=sha,rows=[],structure={'title':'d0','body':'d1'},
                    numbering=choices)
        harness_rules.validated(ref,sha,packet)
        choices['figure']={'mode':'defer'}
        harness_rules.validated(ref,sha,packet)
        for bad in ({'mode':'.','evidence':'d3'},{'mode':'.','evidence':'d2'},
                    {'mode':'-'},{'mode':'-','evidence':'d100'}):
            choices['figure']=bad
            with self.assertRaises(ValueError):
                harness_rules.validated(ref,sha,packet)
