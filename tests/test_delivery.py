import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

from paperfit import cli, crossref_gate, equations, style_extraction as sx


class Delivery(unittest.TestCase):
    def setUp(self):
        td=tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.root=Path(td.name)
        self.source=self.root/'待排 初稿.docx'
        self.template=self.root/'说明.docx'
        d=Document()
        for line in ['论文题名','姓名：甲方   指导教师：乙方','摘要','合成测试。','关键词：样本',
                     'Abstract','Sample text.','Keywords: sample','1 研究问题','已发表1篇论文。',
                     '模拟数据[1]。','参考文献','[1] 资料。','附录 A','附录正文。','致谢','说明。']:
            d.add_paragraph(line)
        d.save(self.source)
        d=Document()
        for line in ['论文题目','姓名','导师','声明','摘要','正文样例',
                     '中文摘要约250～400个汉字。英文摘要不少于180词。','参考文献至少12篇，其中至少3篇外文文献。']:
            d.add_paragraph(line)
        d.save(self.template)
        self.before=self.source.read_bytes()

    def invoke(self,*args,exit_status=0):
        with patch.object(cli,'emit') as emit:
            self.assertEqual(cli.main(['format',str(self.source),*map(str,args)]),exit_status)
        self.assertEqual(self.before,self.source.read_bytes())
        return emit.call_args.args[0]

    def test_simple_repeat_and_preview_without_office(self):
        with patch('paperfit.align.office_command',return_value=None):
            first=self.invoke()
            second=self.invoke('--preview')
        self.assertEqual(first['word_profile'],'CN_REPORT')
        self.assertEqual(first['audit']['status'],'PASS')
        self.assertTrue(first['page_number_added'])
        self.assertTrue(Path(second['output']).exists())
        self.assertNotEqual(first['output'],second['output'])
        self.assertIn('PDF',second['notes'][-1])
        self.assertNotIn('preview',second)
        self.invoke('--out',first['output'],exit_status=1)

    def test_hybrid_handshake_missing_renderer_and_missing_content(self):
        result=self.invoke('--reference',self.template)
        self.assertEqual(result['next_action'],'REVIEW_TEMPLATE')
        self.assertNotIn('output',result)
        packet=result['packet']
        self.assertEqual(packet['source_sha256'],sx.digest(self.template.read_bytes()))
        self.assertEqual(packet['mode'],'hybrid')
        rules=self.root/'review.json'
        reply=dict(mode='hybrid',source_sha256=packet['source_sha256'],rows=[],
                   structure=dict(title='d0',name='d1',advisor='d2',declaration='d3',abstract='d4',body='d5'))
        rules.write_text(json.dumps(reply),encoding='utf8')
        with patch('paperfit.align.office_command',return_value=None):
            final=self.invoke('--reference',self.template,'--rules',rules)
        self.assertEqual(final['toc'],'UPDATE_REQUIRED')
        self.assertEqual(final['status'],'REVIEW_REQUIRED')
        self.assertEqual(len(final['content_review']['reminders']),4)
        self.assertTrue(Path(final['output']).exists())
        reply['source_sha256']='0'*64
        rules.write_text(json.dumps(reply),encoding='utf8')
        self.invoke('--reference',self.template,'--rules',rules,exit_status=1)

    def test_equation_evidence_and_reset(self):
        for sep in ('.','-'):
            d=Document()
            d.add_paragraph(f'公式按章编号，例如（3{sep}15）。')
            d.save(self.template)
            doc=Document()
            doc.styles.add_style('AW Equation',1)
            for n in (2,1):
                doc.add_heading('研究内容',level=1)
                for _ in range(n):
                    p=doc.add_paragraph()
                    p._p.append(parse_xml(f'<m:oMath {nsdecls("m")}><m:r><m:t>x</m:t></m:r></m:oMath>'))
            result=equations.apply(doc,self.template)
            self.assertEqual(result['numbers'],[f'1{sep}1',f'1{sep}2',f'2{sep}1'])
            audit=crossref_gate.audit_root(doc._element)
            self.assertEqual(audit['status'],'PASS')
            self.assertEqual(audit['labels']['Equation'],3)

    def test_body_title_and_keyword_style_are_learned_without_copying_samples(self):
        from paperfit import hybrid_plan
        ref=Document()
        for text in ['示例摘要','【关键词】模板示例','ABSTRACT','[Key words] Test','论文题名三号宋体加粗居中','1 绪论']:
            p=ref.add_paragraph(text)
        ref.save(self.template)
        r=sx.Reference(self.template)
        ps=list(r.doc.iter(sx.q('p')))
        anchors=dict(abstract='d0',abstract_en='d2',heading1='d5')
        samples=hybrid_plan.keyword_samples(r,ps,anchors)
        self.assertEqual(samples['keywords']['label'],'【关键词】')
        self.assertEqual(samples['keywords_en']['label'],'[Key words]')
        self.assertNotIn('模板示例',str(samples))
        pos,title=hybrid_plan.article_title(r,ps,anchors)
        self.assertEqual(pos,4)
        self.assertEqual(title['r']['sz']['val'],'32')
        self.assertIsNone(hybrid_plan.article_title(r,ps,{'heading1':'d3'}))
