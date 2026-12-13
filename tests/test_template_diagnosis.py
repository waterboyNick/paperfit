"""Scoped tests for diagnosis and reviewed formatting, independent of school assets."""
import copy
import json
import tempfile
import os
import subprocess
import sys
import unittest
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from paperfit import cli, template_diagnosis as td, templates, thesis_layout as tl, style_extraction as sx
from test_thesis_layout import spec, write_json
from test_front_structures import fixture


def manual(path, mixed=False):
    d=Document()
    normal=d.styles['Normal'];normal.font.name='Times New Roman';normal.font.size=Pt(12)
    normal.element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),'宋体')
    for text,size,cjk,bold in [('1 手工标题',16,'黑体',True),('参考样本中的正文。',12,'宋体',False),('另一段不同样式文字。',14,'楷体',False)]:
        p=d.add_paragraph();r=p.add_run(text);r.font.name='Times New Roman';r.font.size=Pt(size);r.bold=bold
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),cjk)
        p.paragraph_format.line_spacing=1.0 if bold else 1.5
        p.alignment=WD_ALIGN_PARAGRAPH.CENTER if bold else WD_ALIGN_PARAGRAPH.JUSTIFY
        if mixed and bold:p.add_run('混合格式').font.size=Pt(10)
    d.save(path);return path


class Diagnosis(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory();self.addCleanup(tmp.cleanup);self.p=Path(tmp.name);self.home=self.p/'home'

    def test_full_probe_is_read_only_and_not_approval(self):
        src=write_json(self.p/'thesis.json',spec('PRIVATE_SENTINEL'))
        base=self.p/'base.docx';cli.build_document(src,base,builtin=True)
        ref=self.p/'ref.docx';fixture(base,ref)
        before=ref.read_bytes();result=td.diagnose(ref)
        self.assertEqual(result['recommended_next_step'],'REVIEW_THESIS')
        self.assertEqual(result['full_thesis']['suggested_mapping_check']['status'],'PASS')
        self.assertTrue(result['full_thesis']['table_review_required'])
        self.assertNotIn('PRIVATE_SENTINEL',json.dumps(result,ensure_ascii=False))
        self.assertEqual(ref.read_bytes(),before)
        self.assertFalse(self.home.exists())
        review=tl.inspect(ref)
        with self.assertRaises(ValueError):tl.learn(ref,'unapproved',review,self.home)
        review['review_status']='APPROVED'
        with self.assertRaises(ValueError):tl.learn(ref,'unapproved-table',review,self.home)
        self.assertFalse(self.home.exists())

    def test_bad_page_start_is_detected_before_learning(self):
        src=write_json(self.p/'thesis.json',spec('PRIVATE'))
        base=self.p/'base.docx';cli.build_document(src,base,builtin=True)
        d=Document(base);d.sections[1]._sectPr.find(qn('w:pgNumType')).set(qn('w:start'),'3')
        ref=self.p/'page.docx';d.save(ref)
        r=td.diagnose(ref)
        self.assertEqual(r['full_thesis']['suggested_mapping_check']['status'],'BLOCKED')
        self.assertIn('页码',r['full_thesis']['suggested_mapping_check']['reason'])
        self.assertIn(3,r['body_candidates'])

    def test_manual_body_mapping_and_new_content(self):
        ref=manual(self.p/'manual.docx');r=td.diagnose(ref)
        self.assertEqual(r['full_thesis']['status'],'BLOCKED')
        self.assertEqual(r['recommended_next_step'],'REVIEW_SAMPLES_OR_USE_BUILTIN')
        review=td.body_inspect(ref,1);self.assertEqual(review['paragraphs'][0]['suggested_role'],'heading1')
        self.assertEqual(review['role_samples'],{})
        review.update(review_status='APPROVED',role_samples={'heading1':[0],'body':[1]})
        item=td.reviewed_body(ref,'manual',review,self.home)
        self.assertEqual(item['reviewed_roles'],['body','heading1'])
        self.assertNotIn('参考样本',json.dumps(item,ensure_ascii=False))
        profile=item['profile'];self.assertEqual(profile['numbering'],[])
        self.assertEqual(profile['roles']['heading1']['r']['sz']['val'],'32')
        self.assertEqual(profile['roles']['heading1']['r']['b']['val'],'1')
        self.assertEqual(profile['roles']['heading1']['r']['rFonts']['eastAsia'],'黑体')
        source=write_json(self.p/'new.json',{'title':'新文稿','blocks':[{'type':'heading','level':1,'text':'1 新标题'},{'type':'paragraph','content':'独立的新正文内容。'}]})
        out=self.p/'new.docx';cli.build_document(source,out,template='manual',root=self.home)
        d=Document(out);h=next(p for p in d.paragraphs if p.text=='1 新标题')
        self.assertEqual(h.style.font.size.pt,16);self.assertTrue(h.style.font.bold)
        self.assertEqual(h.style.paragraph_format.alignment,WD_ALIGN_PARAGRAPH.CENTER)
        b=next(p for p in d.paragraphs if p.text=='独立的新正文内容。')
        self.assertEqual(b.style.font.size.pt,12);self.assertEqual(b.style.paragraph_format.line_spacing,1.5)
        self.assertNotIn('参考样本',sx.package(out)['word/document.xml'].decode())

    def test_stale_review_duplicate_and_mixed_samples_block(self):
        ref=manual(self.p/'manual.docx');review=td.body_inspect(ref,1)
        review.update(review_status='APPROVED',role_samples={'body':[1]})
        for field,value in [('source_sha256','bad'),('review_status','REVIEW_REQUIRED'),('role_samples',{'body':[1],'heading1':[1]}),('role_samples',{'body':[1,2]}),('role_samples',{'body':[99]})]:
            r=copy.deepcopy(review);r[field]=value
            with self.assertRaises(ValueError):td.reviewed_body(ref,'bad',r,self.home)
        ref=manual(self.p/'mixed.docx',True);review=td.body_inspect(ref,1)
        review.update(review_status='APPROVED',role_samples={'body':[1],'heading1':[0]})
        with self.assertRaisesRegex(ValueError,'混合字符'):td.reviewed_body(ref,'bad',review,self.home)
        self.assertFalse(self.home.exists())

    def test_complex_paragraph_cannot_be_manually_approved(self):
        ref=manual(self.p/'manual.docx');d=Document(ref)
        r=d.paragraphs[1].add_run('')
        f=OxmlElement('w:fldChar');f.set(qn('w:fldCharType'),'begin');r._r.append(f);d.save(ref)
        review=td.body_inspect(ref,1);self.assertFalse(review['paragraphs'][1]['eligible'])
        review.update(review_status='APPROVED',role_samples={'body':[1]})
        with self.assertRaises(ValueError):td.reviewed_body(ref,'bad',review,self.home)

    def test_fallback_multiple_sections_and_columns(self):
        d=Document();d.styles['Normal'].font.name='Times New Roman';d.styles['Normal'].font.size=Pt(12)
        d.styles['Normal'].element.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),'宋体')
        for i in range(4):
            if i:d.add_section()
            d.add_paragraph('这是测试参考文档中的长正文段落，用于验证不符合三节结构时的候选正文识别和兼容性诊断。所有文字均为合成样本。')
        d.sections[1]._sectPr.find(qn('w:cols')).set(qn('w:num'),'2')
        ref=self.p/'four.docx';d.save(ref);r=td.diagnose(ref)
        self.assertEqual(r['full_thesis']['status'],'BLOCKED')
        self.assertEqual(r['sections'][1]['status'],'BLOCKED')
        self.assertEqual(r['body_candidates'],[1,3,4]);self.assertEqual(r['recommended_next_step'],'CHOOSE_BODY_SECTION')

    def test_cli_review_save_and_build(self):
        ref=manual(self.p/'手工 模板.docx')
        env={**os.environ,'PAPERFIT_HOME':str(self.home)}
        def command(*args):
            r=subprocess.run([sys.executable,'-m','paperfit',*map(str,args)],env=env,capture_output=True,text=True,encoding='utf-8',timeout=30)
            self.assertEqual(r.returncode,0,r.stdout+r.stderr)
            return json.loads(r.stdout)
        self.assertEqual(command('template','diagnose',ref)['status'],'PASS')
        review=command('template','body-inspect',ref,'--section',1)
        review.update(review_status='APPROVED',role_samples={'heading1':[0],'body':[1]})
        review_path=write_json(self.p/'review.json',review)
        self.assertEqual(command('template','learn',ref,'--name','手工模板','--review',review_path)['reviewed_roles'],['body','heading1'])
        command('template','default','手工模板')
        source=write_json(self.p/'new.json',{'title':'新文稿','blocks':[{'type':'heading','level':1,'text':'1 新标题'},{'type':'paragraph','content':'新内容。'}]})
        out=self.p/'new.docx';result=command('build',source,'--out',out)
        self.assertEqual(result['template'],'手工模板');self.assertTrue(out.is_file())

    def test_wrong_format(self):
        p=self.p/'old.doc';p.write_bytes(b'legacy')
        with self.assertRaisesRegex(ValueError,'DOCX'):td.diagnose(p)


if __name__=='__main__':unittest.main()
