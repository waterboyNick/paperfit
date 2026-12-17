"""Cross-section, reviewed typography and rule conflict regressions; synthetic inputs."""
import copy
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from docx import Document
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from paperfit import cli, role_learning as rl, style_extraction as sx, templates


def paragraph(d,text,size=12,cjk='宋体',bold=False,style=None):
    p=d.add_paragraph(style=style);r=p.add_run(text);r.font.name='Times New Roman';r.font.size=Pt(size);r.bold=bold
    r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsia'),cjk)
    p.paragraph_format.line_spacing=1.5
    return p


def source(path):
    d=Document();paragraph(d,'REFERENCE_SECRET_ABSTRACT',11,'楷体');d.add_section()
    paragraph(d,'REFERENCE_SECRET_TITLE',16,'黑体');paragraph(d,'REFERENCE_SECRET_NUMBERED',15,'黑体',True,style='List Number')
    for level in (2,3,4):
        p=paragraph(d,'REFERENCE_SECRET_HEADING'+str(level),12,'黑体');p.paragraph_format.first_line_indent=Pt(12)
        p._p.get_or_add_pPr().get_or_add_ind().set(qn('w:firstLineChars'),'100')
    paragraph(d,'REFERENCE_SECRET_BODY',12,'宋体');d.save(path)


def specimen():
    return {'title':'新稿题目','blocks':[{'type':'paragraph','style':'abstract','content':'新稿摘要。'},
             *[{'type':'heading','level':i,'text':f'{i} 测试标题'} for i in range(1,5)],
             {'type':'paragraph','content':'新稿正文。'}, {'type':'table','id':'tab','caption':'测试表','rows':[['A','B'],['1','2']]},
             {'type':'paragraph','content':['如表',{'ref':'tab'},'所示。']}]}


def rule(**values):return {'source':'reference_instructions','values':values}


class ReviewedRoles(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory();self.addCleanup(tmp.cleanup);self.p=Path(tmp.name);self.home=self.p/'home'
        self.ref=self.p/'reference.docx';source(self.ref);self.sha=sx.digest(self.ref.read_bytes())
        self.review=rl.inspect(self.ref);self.review.update(review_status='APPROVED',geometry_section=2)
        loc=lambda text:next({'section':r['section'],'block':r['block']} for r in self.review['paragraphs'] if r['preview']==text)
        self.review['role_samples']={'abstract':[loc('REFERENCE_SECRET_ABSTRACT')], 'title':[loc('REFERENCE_SECRET_TITLE')],
            'heading1':[loc('REFERENCE_SECRET_NUMBERED')], 'body':[loc('REFERENCE_SECRET_BODY')],
            **{f'heading{i}':[loc('REFERENCE_SECRET_HEADING'+str(i))] for i in (2,3,4)}}
        self.review['rules']={'heading3':rule(first_line_chars=2,left_indent_chars=0,right_indent_chars=0),
                              'heading4':rule(first_line_chars=2,left_indent_chars=0,right_indent_chars=0),
                              'caption':rule(east_asia_font='黑体',font_pt=10,align='center')}

    def write(self,obj,name):
        p=self.p/name;p.write_text(json.dumps(obj,ensure_ascii=False),encoding='utf-8');return p

    def test_cross_section_and_rule_provenance(self):
        item=rl.learn(self.ref,'test',self.review,self.home);provenance=item['role_provenance']
        self.assertEqual(provenance['abstract']['samples'][0]['section'],1)
        self.assertEqual(provenance['heading1']['status'],'REVIEWED_SAMPLE')
        self.assertTrue(provenance['heading1']['source_numbering_not_copied'])
        self.assertEqual(provenance['heading3']['changes']['p.ind']['before']['firstLineChars'],'100')
        self.assertEqual(provenance['heading3']['changes']['p.ind']['after']['firstLineChars'],'200')
        self.assertEqual(provenance['caption']['status'],'RULE_ONLY')
        self.assertEqual(item['profile']['roles']['caption']['origin'],'reviewed_rule')
        self.assertEqual(provenance['reference']['status'],'UNCONFIRMED_FALLBACK')
        self.assertNotIn('REFERENCE_SECRET',json.dumps(item,ensure_ascii=False))
        self.assertEqual(sx.digest(self.ref.read_bytes()),self.sha)
        self.assertEqual(item['profile']['numbering'],[])

    def test_generation_and_default_reuse(self):
        rl.learn(self.ref,'test',self.review,self.home);templates.set_default('test',self.home)
        out=self.p/'new.docx';report=cli.build_document(self.write(specimen(),'new.json'),out,root=self.home)
        self.assertEqual(report['template'],'test');self.assertEqual(report['cross_reference_audit']['status'],'PASS')
        self.assertEqual(report['layout']['unconfirmed_roles_used'],['cell'])
        d=Document(out);s=d.styles
        self.assertEqual(s['AW Learned abstract'].font.size.pt,11)
        self.assertEqual(s['AW Learned unnumbered heading 1'].font.size.pt,15)
        self.assertEqual(s['AW Learned caption'].font.size.pt,10)
        for i in (3,4):
            p=s[f'AW Learned unnumbered heading {i}'].element.find(qn('w:pPr'))
            self.assertEqual(p.find(qn('w:ind')).get(qn('w:firstLineChars')),'200')
            self.assertEqual(p.find(qn('w:ind')).get(qn('w:firstLine')),'480')
            self.assertEqual(p.find(qn('w:outlineLvl')).get(qn('w:val')),str(i-1))
        self.assertIn('4 测试标题',[p.text for p in d.paragraphs])
        self.assertNotIn('REFERENCE_SECRET',sx.package(out)['word/document.xml'].decode())

    def test_requires_review_and_no_overwrite(self):
        for k,v in [('source_sha256','stale'),('review_status','REVIEW_REQUIRED'),('geometry_section',None)]:
            r=copy.deepcopy(self.review);r[k]=v
            with self.assertRaises(ValueError):rl.learn(self.ref,'bad',r,self.home)
        self.assertFalse(self.home.exists())
        rl.learn(self.ref,'test',self.review,self.home);p=templates.path_for('test',self.home);before=p.read_bytes()
        with self.assertRaises(ValueError):rl.learn(self.ref,'test',self.review,self.home)
        self.assertEqual(p.read_bytes(),before)

    def test_reject_invalid_rule_and_sample(self):
        for v in [rule(font_pt=200),rule(first_line_chars=2),rule(line_spacing={'mode':'exact_pt','value':-2}),rule(bold='true'),rule(xml='bad')]:
            r=copy.deepcopy(self.review);r['rules']['heading1']=v
            with self.assertRaises(ValueError):rl.learn(self.ref,'bad',r,self.home)
        r=copy.deepcopy(self.review);r['role_samples']['body']=r['role_samples'].pop('heading1')
        with self.assertRaises(ValueError):rl.learn(self.ref,'bad',r,self.home)
        r=copy.deepcopy(self.review);r['role_samples']['title']=r['role_samples']['body']
        with self.assertRaises(ValueError):rl.learn(self.ref,'bad',r,self.home)

    def test_mixed_samples_explicit_runs(self):
        d=Document(self.ref);p=next(x for x in d.paragraphs if x.text=='REFERENCE_SECRET_ABSTRACT');r=p.add_run('OTHER');r.font.size=Pt(20);d.save(self.ref)
        self.review['source_sha256']=sx.digest(self.ref.read_bytes())
        with self.assertRaisesRegex(ValueError,'格式不一致'):rl.learn(self.ref,'bad',self.review,self.home)
        self.review['role_samples']['abstract'][0]['runs']=[0]
        item=rl.learn(self.ref,'good',self.review,self.home)
        self.assertEqual(item['profile']['roles']['abstract']['r']['sz']['val'],'22')

    def test_explicit_text_selection_never_copies_object(self):
        d=Document(self.ref);p=next(x for x in d.paragraphs if x.text=='REFERENCE_SECRET_BODY')
        p.add_run()._r.append(OxmlElement('w:footnoteReference'));d.save(self.ref)
        self.review['source_sha256']=sx.digest(self.ref.read_bytes())
        with self.assertRaisesRegex(ValueError,'非文字内容'):rl.learn(self.ref,'bad',self.review,self.home)
        self.review['role_samples']['body'][0]['runs']=[0]
        item=rl.learn(self.ref,'good',self.review,self.home)
        self.assertNotIn('footnoteReference',json.dumps(item))
        self.review['role_samples']['body'][0]['runs']=[1]
        with self.assertRaises(ValueError):rl.learn(self.ref,'bad',self.review,self.home)

    def test_thesis_fourth_level_body_not_toc(self):
        rl.learn(self.ref,'test',self.review,self.home);s=specimen();s['blocks'].pop(0);s['thesis']={'cover':{},'abstract':{'paragraphs':['新摘要。']}}
        out=self.p/'thesis.docx';result=cli.build_document(self.write(s,'thesis.json'),out,template='test',root=self.home)
        self.assertEqual(result['thesis']['toc_entries'],3);self.assertTrue(result['thesis']['body_xml_preserved'])
        d=Document(out);self.assertEqual(len(d.sections),3);self.assertIn('4 测试标题',[p.text for p in d.paragraphs])
        self.assertNotIn('4 测试标题',[p.text for p in d.paragraphs if p.style.name.startswith('TOC ')])

    def test_cli(self):
        env={**os.environ,'PAPERFIT_HOME':str(self.home)}
        def cmd(*args):
            r=subprocess.run([sys.executable,'-m','paperfit',*map(str,args)],env=env,capture_output=True,text=True,encoding='utf-8',timeout=30)
            self.assertEqual(r.returncode,0,r.stdout+r.stderr);return json.loads(r.stdout)
        self.assertEqual(cmd('template','roles-inspect',self.ref)['source_sha256'],self.sha)
        cmd('template','roles-learn',self.ref,'--name','测试模板','--review',self.write(self.review,'review.json'))
        cmd('template','default','测试模板')
        result=cmd('build',self.write(specimen(),'new.json'),'--out',self.p/'cli.docx')
        self.assertEqual(result['template'],'测试模板');self.assertEqual(result['layout']['role_provenance']['heading4']['status'],'SAMPLE_AND_RULE')


if __name__=='__main__':unittest.main()
