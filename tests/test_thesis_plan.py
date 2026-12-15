"""Composition, actual formatting audit and source separation regressions."""
import copy
import importlib.util
import json
from pathlib import Path
import tempfile
import unittest
from zipfile import ZipFile

from docx import Document
from docx.shared import Inches
from docx.oxml.ns import qn
from paperfit import cli, role_learning as rl, style_extraction as sx, templates, thesis_plan as tp, released_math
from test_role_learning import source, specimen


def formats():
    result={}
    for role in tp.ROLES:
        heading=role.endswith('_heading');v={'east_asia_font':'黑体' if heading else '宋体','latin_font':'Times New Roman',
            'font_pt':15 if heading else 12,'bold':False,'align':'center' if heading or role=='footer' else 'left',
            'first_line_chars':0,'left_indent_chars':0,'right_indent_chars':0,
            'line_spacing':{'mode':'multiple','value':1.5},'before_pt':0,'after_pt':18 if heading else 0}
        result[role]={'values':v,'evidence':dict.fromkeys(v,'default')}
    result['footer']['values']['font_pt']=9;result['abstract_en_body']['values']['font_pt']=11
    return result


class PlannedThesis(unittest.TestCase):
    def setUp(self):
        t=tempfile.TemporaryDirectory();self.addCleanup(t.cleanup);self.p=Path(t.name);self.home=self.p/'home';self.ref=self.p/'ref.docx';source(self.ref)
        d=Document(self.ref);d.sections[0].top_margin=Inches(1.25);d.sections[1].top_margin=Inches(1);d.save(self.ref)
        r=rl.inspect(self.ref);r.update(review_status='APPROVED',geometry_section=2)
        def loc(text):return next({'section':x['section'],'block':x['block']} for x in r['paragraphs'] if x['preview']==text)
        r['role_samples']={'title':[loc('REFERENCE_SECRET_TITLE')],'body':[loc('REFERENCE_SECRET_BODY')],
            'heading1':[loc('REFERENCE_SECRET_NUMBERED')],**{f'heading{i}':[loc('REFERENCE_SECRET_HEADING'+str(i))] for i in (2,3,4)}}
        rl.learn(self.ref,'base',r,self.home);self.original=self.ref.read_bytes();self.base=templates.path_for('base',self.home).read_bytes()
        self.review={'schema':tp.SCHEMA,'source_sha256':r['source_sha256'],'review_status':'APPROVED',
            'sections':{'cover':1,'front':1,'body':2},'styles':formats(),'body_title':True,'reference_new_page':True}

    def spec(self):
        s=specimen();s['blocks'].pop(0);s['blocks'].append({'type':'paragraph','content':['合成材料',{'cite':'a'},'。']});s['references']=[{'id':'a','text':'Synthetic source.'}]
        s['thesis']={'cover':{'institution':'示例大学','fields':[{'label':'作者','value':'示例'}]},'declarations':[{'title':'说明','paragraphs':['仅合成。']}],
            'abstract':{'paragraphs':['独立中文摘要。'],'keywords':['测试','排版']},'abstract_en':{'paragraphs':['Independent English abstract.'],'keywords':['test','format']},
            'body_header':'合成论文','appendices':[{'title':'附录','paragraphs':['合成数据。']}],'acknowledgements':['致谢内容。']}
        return s

    def write(self,obj):
        p=self.p/'new.json';p.write_text(json.dumps(obj,ensure_ascii=False),encoding='utf-8');return p

    def learn(self):return tp.learn(self.ref,'base','planned',self.review,self.home)

    def test_independent_roles_geometry_and_pagination(self):
        item=self.learn();s=self.spec();out=self.p/'new.docx';r=cli.build_document(self.write(s),out,template='planned',root=self.home)
        self.assertEqual(item['schema'],templates.PLAN_SCHEMA);self.assertEqual(self.ref.read_bytes(),self.original);self.assertEqual(templates.path_for('base',self.home).read_bytes(),self.base)
        self.assertNotIn('REFERENCE_SECRET',json.dumps(item,ensure_ascii=False));self.assertEqual(r['thesis']['plan_audit']['status'],'PASS');self.assertEqual(len(r['thesis']['plan_audit']['roles_used']),23)
        d=Document(out);self.assertEqual(len(d.sections),3);self.assertAlmostEqual(d.sections[1].top_margin.inches,1.25);self.assertAlmostEqual(d.sections[2].top_margin.inches,1)
        self.assertEqual(sum(p.text==s['title'] for p in d.paragraphs),2)
        refs=next(p for p in d.paragraphs if p.text=='参考文献' and p.style.name==tp.style_name('reference_heading'))
        self.assertTrue(refs.paragraph_format.page_break_before);self.assertEqual(refs.style.font.size.pt,15)
        self.assertEqual(next(p for p in d.paragraphs if p.style.name==tp.style_name('abstract_en_body')).style.font.size.pt,11)
        keywords=next(p for p in d.paragraphs if p.style.name==tp.style_name('keywords'));self.assertTrue(keywords.runs[0].bold);self.assertFalse(keywords.runs[1].bold)
        self.assertIn('4 测试标题',[p.text for p in d.paragraphs]);self.assertNotIn('4 测试标题',[p.text for p in d.paragraphs if p.style.name.startswith('TOC ')])
        self.assertEqual(r['cross_reference_audit']['status'],'PASS')

    def test_audit_detects_tampering_and_missing_role(self):
        item=self.learn();s=self.spec();out=self.p/'new.docx';cli.build_document(self.write(s),out,template='planned',root=self.home)
        d=Document(out);d.styles[tp.style_name('abstract_heading')].font.size=Inches(.3)
        next(p for p in d.paragraphs if p.style.name==tp.style_name('keywords')).style='Normal';bad=self.p/'bad.docx';d.save(bad)
        r=tp.audit(bad,item['thesis_plan'],s,item['profile']);self.assertEqual(r['status'],'FAIL');self.assertIn('abstract_heading.sz',r['failed']);self.assertIn('keywords.count',r['failed'])

    def test_review_invalid_and_existing_template_protection(self):
        for key,value in [('source_sha256','wrong'),('review_status','REVIEW_REQUIRED'),('sections',{'cover':1,'front':1,'body':1}),('styles',{})]:
            r=copy.deepcopy(self.review);r[key]=value
            with self.assertRaises(ValueError):tp.learn(self.ref,'base','bad',r,self.home)
        self.learn();p=templates.path_for('planned',self.home);before=p.read_bytes()
        with self.assertRaises(ValueError):self.learn()
        self.assertEqual(p.read_bytes(),before)

    def test_planned_template_rejects_report(self):
        self.learn();s=self.spec();del s['thesis'];out=self.p/'bad.docx'
        with self.assertRaisesRegex(ValueError,'thesis'):cli.build_document(self.write(s),out,template='planned',root=self.home)
        self.assertFalse(out.exists())

    def test_plan_schema_not_silently_ignored(self):
        item=self.learn();p=templates.path_for('planned',self.home);item['schema']=templates.SCHEMA;p.write_text(json.dumps(item),encoding='utf-8')
        with self.assertRaisesRegex(ValueError,'schema'):templates.get('planned',self.home)

    def test_fixed_body_spacing_does_not_clip_object_roles(self):
        item=templates.get('base',self.home);profile=item['profile'];profile['roles']['body']['p']['spacing']={'line':'400','lineRule':'exact'}
        effective,_,_=sx.prepare(profile,page_mode='reference')
        self.assertEqual(effective['body'][0]['spacing']['lineRule'],'exact')
        for role in ('figure','equation'):
            self.assertEqual(effective[role][0]['spacing']['lineRule'],'auto');self.assertEqual(effective[role][0]['spacing']['line'],'240')

    @unittest.skipUnless(importlib.util.find_spec('academic_mathtype'),'Optional MathType backend')
    def test_planned_thesis_retains_native_math(self):
        self.learn();s=self.spec();s['blocks'] += [{'type':'equation','id':'eq','latex':r'\frac{x^2+1}{2}'},{'type':'paragraph','content':['见式（',{'ref':'eq'},'）。']}]
        body=copy.deepcopy(s);del body['thesis'];a=self.p/'body.docx';b=self.p/'thesis.docx'
        cli.build_document(self.write(body),a,template='base',root=self.home);r=cli.build_document(self.write(s),b,template='planned',root=self.home)
        x,y=sx.package(a),sx.package(b);ole=[n for n in x if n.startswith('word/embeddings/')];self.assertEqual(len(ole),1);self.assertTrue(all(x[n]==y[n] for n in ole));self.assertTrue(released_math.validate_docx(b,1));self.assertEqual(r['cross_reference_audit']['status'],'PASS')

if __name__=='__main__':unittest.main()
