"""Synthetic dev14 regressions; no school source assets or live COM fixture."""
import copy
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from docx import Document
from docx.shared import Pt
from docx.oxml import OxmlElement
from PIL import Image
from paperfit import cli, cover_layout as cl, role_learning as rl, thesis_plan as tp, thesis_structure as ts, style_extraction as sx, word_desktop as wd
from test_role_learning import paragraph
from test_thesis_plan import formats


class CoverRegression(unittest.TestCase):
    def setUp(self):
        t=TemporaryDirectory();self.addCleanup(t.cleanup);self.root=Path(t.name);self.home=self.root/'home'
        self.ref=self.root/'reference.docx';self.png=self.root/'supplied.png'
        Image.new('RGB',(80,40),'blue').save(self.png)
        d=Document();d.add_picture(str(self.png),width=Pt(100));paragraph(d,'PRIVATE_LABEL',28);d.add_paragraph()
        paragraph(d,'PRIVATE_TITLE',18)
        table=d.add_table(rows=6,cols=2);self.labels=['学院','专业','姓名','学号','年级','导师']
        for i,label in enumerate(self.labels):
            table.cell(i,0).text=label;table.cell(i,1).text='PRIVATE_VALUE'
        paragraph(d,'PRIVATE_DATE',12)
        d.add_section();paragraph(d,'BODY_TITLE',16)
        for i in range(1,5):paragraph(d,'H'+str(i),15-i,style='Heading '+str(i))
        paragraph(d,'BODY',12);d.save(self.ref)
        r=rl.inspect(self.ref);r.update(review_status='APPROVED',geometry_section=2)
        def loc(t):return next({'section':p['section'],'block':p['block']} for p in r['paragraphs'] if p['preview']==t)
        r['role_samples']={'title':[loc('BODY_TITLE')],'body':[loc('BODY')],**{'heading'+str(i):[loc('H'+str(i))] for i in range(1,5)}}
        rl.learn(self.ref,'base',r,self.home);self.before=self.ref.read_bytes()
        f=formats();f['cover_label']['values'].update(font_pt=28,line_spacing={'mode':'exact_pt','value':20})
        pages={k:{'format':'none','start':None} for k in ts.ZONES}
        pages.update(abstract={'format':'lowerRoman','start':1},abstract_en={'format':'lowerRoman','start':None},toc={'format':'lowerRoman','start':None},body={'format':'decimal','start':1})
        self.review={'schema':tp.SCHEMA_V2,'source_sha256':r['source_sha256'],'review_status':'APPROVED','sections':dict.fromkeys(ts.ZONES,2),
                     'styles':f,'body_title':False,'reference_new_page':True,
                     'structure':{'page_numbers':pages,'abstract_modes':{'abstract':'separate','abstract_en':'separate'},'heading_numbering':'decimal3',
                                  'cover_table':{'geometry':{'widths':[1700,3000],'alignment':'center','borders':{}},'value_rule':'bottom_line','label_style':copy.deepcopy(f['cover_field']),'value_style':copy.deepcopy(f['cover_field'])},
                                  'cover_layout':{'source_range':[0,6],'field_labels':self.labels,'slots':[
                                      {'kind':'image','blocks':[0],'key':'logo','width_pt':100,'height_pt':50},
                                      {'kind':'label','blocks':[1]},{'kind':'gap','blocks':[2],'height_pt':20},
                                      {'kind':'title','blocks':[3]},{'kind':'fields','blocks':[4]},{'kind':'date','blocks':[5]},
                                      {'kind':'omit','blocks':[6],'reason':'section boundary'}]}}}
        self.review['sections']['cover']=1
    def spec(self):
        return {'title':'合成论文','blocks':[{'type':'heading','level':1,'text':'背景'},{'type':'paragraph','content':'正文。'},{'type':'figure','id':'f','caption':'合成图','path':self.png.name},{'type':'paragraph','content':['见图',{'ref':'f'},'。']}],
                'thesis':{'cover':{'label':'本科论文','images':{'logo':self.png.name},'fields':[{'label':k,'value':'示例'} for k in self.labels],'date':'2026年'},'abstract':{'paragraphs':['合成摘要。']}}}
    def build(self,s=None):
        item=tp.learn(self.ref,'base','planned',self.review,self.home)
        s=s or self.spec();s.setdefault('profile','CN_REPORT');src=self.root/'m.json';src.write_text(json.dumps(s),encoding='utf8');out=self.root/'new.docx'
        report=cli.build_document(src,out,template='planned',root=self.home);return item,s,out,report
    def test_layout_graphic_fields_and_safe_spacing(self):
        item,s,out,r=self.build();self.assertEqual(r['thesis']['plan_audit']['status'],'PASS')
        self.assertEqual(self.before,self.ref.read_bytes());self.assertNotIn('PRIVATE_',json.dumps(item))
        d=Document(out);self.assertEqual(len(d.tables[0].rows),6);self.assertEqual(len(d.inline_shapes),2)
        ids=[x.get('id') for x in d.element.xpath('.//wp:docPr')];self.assertEqual(len(set(ids)),len(ids))
        self.assertEqual(int(d.styles[tp.style_name('cover_label')].paragraph_format.line_spacing.pt),20)
        self.assertEqual(d.styles[tp.style_name('cover_label')].paragraph_format.line_spacing_rule.name,'AT_LEAST')
        self.assertEqual(cli.audit_document(out)['status'],'PASS')
        self.assertEqual(wd.gate(out)['word/document.xml'],sx.package(out)['word/document.xml'])
    def test_missing_field_and_image_rejected(self):
        for key in ('fields','images'):
            s=self.spec()
            if key=='fields':s['thesis']['cover'][key].pop()
            else:s['thesis']['cover'][key]={}
            if (self.home/'templates/planned.json').exists():(self.home/'templates/planned.json').unlink()
            with self.assertRaises(ValueError):self.build(s)
            self.assertFalse((self.root/'new.docx').exists())
    def test_source_mapping_rejected(self):
        self.review['structure']['cover_layout']['field_labels'][-1]='错误'
        with self.assertRaisesRegex(ValueError,'labels differ'):tp.learn(self.ref,'base','planned',self.review,self.home)
    def test_clipping_tamper_and_deleted_slot(self):
        item,s,out,r=self.build();d=Document(out);p=next(p for p in d.paragraphs if p.text=='本科论文');p.paragraph_format.line_spacing=Pt(20)
        bad=self.root/'clipped.docx';d.save(bad)
        self.assertEqual(cli.audit_document(bad)['layout_risk_audit']['issues'][0]['code'],'FIXED_LINE_BELOW_FONT')
        self.assertEqual(cli.audit_document(bad)['status'],'BLOCKED')
        d.inline_shapes[0].width=Pt(90);d.save(bad)
        audit=tp.audit(bad,item['thesis_plan'],s,item['profile']);self.assertEqual(audit['status'],'FAIL');self.assertIn('cover_layout_sequence',audit['failed'])


class WordSafety(unittest.TestCase):
    def test_explicit_consent_and_host(self):
        self.assertEqual(wd.run('probe')['code'],'CONFIRM_IDLE_REQUIRED')
        with patch.object(wd.os,'name','posix'):
            self.assertEqual(wd.run('probe',confirm_idle=True)['code'],'WINDOWS_REQUIRED')
    def test_unsafe_fields_never_enter_word(self):
        for value in ('DDE cmd','TOC \\o "1-3" \\h \\z \\u INCLUDETEXT','REF x \\d evil','HYPERLINK "https://example.com"'):
            with self.assertRaises(ValueError):wd._safe_instruction(value)
        for value in ('PAGE','REF aw_bookmark \\h','SEQ Table \\* ARABIC','TOC \\o "1-3" \\h \\z \\u'):
            wd._safe_instruction(value)
    def test_split_field_and_external_relationship_rejected(self):
        with TemporaryDirectory() as tmp:
            d=Document();p=d.add_paragraph()
            for kind,text in [('begin',None),(None,'DD'),(None,'E cmd'),('separate',None),('end',None)]:
                r=p.add_run()._r
                if kind:
                    f=OxmlElement('w:fldChar');f.set(sx.q('fldCharType'),kind)
                else:f=OxmlElement('w:instrText');f.text=text
                r.append(f)
            file=Path(tmp)/'bad.docx';d.save(file)
            with self.assertRaises(ValueError):wd.gate(file)
            d=Document();d.part.relate_to('https://example.com','http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',is_external=True);d.save(file)
            with self.assertRaisesRegex(ValueError,'external'):wd.gate(file)

    def test_simulated_worker_publication_and_content_guard(self):
        # Mock only the Windows host/worker; exercise actual local staging and
        # publication checks. This is not native COM evidence.
        from types import SimpleNamespace
        with TemporaryDirectory() as tmp:
            root=Path(tmp);d=Document();d.add_paragraph('synthetic');source=root/'source.docx';d.save(source)
            raw=source.read_bytes();out=root/'final.docx'
            result={'status':'PASS','phase':'reopen','pages':1,'toc_count':0,'save_reopen':'PASS'}
            with patch.object(wd,'os',SimpleNamespace(name='nt')),patch.object(wd,'_invoke',return_value=copy.deepcopy(result)):
                good=wd.run('finalize',source=source,out=out,confirm_idle=True)
            self.assertEqual(good['status'],'PASS');self.assertEqual(source.read_bytes(),raw);self.assertTrue(out.exists())
            def tamper(mode,stage,folder,timeout):
                changed=Document(stage);changed.add_paragraph('changed');changed.save(stage);return copy.deepcopy(result)
            bad=root/'bad.docx'
            with patch.object(wd,'os',SimpleNamespace(name='nt')),patch.object(wd,'_invoke',side_effect=tamper):
                self.assertEqual(wd.run('finalize',source=source,out=bad,confirm_idle=True)['code'],'CONTENT_CHANGED')
            self.assertFalse(bad.exists());self.assertEqual(source.read_bytes(),raw)
