"""Independent multi-zone plans and native heading regressions."""
import copy
import importlib.util
import json
from pathlib import Path
import tempfile
import unittest
from docx import Document
from docx.shared import Inches
from docx.oxml import OxmlElement
from paperfit import cli, role_learning as rl, style_extraction as sx, templates, thesis_plan as tp, thesis_structure as ts, released_math
from test_role_learning import paragraph
from test_thesis_plan import formats


class StructureV2(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory();self.addCleanup(temp.cleanup);self.root=Path(temp.name);self.home=self.root/'home'
        self.ref=self.root/'ref.docx';d=Document()
        # independently authored six-zone reference; body samples direct formatted.
        for i in range(5):
            d.sections[-1].top_margin=Inches(.75+i*.1)
            paragraph(d,'PRIVATE_ZONE_'+str(i),12);d.add_section()
        d.sections[-1].top_margin=Inches(1.5)
        paragraph(d,'PRIVATE_TITLE',16)
        for i in range(1,5):paragraph(d,'PRIVATE_H'+str(i),15-i,style='Heading '+str(i))
        paragraph(d,'PRIVATE_BODY',12);d.save(self.ref)
        r=rl.inspect(self.ref);r.update(review_status='APPROVED',geometry_section=6)
        def loc(t):return next({'section':p['section'],'block':p['block']} for p in r['paragraphs'] if p['preview']==t)
        r['role_samples']={'title':[loc('PRIVATE_TITLE')],'body':[loc('PRIVATE_BODY')],**{'heading'+str(i):[loc('PRIVATE_H'+str(i))] for i in range(1,5)}}
        rl.learn(self.ref,'base',r,self.home);self.before=self.ref.read_bytes()
        f=formats();f['abstract_heading']['values']['bold']=True
        pages={k:{'format':'none','start':None} for k in ts.ZONES}
        pages.update(abstract={'format':'lowerRoman','start':1},abstract_en={'format':'lowerRoman','start':None},toc={'format':'lowerRoman','start':None},body={'format':'decimal','start':1})
        self.review={'schema':tp.SCHEMA_V2,'source_sha256':r['source_sha256'],'review_status':'APPROVED','sections':dict(zip(ts.ZONES,range(1,7))),
                     'styles':f,'body_title':False,'reference_new_page':True,
                     'structure':{'page_numbers':pages,'abstract_modes':{'abstract':'bracket_inline','abstract_en':'separate'},'heading_numbering':'chinese4',
                                  'cover_table':{'geometry':{'widths':[1700,3000],'alignment':'center','borders':{}},'value_rule':'bottom_line','label_style':copy.deepcopy(f['cover_field']),'value_style':copy.deepcopy(f['cover_field'])}}}
    def spec(self):
        headings=[(1,'背景'),(2,'原理'),(3,'方法'),(4,'步骤'),(4,'条件'),(2,'结果'),(3,'分析'),(1,'讨论'),(2,'结论')]
        return {'title':'合成研究','blocks':[{'type':'heading','level':l,'text':t} for l,t in headings]+
            [{'type':'paragraph','content':'合成文字。'},{'type':'table','id':'t','caption':'合成结果','rows':[['A','B'],['1','2']]},{'type':'paragraph','content':['见表',{'ref':'t'},'。']}],
            'thesis':{'cover':{'label':'论文','fields':[{'label':'姓名','value':'新作者'},{'label':'学院','value':'新学院'}],'date':'2026年12月'},'declarations':[{'title':'示例声明','paragraphs':['合成文本。']}],'abstract':{'paragraphs':['合成摘要。','第二段。'],'keywords':['关键词']},'abstract_en':{'paragraphs':['Synthetic abstract.']},'body_header':'论文','acknowledgements':['感谢测试。']}}
    def build(self,s=None):
        item=tp.learn(self.ref,'base','planned',self.review,self.home);s=s or self.spec();src=self.root/'manuscript.json';src.write_text(json.dumps(s,ensure_ascii=False),encoding='utf-8')
        out=self.root/'out.docx';r=cli.build_document(src,out,template='planned',root=self.home)
        s.setdefault('profile','CN_REPORT');return item,s,out,r
    def test_sections_inline_table_native(self):
        item,s,out,r=self.build()
        self.assertEqual(r['thesis']['plan_audit']['status'],'PASS');self.assertEqual(r['thesis']['sections'],list(ts.ZONES))
        d=Document(out);self.assertEqual(len(d.sections),6)
        self.assertAlmostEqual(d.sections[2].top_margin.inches,.95,places=2)
        self.assertEqual(d.tables[0].cell(1,1).text,'新学院')
        self.assertIn('2026年12月',[p.text for p in d.paragraphs])
        p=next(p for p in d.paragraphs if p.text.startswith('[摘要] '));self.assertTrue(p.runs[0].bold);self.assertEqual(p.runs[1].text,'合成摘要。')
        ref=sx.Reference(out);ps=[p for p in ref.section_blocks()[-1][1] if p.tag==sx.q('p') and ref.num_info(p)[0]]
        self.assertEqual(len(ps),9)
        self.assertEqual([ts.headings(s,'chinese4')[i][2] for i in range(9)],['一、','（一）','1.','（1）','（2）','（二）','1.','二、','（一）'])
        self.assertEqual(self.ref.read_bytes(),self.before)
        self.assertNotIn('PRIVATE_',json.dumps(item,ensure_ascii=False));self.assertNotIn('PRIVATE_',sx.package(out)['word/document.xml'].decode())
    def test_chinese_chapter_with_decimal_descendants(self):
        self.review['structure']['heading_numbering']='chapter_cn3'
        _,s,out,_=self.build()
        self.assertEqual([x[2] for x in ts.headings(s,'chapter_cn3')],
                         ['第一章','1.1','1.1.1',None,None,'1.2','1.2.1','第二章','2.1'])
        ref=sx.Reference(out)
        self.assertTrue(ts.numbering_audit(ref,ref.ps,s,'chapter_cn3'))
        legal=ref.num.findall('.//'+sx.q('isLgl'))[-1]
        legal.getparent().remove(legal)
        self.assertFalse(ts.numbering_audit(ref,ref.ps,s,'chapter_cn3'))

    def test_decimal_three_unnumbered_fourth(self):
        self.review['structure']['heading_numbering']='decimal3';item,s,out,r=self.build()
        ref=sx.Reference(out);self.assertTrue(ts.numbering_audit(ref,ref.section_blocks()[-1][1],s,'decimal3'))
        ps=[p for p in ref.section_blocks()[-1][1] if p.tag==sx.q('p') and ref.sid(p)=='AWLearnedUnnumberedHeading4']
        self.assertTrue(ps);self.assertTrue(all(ref.num_info(p)[0] is None for p in ps))
    def test_tamper_detects_page_number_table_and_native(self):
        item,s,out,r=self.build();d=Document(out)
        d.sections[3]._sectPr.find(sx.q('pgNumType')).set(sx.q('start'),'1')
        d.tables[0].cell(0,1).text='Changed'
        p=next(p for p in d.paragraphs if p.text=='方法')
        pp=p._p.pPr;pp.remove(sx.child(pp,'numPr'))
        bad=self.root/'bad.docx';d.save(bad)
        report=tp.audit(bad,item['thesis_plan'],s,item['profile'])
        self.assertEqual(report['status'],'FAIL');self.assertTrue({'abstract_en_page_number','cover_table','native_heading_numbering'}<=set(report['failed']))
    def test_skipped_zones_and_continuation(self):
        s=self.spec();del s['thesis']['declarations'];del s['thesis']['abstract_en'];s['thesis']['toc']=False
        self.review['structure']['page_numbers']['body']={'format':'lowerRoman','start':None}
        item,s,out,r=self.build(s);self.assertEqual(r['thesis']['sections'],['cover','abstract','body'])
        self.assertEqual(r['thesis']['plan_audit']['status'],'PASS')
    def test_invalid_numbering_and_policies_rejected(self):
        original=self.spec()
        for label in ('一、 背景','1.1. 背景','（一）背景'):
            s=copy.deepcopy(original);s['blocks'][0]['text']=label
            with self.assertRaisesRegex(ValueError,'bare heading'):ts.headings(s,'chinese4')
        st=copy.deepcopy(self.review['structure']);st['page_numbers']['abstract']['start']=None
        with self.assertRaises(ValueError):ts.active_pages(st,original['thesis'])
        review=copy.deepcopy(self.review);review['structure']['cover_table']['geometry']['widths']=[6000,6000]
        with self.assertRaises(ValueError):tp.learn(self.ref,'base','bad',review,self.home)
        self.assertFalse(templates.path_for('bad',self.home).exists())
    def test_abstract_metadata_review_and_generation(self):
        s=self.spec();s['thesis']['abstract']['title']='中文摘要题目';s['thesis']['abstract']['metadata']=['姓名：示例','专业：示例']
        self.review['structure']['abstract_metadata_styles']={'abstract_title':copy.deepcopy(self.review['styles']['cover_title']),'abstract_meta':copy.deepcopy(self.review['styles']['cover_field'])}
        item,s,out,r=self.build(s);d=Document(out)
        self.assertEqual(next(p for p in d.paragraphs if p.text=='中文摘要题目').style.name,tp.style_name('abstract_title'))
        self.assertEqual([p.text for p in d.paragraphs if p.style.name==tp.style_name('abstract_meta')],['姓名：示例','专业：示例'])
        self.assertEqual(r['thesis']['plan_audit']['status'],'PASS')
    def test_missing_metadata_role_blocks_publication(self):
        s=self.spec();s['thesis']['abstract']['metadata']=['姓名：示例']
        with self.assertRaisesRegex(ValueError,'reviewed role'):self.build(s)
        self.assertFalse((self.root/'out.docx').exists())
    def test_inspect_is_readonly(self):
        r=tp.inspect(self.ref);self.assertEqual(r['review_status'],'REVIEW_REQUIRED');self.assertEqual(len(r['sections_inventory']),6)
        self.assertEqual(self.ref.read_bytes(),self.before)
    @unittest.skipUnless(importlib.util.find_spec('academic_mathtype'),'Optional MathType backend')
    def test_native_ole_preserved(self):
        s=self.spec();s['blocks'] += [{'type':'equation','id':'eq','latex':r'\frac{x^2+1}{2}'},{'type':'paragraph','content':['见式',{'ref':'eq'},'。']}]
        body=copy.deepcopy(s);del body['thesis'];src=self.root/'body.json';src.write_text(json.dumps(body),encoding='utf-8')
        base=self.root/'body.docx';cli.build_document(src,base,template='base',root=self.home)
        item,s,out,r=self.build(s);x,y=sx.package(base),sx.package(out)
        ole=[n for n in x if n.startswith('word/embeddings/')];self.assertEqual(len(ole),1);self.assertTrue(all(x[n]==y[n] for n in ole))
        self.assertTrue(released_math.validate_docx(out,1));self.assertEqual(r['cross_reference_audit']['status'],'PASS')


    def test_toc_and_body_regressions(self):
        from paperfit.word_desktop import roundtrip_issues
        _,_,out,_=self.build()
        d=Document(out)
        rows=[p for p in d.paragraphs if p.style.name.lower().startswith('toc ') and p.text]
        self.assertTrue(rows)
        for row in rows:row.add_run('\t2')
        cached=self.root/'cached.docx'
        d.save(cached)
        self.assertEqual(roundtrip_issues(out,cached,1),[])
        rows[1].text='原理\t2'
        level=d.part.numbering_part.element.findall(sx.q('abstractNum'))[-1].findall(sx.q('lvl'))[1]
        sx.child(level,'numFmt').set(sx.q('val'),'none')
        d.save(cached)
        self.assertEqual(roundtrip_issues(out,cached,1),['HEADING_NUMBERING_CHANGED','TOC_LABEL_CHANGED'])

class StyleLinkTest(unittest.TestCase):
    def test_style_only_heading_has_explicit_level(self):
        from docx.enum.style import WD_STYLE_TYPE
        for scheme in ts.SCHEMES:
            doc=Document()
            for i in range(1,len(ts.SCHEMES[scheme])+1):
                doc.styles.add_style('AWLearnedUnnumberedHeading'+str(i),WD_STYLE_TYPE.PARAGRAPH)
            _,nid=ts.add_native_numbering(doc,[],{'blocks':[]},scheme)
            for i in range(len(ts.SCHEMES[scheme])):
                p=doc.add_paragraph('Added',style='AWLearnedUnnumberedHeading'+str(i+1))
                link=sx.child(sx.child(p.style.element,'pPr'),'numPr')
                self.assertEqual(sx.val(link,'ilvl'),str(i))
                self.assertEqual(sx.val(link,'numId'),str(nid))
if __name__=='__main__':unittest.main()
