"""Synthetic three-section template learning and reuse regressions."""
import copy
import importlib.util
import json
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

from paperfit import cli, templates, thesis_layout as tl, style_extraction as sx


def spec(label='SYNTHETIC'):
    return {'title':label+' 论文题目',
            'thesis':{'cover':{'institution':label+' 大学','fields':[{'label':'作者','value':label+' 作者'},{'label':'导师','value':label+' 导师'}]},
                      'abstract':{'paragraphs':[label+' 中文摘要测试。'],'keywords':['模板']},
                      'abstract_en':{'paragraphs':[label+' English abstract for formatting.'],'keywords':['layout']},
                      'body_header':label+' 页眉'},
            'blocks':[{'type':'heading','level':1,'text':'1 绪论'},
                      {'type':'paragraph','content':'本段是足够长的合成正文，用于验证论文模板的正文排版格式。这里没有真实研究内容，所有字段都为自动化测试服务。'},
                      {'type':'heading','level':2,'text':'1.1 背景'},
                      {'type':'paragraph','content':'这里提供另一个合成段落。'}]}


def write_json(path,obj):
    path.write_text(json.dumps(obj,ensure_ascii=False),encoding='utf-8');return path


class ThesisLayout(unittest.TestCase):
    def setUp(self):
        folder=tempfile.TemporaryDirectory();self.addCleanup(folder.cleanup)
        self.p=Path(folder.name);self.home=self.p/'home'
        self.source=write_json(self.p/'reference.json',spec('PRIVATE_SENTINEL'))
        self.ref=self.p/'reference.docx'
        cli.build_document(self.source,self.ref,builtin=True)

    def review(self,path=None):
        r=tl.inspect(path or self.ref);r['review_status']='APPROVED';return r

    def alternate(self):
        d=Document(self.ref)
        d.sections[0].left_margin=Inches(1.4)
        d.sections[1].left_margin=Inches(1.1)
        d.sections[1]._sectPr.find(qn('w:pgNumType')).set(qn('w:fmt'),'lowerRoman')
        d.styles['PF Cover Title'].font.size=Pt(18)
        for p in d.paragraphs:
            if p.text=='PRIVATE_SENTINEL 中文摘要测试。':p.runs[0].font.size=Pt(14)
            elif p.text=='PRIVATE_SENTINEL English abstract for formatting.':p.runs[0].font.size=Pt(11)
        d.sections[2].header.paragraphs[0].runs[0].font.size=Pt(9)
        dest=self.p/'alternate.docx';d.save(dest);return dest

    def test_new_thesis_switch_and_content_isolation(self):
        a=tl.learn(self.ref,'standard',self.review(),self.home)
        ref=self.alternate();b=tl.learn(ref,'alternate',self.review(ref),self.home)
        self.assertNotIn('PRIVATE_SENTINEL',json.dumps(b,ensure_ascii=False))
        self.assertNotIn('paragraphs',b['thesis_layout'])
        self.assertEqual(a['thesis_layout']['page_formats'],[None,'upperRoman','decimal'])
        self.assertEqual(b['thesis_layout']['page_formats'],[None,'lowerRoman','decimal'])
        src=write_json(self.p/'new.json',spec('NEW_CONTENT'))
        templates.set_default('alternate',self.home)
        for name,size,margin in [('standard',22,0.98),('alternate',18,1.4)]:
            out=self.p/('new-'+name+'.docx')
            report=cli.build_document(src,out,template=name if name=='standard' else None,root=self.home)
            self.assertTrue(report['thesis']['learned_layout']['body_xml_preserved'])
            self.assertEqual(report['thesis']['toc_state'],'UPDATE_REQUIRED')
            d=Document(out)
            title=next(p for p in d.paragraphs if p.text=='NEW_CONTENT 论文题目')
            self.assertEqual(title.style.font.size.pt,size)
            self.assertAlmostEqual(d.sections[0].left_margin.inches,margin,places=2)
            self.assertEqual(d.sections[2].header.paragraphs[0].text,'NEW_CONTENT 页眉')
            self.assertNotIn('PRIVATE_SENTINEL','\n'.join(p.text for p in d.paragraphs))
            if name=='alternate':
                for text,want in [('NEW_CONTENT 中文摘要测试。',14),('NEW_CONTENT English abstract for formatting.',11)]:
                    p=next(p for p in d.paragraphs if p.text==text);self.assertEqual(p.style.font.size.pt,want)
                self.assertEqual(d.sections[1].footer.paragraphs[0].text,'i')
                self.assertEqual(d.sections[2].header.paragraphs[0].style.font.size.pt,9)
        self.assertEqual(templates.default_name(self.home),'alternate')

    def test_stale_and_unconfirmed_review(self):
        for field,value in [('source_sha256','wrong'),('review_status','REVIEW_REQUIRED')]:
            r=self.review();r[field]=value
            with self.assertRaises(ValueError):tl.learn(self.ref,'bad',r,self.home)
        self.assertEqual(templates.list_templates(self.home),[])

    def test_duplicate_and_cross_section_mapping_rejected(self):
        for mode in ('duplicate','cross'):
            r=self.review();r['role_samples']['cover_title']=[r['role_samples']['abstract_heading'][0]] if mode=='cross' else [r['role_samples']['cover_title'][0]]*2
            with self.assertRaises(ValueError):tl.learn(self.ref,'bad',r,self.home)
        self.assertEqual(templates.list_templates(self.home),[])

    def test_unmapped_role_explicit_generic_fallback(self):
        r=self.review();del r['role_samples']['abstract_en_body']
        item=tl.learn(self.ref,'partial',r,self.home)
        self.assertEqual(item['thesis_layout']['unmapped_front_paragraphs'],1)
        out=self.p/'new.docx';report=cli.build_document(self.source,out,template='partial',root=self.home)
        self.assertIn('abstract_en_body',report['thesis']['learned_layout']['generic_roles'])

    def test_unsupported_page_structure_and_existing_template(self):
        r=self.review();tl.learn(self.ref,'saved',r,self.home)
        with self.assertRaises(ValueError):tl.learn(self.ref,'saved',r,self.home)
        d=Document(self.ref);d.sections[1]._sectPr.find(qn('w:cols')).set(qn('w:num'),'2')
        p=self.p/'multicol.docx';d.save(p)
        with self.assertRaises(ValueError):tl.inspect(p)
        d=Document(self.ref);d.sections[1]._sectPr.find(qn('w:pgNumType')).set(qn('w:start'),'3');p=self.p/'bad-pages.docx';d.save(p)
        with self.assertRaises(ValueError):tl.learn(p,'bad',self.review(p),self.home)

    def test_apply_preserves_body_and_blocks_overwrite(self):
        item=tl.learn(self.ref,'original',self.review(),self.home)
        out=self.p/'styled.docx';old=sx.package(self.ref);source_hash=sx.digest(self.ref.read_bytes())
        report=tl.apply(self.ref,out,item['thesis_layout']);new=sx.package(out)
        changed={n for n in old if old[n]!=new[n]}
        self.assertTrue(all(n in ('word/document.xml','word/styles.xml') or n.startswith(('word/header','word/footer')) for n in changed))
        self.assertTrue(report['body_xml_preserved']);self.assertEqual(sx.digest(self.ref.read_bytes()),source_hash)
        previous=out.read_bytes()
        with self.assertRaises(ValueError):tl.apply(self.ref,out,item['thesis_layout'])
        self.assertEqual(out.read_bytes(),previous)
        corrupt=copy.deepcopy(item['thesis_layout']);corrupt['geometry'][0]['pgMar']['left']='999999'
        with self.assertRaises(ValueError):tl.apply(self.ref,self.p/'corrupt.docx',corrupt)
        self.assertFalse((self.p/'corrupt.docx').exists())

    @unittest.skipUnless(importlib.util.find_spec('academic_mathtype'),'Optional MathType package not installed')
    def test_native_math_and_cross_reference_preserved(self):
        from paperfit import released_math, crossref_gate
        item=tl.learn(self.ref,'native',self.review(),self.home)
        obj=spec('MATH');obj['blocks'] += [{'type':'equation','id':'q','latex':r'\frac{x^2+1}{2}'},
                                        {'type':'paragraph','content':['由式（',{'ref':'q'},'）可知。']}]
        src=write_json(self.p/'math.json',obj)
        generic=self.p/'generic.docx';cli.build_document(src,generic,builtin=True)
        learned=self.p/'learned.docx';report=cli.build_document(src,learned,template='native',root=self.home)
        self.assertTrue(report['thesis']['learned_layout']['body_xml_preserved'])
        self.assertTrue(released_math.validate_docx(learned,1))
        before,after=sx.package(generic),sx.package(learned)
        ole=[n for n in before if n.startswith('word/embeddings/')]
        self.assertEqual(len(ole),1);self.assertTrue(all(before[n]==after[n] for n in ole))
        self.assertEqual(crossref_gate.audit(generic),crossref_gate.audit(learned))


    def test_independent_reference_role_review_and_toc(self):
        from docx.enum.style import WD_STYLE_TYPE
        from docx.oxml import OxmlElement
        from paperfit.report_layout import set_report_style
        from paperfit.word_engine import field
        d=Document()
        for name,size in [('Normal',12),('Heading 1',16),('UniCover',21),('UniAbstract',15),('TOC 1',10)]:
            st=d.styles[name] if name in d.styles else d.styles.add_style(name,WD_STYLE_TYPE.PARAGRAPH)
            st.font.size=Pt(size)
            set_report_style(st,{'latin':'Times New Roman','cjk':'宋体','heading':'黑体'})
        d.add_paragraph('REFERENCE_PRIVATE_TITLE',style='UniCover')
        d.add_section()
        d.add_paragraph('摘要',style='UniAbstract')
        d.add_paragraph('REFERENCE_PRIVATE_ABSTRACT')
        d.add_paragraph('目录',style='UniAbstract')
        d.add_paragraph('Old chapter text',style='TOC 1')
        d.add_section()
        d.add_heading('旧论文第一章',1)
        d.add_paragraph('这是一个独立创建的参考文档正文段落，特意提供足够长的合成文字来学习段落排版属性，内容不应进入新稿。')
        for i,sec in enumerate(d.sections):
            for story in (sec.header,sec.footer):story.is_linked_to_previous=False
            if i:
                pn=OxmlElement('w:pgNumType');pn.set(qn('w:fmt'),'lowerRoman' if i==1 else 'decimal');pn.set(qn('w:start'),'1');sec._sectPr.insert_element_before(pn,'w:cols')
                field(sec.footer.paragraphs[0],'PAGE','i' if i==1 else '1')
        ref=self.p/'independent.docx';d.save(ref)
        review=self.review(ref)
        cover=next(row for row in review['paragraphs'] if row['preview']=='REFERENCE_PRIVATE_TITLE')
        self.assertIsNone(cover['suggested_role'])
        review['role_samples']['cover_title']=[cover['index']]
        item=tl.learn(ref,'external',review,self.home)
        self.assertEqual(item['thesis_layout']['formats']['toc1']['r']['sz']['val'],'20')
        self.assertNotIn('REFERENCE_PRIVATE',json.dumps(item,ensure_ascii=False))
        source=write_json(self.p/'new-independent.json',spec('NEW_CONTENT'))
        out=self.p/'independent-new.docx'
        r=cli.build_document(source,out,template='external',root=self.home)
        doc=Document(out)
        self.assertEqual(doc.styles['TOC 1'].font.size.pt,10)
        self.assertEqual(next(p for p in doc.paragraphs if p.text=='NEW_CONTENT 论文题目').style.font.size.pt,21)
        self.assertEqual(doc.sections[1].footer.paragraphs[0].text,'i')
        self.assertTrue(r['thesis']['learned_layout']['body_xml_preserved'])
        self.assertNotIn('REFERENCE_PRIVATE',sx.package(out)['word/document.xml'].decode())

if __name__=='__main__':unittest.main()
