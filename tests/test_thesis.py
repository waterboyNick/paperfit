"""Regression cases for generic thesis assembly and real pinned CSL assets."""
import importlib.util
import json
from pathlib import Path
import shutil
import tempfile
import unittest
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

from paperfit import bibliography, cli, crossref_gate, templates, thesis
from paperfit.report_layout import set_report_style


def spec():
    return {'title':'合成论文测试','profile':'CN_REPORT','schema_version':'2.0',
            'thesis':{'cover':{'institution':'示例大学','label':'本科毕业论文','fields':[{'label':'作者','value':'示例学生'}]},
                      'abstract':{'paragraphs':['合成摘要。'],'keywords':['排版','测试']},
                      'abstract_en':{'paragraphs':['Synthetic abstract.']},
                      'body_header':'合成页眉','acknowledgements':['合成致谢。']},
            'blocks':[{'type':'heading','level':1,'text':'1 绪论'},
                      {'type':'paragraph','content':'这是一段独立的合成正文内容，用于验证模板和毕业论文组装过程中能够保留原始文字。'},
                      {'type':'heading','level':2,'text':'1.1 子标题'},
                      {'type':'table','id':'tab','caption':'合成数据','rows':[['A','B'],['1','2']]},
                      {'type':'paragraph','content':['如表',{'ref':'tab'},'所示。']} ]}


def parts(path):
    with ZipFile(path) as z:return {n:z.read(n) for n in z.namelist()}


class Thesis(unittest.TestCase):
    def setUp(self):
        t=tempfile.TemporaryDirectory();self.addCleanup(t.cleanup);self.p=Path(t.name)
    def build(self,s,name='out',**kwargs):
        inp=self.p/(name+'.json');inp.write_text(json.dumps(s,ensure_ascii=False),encoding='utf-8')
        out=self.p/(name+'.docx');r=cli.build_document(inp,out,**kwargs);return r,out
    def test_three_sections_and_toc(self):
        s=spec();r,out=self.build(s,builtin=True)
        self.assertEqual(r['thesis']['toc_state'],'UPDATE_REQUIRED')
        self.assertTrue(r['thesis']['body_xml_preserved'])
        self.assertEqual(r['thesis']['toc_entries'],3)
        d=Document(out);self.assertEqual(len(d.sections),3)
        self.assertEqual([p.text for p in d.paragraphs].count(s['title']),1)
        self.assertEqual(d.sections[0].footer.paragraphs[0].text,'')
        self.assertEqual(d.sections[1].footer.paragraphs[0].text,'I')
        self.assertEqual(d.sections[2].footer.paragraphs[0].text,'1')
        self.assertEqual(d.sections[0].header.paragraphs[0].text,'')
        self.assertEqual(d.sections[1].header.paragraphs[0].text,'')
        self.assertEqual(d.sections[2].header.paragraphs[0].text,'合成页眉')
        self.assertIsNone(d.sections[0]._sectPr.find(qn('w:pgNumType')))
        for i,fmt in [(1,'upperRoman'),(2,'decimal')]:
            pn=d.sections[i]._sectPr.find(qn('w:pgNumType'))
            self.assertEqual((pn.get(qn('w:fmt')),pn.get(qn('w:start'))),(fmt,'1'))
        root=etree.fromstring(parts(out)['word/document.xml'])
        instr=[n.text.strip() for n in root.iter(qn('w:instrText'))]
        self.assertIn(r'TOC \o "1-3" \h \z \u',instr)
        self.assertEqual([p.text for p in d.paragraphs if p.style.name.startswith('TOC ')],['1 绪论','1.1 子标题','致谢'])
        self.assertEqual(crossref_gate.audit(out)['status'],'PASS')
    def test_no_toc_and_optional_front(self):
        s=spec();s['thesis']['toc']=False;del s['thesis']['abstract_en']
        r,out=self.build(s,builtin=True)
        self.assertEqual(r['thesis']['toc_state'],'NOT_REQUESTED')
        self.assertNotIn(b' TOC ',parts(out)['word/document.xml'])
    def test_invalid_configuration_preserves_original(self):
        s=spec();s['thesis']['cover']['fields']=[{'label':'作者'}]
        with self.assertRaises(ValueError):self.build(s,builtin=True)
        self.assertFalse((self.p/'out.docx').exists())
    def test_body_abstract_rejected(self):
        s=spec();s['blocks'].insert(0,{'type':'paragraph','style':'abstract','content':'重复摘要'})
        with self.assertRaisesRegex(ValueError,'abstracts'):self.build(s,builtin=True)
        self.assertFalse((self.p/'out.docx').exists())
    def test_learned_body_template(self):
        s=spec();base=dict(s);base.pop('thesis')
        _,ref=self.build(base,'reference',builtin=True)
        d=Document(ref);st=d.styles['Normal'];from docx.shared import Pt
        st.font.size=Pt(14);set_report_style(st,{'latin':'Arial','cjk':'楷体','heading':'黑体'});d.save(ref)
        home=self.p/'home';templates.learn(ref,'learned',home)
        r,out=self.build(s,template='learned',root=home)
        self.assertTrue(r['thesis']['body_xml_preserved'])
        d=Document(out)
        self.assertEqual(d.styles['AW Learned body'].font.size.pt,14)
        self.assertEqual(d.styles['PF Front Body'].font.size.pt,12)
    @unittest.skipUnless(importlib.util.find_spec('academic_mathtype'),'Optional MathType backend')
    def test_native_payload_survives_thesis_assembly(self):
        s=spec();s['blocks'].extend([{'type':'equation','id':'eq','latex':r'\frac{x^2+1}{2}'},
                                    {'type':'paragraph','content':['见式（',{'ref':'eq'},'）。']}])
        base=dict(s);base.pop('thesis');_,before=self.build(base,'before',builtin=True)
        r,out=self.build(s,builtin=True)
        a,b=parts(before),parts(out)
        keys=[k for k in a if k.startswith('word/embeddings/')]
        self.assertEqual(len(keys),1);self.assertTrue(all(a[k]==b[k] for k in keys))
        self.assertEqual(r['word']['equations'],1)
        self.assertTrue(r['thesis']['body_xml_preserved'])
        self.assertEqual(crossref_gate.audit(out)['status'],'PASS')


@unittest.skipUnless(shutil.which('pandoc'),'Pandoc required for actual CSL tests')
class NationalStyles(unittest.TestCase):
    def setUp(self):
        t=tempfile.TemporaryDirectory();self.addCleanup(t.cleanup);self.p=Path(t.name)
    def test_both_registered_styles_and_superscript(self):
        s=spec();s.pop('thesis');s['blocks'].append({'type':'paragraph','content':['合成引文',{'cite':['a','b','c']},'以及',{'cite':['a','c']},'。']})
        rows=[{'id':key,'type':'book','title':title,'author':[{'literal':author}], 'issued':{'date-parts':[[2024]]},
               'publisher':'示例出版社','publisher-place':'北京','language':'zh-CN'}
              for key,title,author in [('a','测试甲','作者甲'),('b','测试乙','作者乙'),('c','测试丙','作者丙')]]
        inp=self.p/'source.json';inp.write_text(json.dumps(s,ensure_ascii=False),encoding='utf-8')
        meta=self.p/'metadata.json';meta.write_text(json.dumps(rows,ensure_ascii=False),encoding='utf-8')
        for year in (2015,2025):
            with self.subTest(year=year):
                name=f'gbt7714-{year}';out=self.p/f'{year}.docx'
                r=cli.build_document(inp,out,builtin=True,metadata=meta,citation_style=name)
                self.assertEqual(r['bibliography_formatting']['style_sha256'],bibliography.REGISTERED_STYLES[name])
                self.assertEqual(r['bibliography_formatting']['rendered_groups'],{'a,b,c':'[1–3]','a,c':'[1,3]'})
                self.assertTrue(r['bibliography_formatting']['citation_superscript'])
                doc=Document(out);runs=[x for p in doc.paragraphs for x in p.runs if x.text in ('[1–3]','[1,3]')]
                self.assertEqual(len(runs),2);self.assertTrue(all(x.font.superscript for x in runs))
                ref=next(p.text for p in doc.paragraphs if p.text.startswith('[1] 作者甲'))
                self.assertIn('北京：示例出版社，2024' if year==2025 else '北京: 示例出版社, 2024',ref)
    def test_named_style_requires_metadata_and_exclusive_selection(self):
        inp=self.p/'source.json';inp.write_text(json.dumps(spec()),encoding='utf-8')
        for kwargs in [{'citation_style':'gbt7714-2025'}, {'citation_style':'gbt7714-2015','csl':bibliography.registered_style('gbt7714-2025')}]:
            with self.assertRaises(ValueError):cli.build_document(inp,self.p/'out.docx',builtin=True,**kwargs)
            self.assertFalse((self.p/'out.docx').exists())

if __name__=='__main__':unittest.main()
