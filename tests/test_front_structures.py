"""External-style cover tables and Word TOC SDTs: synthetic fixtures only."""
import copy
import importlib.util
import json
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

from paperfit import cli, thesis_layout as tl, style_extraction as sx
from test_thesis_layout import spec, write_json


def fixture(source, output):
    d=Document(source)
    fields=[p for p in d.paragraphs if p.style.name=='PF Cover Field']
    t=d.add_table(rows=len(fields),cols=2)
    t.alignment=WD_TABLE_ALIGNMENT.CENTER;t.autofit=False
    for col,width in zip(t.columns,(1.35,3.35)):col.width=Inches(width)
    for i,p in enumerate(fields):
        label,value=p.text.split('：',1)
        for j,v in enumerate((label,value)):
            c=t.cell(i,j);c.width=Inches((1.35,3.35)[j]);cp=c.paragraphs[0]
            cp.style='PF Cover Field';cp.add_run(v).font.size=Pt(13 if j==0 else 15)
    borders=OxmlElement('w:tblBorders')
    for k in ('top','left','bottom','right','insideH','insideV'):
        n=OxmlElement('w:'+k);n.set(qn('w:val'),'single' if k in ('bottom','insideH') else 'nil');n.set(qn('w:sz'),'4');n.set(qn('w:color'),'000000');borders.append(n)
    t._tbl.tblPr.insert_element_before(borders,'w:tblLayout')
    fields[0]._p.addprevious(t._tbl)
    for p in fields:p._p.getparent().remove(p._p)
    entries=[p for p in d.paragraphs if p.style.name.startswith('TOC ')]
    d.styles['TOC 1'].font.size=Pt(10)
    d.styles['TOC 2'].font.size=Pt(9)
    sdt=OxmlElement('w:sdt');pr=OxmlElement('w:sdtPr');obj=OxmlElement('w:docPartObj');gallery=OxmlElement('w:docPartGallery');gallery.set(qn('w:val'),'Table of Contents');obj.append(gallery);pr.append(obj);sdt.append(pr)
    content=OxmlElement('w:sdtContent');sdt.append(content)
    entries[0]._p.addprevious(sdt)
    for p in entries:content.append(p._p)
    d.save(output)


class FrontStructures(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory();self.addCleanup(tmp.cleanup);self.p=Path(tmp.name);self.home=self.p/'home'
        self.src=write_json(self.p/'spec.json',spec('REFERENCE_PRIVATE'))
        base=self.p/'base.docx';cli.build_document(self.src,base,builtin=True)
        self.ref=self.p/'table-reference.docx';fixture(base,self.ref)

    def review(self):
        r=tl.inspect(self.ref);r['review_status']='APPROVED';r['cover_table_review']['approved']=True;return r

    def test_table_and_toc_learning_reuse(self):
        r=self.review();self.assertTrue(r['native_toc_control']);self.assertEqual(len(r['cover_table_review']['rows']),2)
        item=tl.learn(self.ref,'school',r,self.home);layout=item['thesis_layout']
        self.assertNotIn('REFERENCE_PRIVATE',json.dumps(item,ensure_ascii=False))
        self.assertEqual(layout['cover_table']['geometry']['widths'],[1944,4824])
        self.assertEqual([f['r']['sz']['val'] for f in layout['cover_table']['formats']],['26','30'])
        self.assertEqual(layout['formats']['toc1']['r']['sz']['val'],'20')
        self.assertEqual(layout['formats']['toc2']['r']['sz']['val'],'18')
        obj=spec('NEW');obj['thesis']['cover']['fields'].append({'label':'学号：类型','value':'001：A'})
        src=write_json(self.p/'new.json',obj);out=self.p/'new.docx'
        report=cli.build_document(src,out,template='school',root=self.home)
        self.assertEqual(report['thesis']['learned_layout']['cover_table'],'APPLIED')
        self.assertTrue(report['thesis']['learned_layout']['body_xml_preserved'])
        d=Document(out);self.assertEqual(len(d.tables),1)
        self.assertEqual([[c.text for c in row.cells] for row in d.tables[0].rows],[[x['label'],x['value']] for x in obj['thesis']['cover']['fields']])
        self.assertEqual(d.tables[0].cell(0,0).paragraphs[0].style.font.size.pt,13)
        self.assertEqual(d.tables[0].cell(0,1).paragraphs[0].style.font.size.pt,15)
        self.assertEqual(d.styles['TOC 1'].font.size.pt,10)
        xml=sx.package(out)['word/document.xml'].decode()
        self.assertNotIn('REFERENCE_PRIVATE',xml);self.assertNotIn('w:sdtContent',xml)
        self.assertEqual(report['thesis']['toc_state'],'UPDATE_REQUIRED')

    def test_table_review_required_and_bound(self):
        for mode in ('unapproved','altered'):
            r=self.review()
            if mode=='unapproved':r['cover_table_review']['approved']=False
            else:r['cover_table_review']['geometry']['widths'][0]=1000
            with self.assertRaises(ValueError):tl.learn(self.ref,'bad',r,self.home)
        self.assertFalse((self.home/'templates'/'bad.json').exists())

    def test_unsupported_merged_cover_and_unrelated_control(self):
        d=Document(self.ref);d.tables[0].cell(0,0).merge(d.tables[0].cell(0,1));p=self.p/'merged.docx';d.save(p)
        with self.assertRaises(ValueError):tl.inspect(p)
        d=Document(self.ref);gallery=d.element.xpath('.//w:docPartGallery')[0];gallery.set(qn('w:val'),'Unknown control');p=self.p/'unknown.docx';d.save(p)
        with self.assertRaises(ValueError):tl.inspect(p)

    def test_cover_field_mismatch_and_width_guard(self):
        item=tl.learn(self.ref,'school',self.review(),self.home);layout=item['thesis_layout']
        source=self.p/'base.docx';out=self.p/'bad.docx';wrong=spec('NEW')['thesis']['cover']['fields']
        with self.assertRaises(ValueError):tl.apply(source,out,layout,cover_fields=wrong)
        corrupt=copy.deepcopy(layout);corrupt['cover_table']['geometry']['widths']=[10000,10000]
        with self.assertRaises(ValueError):tl.validate_layout(corrupt)
        self.assertFalse(out.exists())

    @unittest.skipUnless(importlib.util.find_spec('academic_mathtype'),'Optional MathType package not installed')
    def test_native_equation_survives_cover_rebuild(self):
        from paperfit import released_math, crossref_gate
        tl.learn(self.ref,'school',self.review(),self.home)
        obj=spec('MATH');obj['blocks'] += [{'type':'equation','id':'q','latex':r'\frac{x^2+1}{2}'},{'type':'paragraph','content':['由式（',{'ref':'q'},'）可知。']}]
        src=write_json(self.p/'math.json',obj);a=self.p/'generic.docx';b=self.p/'learned.docx'
        cli.build_document(src,a,builtin=True);cli.build_document(src,b,template='school',root=self.home)
        x,y=sx.package(a),sx.package(b);ole=[n for n in x if n.startswith('word/embeddings/')]
        self.assertEqual(len(ole),1);self.assertTrue(all(x[n]==y[n] for n in ole));self.assertTrue(released_math.validate_docx(b,1))
        self.assertEqual(crossref_gate.audit(a),crossref_gate.audit(b))


if __name__=='__main__':unittest.main()
