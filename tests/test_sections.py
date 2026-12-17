"""A representative reference section can be selected without copying its contents."""
import json
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.shared import Pt, Inches

from paperfit import style_extraction as sx, templates, cli
from paperfit.report_layout import set_report_style


class ReferenceSections(unittest.TestCase):
    def setUp(self):
        t=tempfile.TemporaryDirectory();self.addCleanup(t.cleanup)
        self.p=Path(t.name);self.ref=self.p/'thesis.docx'
        d=Document()
        for name,size in [('Normal',14),('Title',24),('Heading 1',18)]:
            st=d.styles[name];st.font.size=Pt(size)
            st.paragraph_format.line_spacing=1.5
            set_report_style(st,{'latin':'Arial','cjk':'楷体','heading':'黑体'})
        cover=d.styles.add_style('CoverProse',WD_STYLE_TYPE.PARAGRAPH)
        cover.base_style=d.styles['Normal'];cover.font.size=Pt(28)
        d.sections[0].left_margin=Inches(.5)
        d.add_paragraph('COVER_ONLY_SENTINEL A long cover paragraph distinct from the thesis body, used only for a synthetic fixture.',style='CoverProse')
        d.add_table(rows=1,cols=1).cell(0,0).text='Cover table'
        d.add_section();d.sections[1].left_margin=Inches(1.4)
        d.add_heading('1 Research overview',1)
        d.add_paragraph('BODY_ONLY_SENTINEL This synthetic research paragraph is intentionally long enough for the body role extraction.')
        d.add_table(rows=1,cols=1).cell(0,0).text='Body table'
        d.sections[1].header.is_linked_to_previous=False
        d.sections[1].header.paragraphs[0].text='PRIVATE_HEADER_SENTINEL'
        d.save(self.ref)

    def test_select_section_and_reuse(self):
        summary=sx.inspect_sections(self.ref)
        self.assertEqual(len(summary['sections']),2)
        self.assertEqual([x['tables'] for x in summary['sections']],[1,1])
        self.assertEqual(summary['sections'][0]['geometry']['pgMar']['left'],'720')
        with self.assertRaises(ValueError):templates.learn(self.ref,'unspecified',self.p/'home')
        item=templates.learn(self.ref,'thesis-body',self.p/'home',section_index=2)
        profile=item['profile']
        self.assertEqual(profile['source_section'],2)
        self.assertEqual(profile['source_section_count'],2)
        self.assertEqual(profile['roles']['body']['r']['sz']['val'],'28')
        self.assertEqual(profile['roles']['cell']['samples'],1)
        self.assertEqual(profile['geometry']['pgMar']['left'],'2016')
        self.assertNotIn('SENTINEL',json.dumps(item,ensure_ascii=False))
        s=self.p/'new.json';s.write_text(json.dumps({'title':'New draft','blocks':[{'type':'paragraph','content':'New body text only.'}]}),encoding='utf-8')
        out=self.p/'out.docx';cli.build_document(s,out,template='thesis-body',root=self.p/'home')
        self.assertAlmostEqual(Document(out).sections[0].left_margin.inches,1.4)
        self.assertNotIn('SENTINEL',sx.package(out)['word/document.xml'].decode())

    def test_invalid_or_multicolumn_section(self):
        for index in (0,3):
            with self.assertRaises(ValueError):sx.extract(self.ref,index)
        d=Document(self.ref);d.sections[1]._sectPr.find(qn('w:cols')).set(qn('w:num'),'2');d.save(self.ref)
        with self.assertRaisesRegex(ValueError,'single-column'):sx.extract(self.ref,2)
        self.assertEqual(sx.extract(self.ref,1)['source_section'],1)

if __name__=='__main__':unittest.main()
