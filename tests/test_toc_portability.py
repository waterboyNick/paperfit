"""Only publish a pagination cache consistent with an independent final render."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from docx import Document
from docx.enum.style import WD_STYLE_TYPE

from paperfit import align, rich_fit, style_extraction as sx, thesis, word_desktop


class PortableTOC(TestCase):
    def setUp(self):
        root=TemporaryDirectory()
        self.addCleanup(root.cleanup)
        self.root=Path(root.name)
        self.source=self.root/'original.docx'
        self.out=self.root/'reflow.docx'
        doc=Document()
        doc.styles.add_style('PFPlantoc_heading',WD_STYLE_TYPE.PARAGRAPH)
        for i in (1,2):
            doc.styles.add_style('TOC '+str(i),WD_STYLE_TYPE.PARAGRAPH)
        doc.add_paragraph('目录','PFPlantoc_heading')
        thesis.add_toc(doc,[(1,'Main'),(2,'Late')])
        sec=doc.add_section()
        sec._sectPr.append(sx.elt('pgNumType',dict(fmt='decimal',start=1)))
        doc.add_paragraph('Main','Heading 1')
        doc.add_paragraph('Late','Heading 2')
        for p in align.rows(doc):
            end=p._p.xpath('./w:r[w:fldChar[@w:fldCharType="end"]]')
            p.add_run('\t1')
            if end:
                p._p.append(end[0])
        doc.save(self.source)
        self.pages=[['目录','main....1','late....1'],['main','1'],['late','2']]
        self.after=[['目录','main....1','late....2'],['main','1'],['late','2']]

    def test_pdf_only_does_not_start_office(self):
        with patch.object(align,'render',side_effect=AssertionError), \
             patch.object(align,'pdf_pages',return_value=self.pages):
            pdf=self.root/'preview.pdf'
            pdf.touch()
            result=rich_fit.audit_toc(self.source,pdf)
            self.assertEqual(result['matched'],1)
            self.assertEqual(result['scope'],'supplied_pdf')
            self.assertEqual(result['mismatches'],[
                dict(label='Late',cached=1,printed=1,actual=2)])
            with self.assertRaises(ValueError):
                rich_fit.audit_toc(self.source,pdf,out=self.out)

    def test_refresh_adds_page_fields_and_preserves_source(self):
        original=self.source.read_bytes()
        with patch.object(align,'render',side_effect=[(None,self.pages),(None,self.after)]):
            result=rich_fit.audit_toc(self.source,out=self.out)
        self.assertEqual(self.source.read_bytes(),original)
        self.assertEqual(result['status'],'PASS')
        self.assertEqual(result['links'],2)
        self.assertEqual(result['matched'],2)
        self.assertEqual(result['previous']['matched'],1)
        self.assertEqual(word_desktop.text_signature(word_desktop.gate(self.out)),['目录','Main','Late'])
        doc=Document(self.out)
        for row,title in zip(align.rows(doc),doc.paragraphs[-2:]):
            name=title._p.xpath('./w:bookmarkStart/@w:name')[0]
            self.assertIn(' PAGEREF '+name+r' \h ',row._p.xpath('.//w:instrText/text()'))
        self.assertEqual(align.recache(doc,[1,3]),2)
        self.assertEqual(align.rows(doc)[1].text,'Late\t3')
        with self.assertRaises(ValueError):
            rich_fit.audit_toc(self.source,out=self.out)

    def test_reject_links_to_unrelated_headings(self):
        doc=Document(self.source)
        doc.paragraphs[-1].text='Unknown'
        doc.save(self.source)
        with patch.object(align,'render',return_value=(None,self.pages)), self.assertRaises(ValueError):
            rich_fit.audit_toc(self.source,out=self.out)
        self.assertFalse(self.out.exists())

    def test_do_not_publish_when_pdf_cache_still_outdated(self):
        with patch.object(align,'render',return_value=(None,self.pages)):
            result=rich_fit.audit_toc(self.source,out=self.out)
        self.assertEqual(result['status'],'REVIEW_REQUIRED')
        self.assertEqual(result['mismatches'],[
            dict(label='Late',cached=2,printed=1,actual=2)])
        self.assertFalse(self.out.exists())
