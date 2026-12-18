from pathlib import Path
import shutil
import tempfile
import unittest

from docx import Document
from docx.enum.style import WD_STYLE_TYPE

from paperfit import align as a, style_extraction as sx


class Alignment(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root=Path(tmp.name)
        self.source=self.root/'input.docx'
        self.reference=self.root/'example.docx'
        self.out=self.root/'output.docx'
        d=Document()
        d.add_paragraph('Different institute')
        for role,title in [('abstract_heading','Summary'),('abstract_en_heading','Resume'),
                           ('toc_heading','Contents')]:
            d.add_section()
            d.styles.add_style('PFPlan'+role,WD_STYLE_TYPE.PARAGRAPH)
            d.add_paragraph(title,'PFPlan'+role)
        titles=['1 North','1.1 Coast','2 South']
        d.styles.add_style('TOC1',WD_STYLE_TYPE.PARAGRAPH)
        for i,t in enumerate(titles):
            p=d.add_paragraph(style='TOC1')
            if not i:
                p.add_run()._r.append(sx.elt('fldChar',{'fldCharType':'begin'}))
                code=sx.elt('instrText')
                code.text=r' TOC \o "1-2" \h \z \u '
                p.add_run()._r.append(code)
                p.add_run()._r.append(sx.elt('fldChar',{'fldCharType':'separate'}))
            p.add_run(t)
        p.add_run()._r.append(sx.elt('fldChar',{'fldCharType':'end'}))
        sec=d.add_section()
        sec._sectPr.append(sx.elt('pgNumType',{'fmt':'decimal','start':1}))
        sec.footer.is_linked_to_previous=False
        p=sec.footer.paragraphs[0]
        p.add_run()._r.append(sx.elt('fldChar',{'fldCharType':'begin'}))
        code=sx.elt('instrText')
        code.text=' PAGE '
        p.add_run()._r.append(code)
        p.add_run()._r.append(sx.elt('fldChar',{'fldCharType':'end'}))
        for i in (1,2):
            d.styles.add_style('AWLearnedUnnumberedHeading'+str(i),WD_STYLE_TYPE.PARAGRAPH)
        for title in titles:
            d.add_paragraph(title,'AWLearnedUnnumberedHeading'+str(1+title.count('.')))
        d.save(self.source)
        self.d=d

    def example(self,mode):
        r=Document()
        r.add_paragraph('Summary')
        if mode=='section':
            r.add_section()
        p=r.add_paragraph('Resume')
        p.paragraph_format.page_break_before=mode=='page'
        r.add_page_break()
        r.add_paragraph('Contents')
        r.save(self.reference)

    def test_front_policies(self):
        before=self.source.read_bytes()
        for mode in ('flow','page','section'):
            with self.subTest(mode=mode):
                self.example(mode)
                out=self.root/(mode+'.docx')
                result=a.align(self.reference,self.source,out,'decimal3')
                self.assertEqual(result['front_breaks'],[mode,'page'])
                self.assertEqual(result['toc'],'UPDATE_REQUIRED')
                d=Document(out)
                self.assertEqual(len(d.sections),4 if mode=='section' else 3)
                self.assertEqual(len(d._element.xpath('./w:body/w:p/w:pPr/w:numPr')),3)
                self.assertEqual(d.paragraphs[-2].text,'Coast')
                self.assertEqual(self.source.read_bytes(),before)
                with self.assertRaises(ValueError):
                    a.align(self.reference,self.source,out)

    def test_discontinuous_numbering(self):
        self.example('page')
        self.d.paragraphs[-1].text='5 South'
        self.d.save(self.source)
        with self.assertRaisesRegex(ValueError,'sequence'):
            a.align(self.reference,self.source,self.out,'decimal3')
        self.assertFalse(self.out.exists())

    def test_ambiguous(self):
        self.example('flow')
        d=Document(self.reference)
        d.add_paragraph('Summary')
        d.save(self.reference)
        with self.assertRaisesRegex(ValueError,'ambiguous'):
            a.align(self.reference,self.source,self.out)
        self.assertFalse(self.out.exists())

    def test_restart(self):
        self.example('flow')
        for i in [1,2]:
            self.d.sections[i]._sectPr.append(sx.elt('pgNumType',{'fmt':'upperRoman','start':1}))
        self.d.save(self.source)
        with self.assertRaisesRegex(ValueError,'restart'):
            a.align(self.reference,self.source,self.out)

    @unittest.skipUnless(shutil.which('soffice') and shutil.which('pdftotext'),'Needs PDF render tools')
    def test_separate_and_insert(self):
        self.example('page')
        result=a.align(self.reference,self.source,self.out,'decimal3',True)
        self.assertEqual(result['pages'],[1,1,1])
        self.assertNotEqual(result['front_pages'][0][1],result['front_pages'][1][1])
        d=Document(self.out)
        anchor=d.paragraphs[-2]
        anchor.insert_paragraph_before('Inserted',anchor.style)
        d.save(self.root/'edit.docx')
        _,pages=a.render(self.root/'edit.docx',self.root)
        self.assertIn('1.1inserted',pages[-1])
        self.assertIn('1.2coast',pages[-1])
