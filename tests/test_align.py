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

    def test_passive_reference_never_renders_objects(self):
        from unittest.mock import patch
        from zipfile import ZipFile
        self.example('page')
        with ZipFile(self.reference,'a') as z:
            z.writestr('word/embeddings/oleObject1.bin',b'NEVER_COPY')
        before=self.reference.read_bytes()
        with patch.object(a,'render',side_effect=RuntimeError('candidate only')) as render:
            with self.assertRaisesRegex(RuntimeError,'candidate only'):
                a.align(self.reference,self.source,self.out,preview=True)
            self.assertEqual(render.call_args.args[0].name,'candidate.docx')
        result=a.align(self.reference,self.source,self.out)
        self.assertEqual(result['reference_mode'],'XML_ONLY')
        self.assertEqual(before,self.reference.read_bytes())
        with ZipFile(self.out) as z:
            self.assertFalse(any('embeddings/' in n for n in z.namelist()))
        with self.assertRaisesRegex(ValueError,'embedded'):
            a.align(self.source,self.reference,self.root/'forbidden.docx')

    def test_annotations_and_sdt(self):
        r=Document()
        r.add_paragraph('摘 要（居中）')
        r.add_page_break()
        r.add_paragraph('Abstract（bold）：text')
        r.add_page_break()
        para=r.add_paragraph('目  录')
        control=sx.elt('sdt')
        para._p.addprevious(control)
        content=sx.elt('sdtContent')
        control.append(content)
        content.append(para._p)
        r.add_paragraph('Private')._p.append(sx.elt('fldSimple',{'instr':'AUTHOR'}))
        r.save(self.reference)
        for role,text in zip(('abstract_heading','abstract_en_heading','toc_heading'),('摘要','Abstract','目录')):
            next(p for p in self.d.paragraphs if p.style.style_id=='PFPlan'+role).text=text
        self.d.save(self.source)
        result=a.align(self.reference,self.source,self.out)
        self.assertEqual(result['front_breaks'],['page','page'])
        self.assertEqual(result['reference_mode'],'XML_ONLY')
        self.assertFalse(Document(self.out)._element.xpath('//w:fldSimple'))

    def test_empty_spacers_are_not_page_break_evidence(self):
        self.example('flow')
        d=Document(self.reference)
        for i in range(8):
            d.paragraphs[1].insert_paragraph_before('')
        d.save(self.reference)
        result=a.align(self.reference,self.source,self.out)
        self.assertTrue(result['review_required'])
        self.assertEqual(result['front_breaks'][0],'review_spacers')

    def test_macro_reference_still_rejected(self):
        from zipfile import ZipFile
        self.example('page')
        with ZipFile(self.reference,'a') as z:
            z.writestr('word/vbaProject.bin',b'placeholder')
        with self.assertRaisesRegex(ValueError,'Macro'):
            a.align(self.reference,self.source,self.out)
        self.assertFalse(self.out.exists())

    def test_rendered_annotations_and_wrapped_inline(self):
        r=Document()
        r.add_paragraph('摘 要（居中）')
        r.add_paragraph('[Abstract] abcdefghijklmnopqrstuvwxyz')
        r.add_paragraph('目录')
        pages=[['摘要（居中）'],['[abstract]abcdefghi','jklmnopqrstuvwxyz'],['目录']]
        out=[['summary'],['resume'],['contents']]
        self.assertEqual(a.compare(r,self.d,pages,out),[(1,1),(2,2),(3,3)])
        with self.assertRaises(ValueError):
            a.compare(r,self.d,pages+[pages[1]],out)
