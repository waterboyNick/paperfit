import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZipFile
from docx import Document
from paperfit import cli, layout_loop as loop, style_extraction as sx


class Loop(TestCase):
    def setUp(self):
        tmp=TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root=Path(tmp.name)
        self.src=self.root/'source.docx'
        self.case=self.root/'case'
        self.out=self.root/'out.docx'
        self.plan=self.root/'plan.json'
        self.other=self.root/'variant.docx'
        self.lessons=self.root/'lessons'
        doc=Document()
        doc.add_heading('Private heading',1)
        doc.add_page_break()
        doc.add_paragraph('Private paragraph')
        doc.add_table(2,2).cell(0,0).text='Header'
        doc.save(self.src)
        self.original=self.src.read_bytes()
        self.lines=[['Private heading'],['Private paragraph','Header']]
        def render(path,root):
            pdf=Path(root)/'temp.pdf'
            pdf.write_bytes(b'fixture')
            return pdf,self.lines
        for token,value in [('align.office_command',dict(return_value='test')),
                            ('align.render',dict(side_effect=render)),('page_images',dict(return_value=[]))]:
            mock=patch('paperfit.layout_loop.'+token,**value)
            mock.start()
            self.addCleanup(mock.stop)

    def invoke(self,*args):
        opts=cli.parser().parse_args(['layout',str(self.src),'--case',str(self.case),*map(str,args)])
        data=loop.run(opts)
        self.assertEqual(self.src.read_bytes(),self.original)
        return data

    def trial(self,edits):
        self.plan.write_text(json.dumps(dict(source_sha256=loop.sha(self.src),reason='private reason',edits=edits)))
        return self.invoke('--plan',self.plan,*(['--candidate',self.other] if self.other.exists() else []))

    def pick(self,name,*extra):
        return self.invoke('--pick',name,'--out',self.out,'--why','private decision','--preview',*extra)

    def test_compare_choose_and_anonymous_history(self):
        base=self.invoke()
        self.assertIn('manual_break',[i['kind'] for i in base['signals']])
        edits=[{'ids':[1],'set':{'drop_break':True}},{'ids':[0],'set':{'keepNext':True,'after':2}},
               {'ids':[3],'set':{'cantSplit':True}}]
        r=self.trial(edits)
        self.assertEqual(r['id'],self.trial(edits)['id'])
        self.assertFalse(self.out.exists())
        self.assertEqual(r['baseline'],base['summary'])
        self.assertEqual(self.pick(r['id'],'--lessons',self.lessons)['status'],'SELECTED')
        self.assertEqual(len(Document(self.out).paragraphs),2)
        self.assertEqual(Document(self.out).tables[0].cell(0,0).text,'Header')
        self.assertTrue(self.out.with_suffix('.pdf').exists())
        self.assertNotIn('private',next(self.lessons.iterdir()).read_text().lower())
        self.assertEqual(len(self.invoke('--lessons',self.lessons)['previous_examples']),1)
        with self.assertRaises(ValueError):
            self.pick('base')

    def test_restore_and_stale_files(self):
        self.invoke()
        r=self.trial([dict(ids=[0],set={'after':4})])
        (Path(r['folder'])/'preview.pdf').write_bytes(b'edited')
        with self.assertRaises(ValueError):
            self.pick(r['id'])
        self.pick('base')
        self.assertEqual(self.out.read_bytes(),self.original)
        self.src.write_bytes(self.out.read_bytes()+b'changed')
        with self.assertRaises(ValueError):
            self.invoke()

    def test_forbid_text_line_height_and_assets(self):
        self.invoke()
        for key in ('text','font','asset','spacing'):
            parts=sx.package(self.src)
            doc=sx.xml(parts[loop.PART])
            if key=='text':
                next(doc.iter(sx.q('t'))).text='overwritten'
            elif key=='asset':
                parts['word/media/extra.png']=b'new'
            elif key=='spacing':
                next(doc.iter(sx.q('pPr'))).append(sx.elt('spacing',{'line':100}))
            else:
                next(doc.iter(sx.q('r'))).append(sx.elt('rPr'))
            parts[loop.PART]=sx.serial(doc)
            with ZipFile(self.other,'w') as z:
                for k,v in parts.items():
                    z.writestr(k,v)
            with self.assertRaises(ValueError):
                self.trial([])
        self.assertEqual([p.name for p in self.case.iterdir()],['base'])

    def test_custom_candidate_and_changed_render(self):
        self.invoke()
        doc=Document(self.src)
        doc.tables[0].rows[0]._tr.get_or_add_trPr().append(sx.elt('tblHeader'))
        doc.save(self.other)
        report=self.trial([])
        self.lines.append(['unexpected page'])
        with self.assertRaises(ValueError):
            self.pick(report['id'])
        self.assertFalse(self.out.exists())

    def test_invalid_proposals_and_missing_renderer(self):
        with patch.object(loop.align,'office_command',return_value=None):
            self.assertEqual(self.invoke()['visual'],'NOT_RUN')
        self.invoke()
        for idx,key,v in [(0,'drop_break',True),(2,'after',-1),(2,'font',12),(3,'keepNext',False)]:
            with self.assertRaises(ValueError):
                self.trial([dict(ids=[idx],set={key:v})])
        with self.assertRaises(ValueError):
            self.pick('../base')

    @patch.object(loop.align,'office_command',return_value=None)
    def test_host_pdf_roundtrip(self,_):
        pending=self.invoke()
        self.assertEqual(pending['visual'],'NOT_RUN')
        self.assertEqual(Path(pending['render_input']).read_bytes(),self.original)
        pdf=self.root/'session.pdf'
        pdf.write_bytes(b'%PDF-base')
        opts=['--host-pdf',pdf,'--renderer','session']
        with patch.object(loop.align,'pdf_pages',return_value=self.lines):
            self.assertEqual(self.invoke(*opts)['evidence'],'HOST_PDF')
            candidate=self.trial([dict(ids=[1],set={'drop_break':True})])
            with self.assertRaises(ValueError):
                self.invoke('--plan',self.plan,*opts)
            pdf.write_bytes(b'%PDF-trial')
            opts[-1]='other'
            with self.assertRaises(ValueError):
                self.invoke('--plan',self.plan,*opts)
            opts[-1]='session'
            result=self.invoke('--plan',self.plan,*opts)
            self.assertEqual(result['id'],candidate['id'])
            with self.assertRaises(ValueError):
                self.pick(result['id'])
            with self.assertRaises(ValueError):
                self.pick(result['id'],'--host-pdf',result['preview'],'--renderer','session')
            pdf.write_bytes(b'%PDF-fresh')
            with patch.object(loop.align,'pdf_pages',return_value=[sum(self.lines,[])]):
                with self.assertRaises(ValueError):
                    self.pick(result['id'],*opts)
            self.assertFalse(self.out.exists())
            chosen=self.pick(result['id'],*opts)
            self.assertEqual(chosen['evidence'],'HOST_PDF')
            self.assertEqual(chosen['desktop_word'],'NOT_RUN')
            self.assertEqual(self.out.read_bytes(),Path(candidate['render_input']).read_bytes())
            self.assertEqual(self.out.with_suffix('.pdf').read_bytes(),b'%PDF-trial')
            loop.align.render.assert_not_called()

    def test_host_requires_bound_request_and_matching_text(self):
        pdf=self.root/'session.pdf'
        pdf.write_bytes(b'%PDF-test')
        opts=['--host-pdf',pdf,'--renderer','session']
        with self.assertRaises(ValueError):
            self.invoke(*opts)
        pending=self.invoke('--prepare')
        with patch.object(loop.align,'pdf_pages',return_value=[['different document']]):
            with self.assertRaises(ValueError):
                self.invoke(*opts)
        Path(pending['render_input']).write_bytes(b'changed')
        with self.assertRaises(ValueError):
            self.invoke(*opts)
        self.assertFalse((self.case/'base').exists())
