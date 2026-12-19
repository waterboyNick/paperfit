"""Reader compatibility, real reflow and old-cache upgrade checks."""
from copy import deepcopy
from pathlib import Path
import shutil
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Pt

from paperfit import align, basic_structure, rich_fit, style_extraction as sx, thesis, toc_fields as tf, word_desktop

q=sx.q


def select(doc, native):
    """Resolve the two MC alternatives as a reader would, before reading fields."""
    root=deepcopy(doc._element)
    for ac in list(root.iter(tf.MC+'AlternateContent')):
        choice,fallback=ac
        assert choice.nsmap[choice.get('Requires')]==tf.W15
        for child in list(choice if native else fallback):
            ac.addprevious(child)
        ac.getparent().remove(ac)
    return root


class LiveContents(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root=Path(temp.name)
        self.source=self.root/'source.docx'
        self.out=self.root/'local.docx'
        doc=Document()
        doc.styles.add_style('PFPlantoc_heading',WD_STYLE_TYPE.PARAGRAPH)
        for i in (1,2):
            doc.styles.add_style('TOC '+str(i),WD_STYLE_TYPE.PARAGRAPH)
        doc.add_paragraph('Contents','PFPlantoc_heading')
        thesis.add_toc(doc,[(1,'Alpha'),(2,'Beta')])
        sec=doc.add_section()
        sec._sectPr.append(sx.elt('pgNumType',dict(fmt='decimal',start=1)))
        doc.add_heading('Alpha',level=1)
        doc.add_paragraph('A paragraph.')
        doc.add_heading('Beta',level=2)
        self.doc=doc

    def test_roundtrip_both_views_and_blank_cache(self):
        d=self.doc
        self.assertEqual(align.prepare_toc(d)['toc_links'],2)
        sec=d.sections[0]
        width=sec.page_width-sec.left_margin-sec.right_margin
        for row in align.rows(d):
            self.assertEqual(row.paragraph_format.tab_stops[0].position,width-Pt(1))
        d.save(self.source)
        d=Document(self.source)
        self.assertEqual([p.text for p in align.rows(d)],['Alpha\t','Beta\t'])
        for pages in ([1,2],[1,9],[1,11]):
            self.assertEqual(align.recache(d,pages),2)
            for native in (True,False):
                root=select(d,native)
                codes=[n.text.strip().split()[0] for n in root.iter(q('instrText'))]
                self.assertEqual(codes,(['TOC'] if native else [])+['PAGEREF']*2)
                self.assertEqual([n.text for n in root.iter(q('t'))],
                                 ['Contents','Alpha','1','Beta',str(pages[1]),'Alpha','A paragraph.','Beta'])
                markers=list(root.iter(q('fldChar')))
                self.assertEqual(len(markers),3*len(codes))
                depth=0
                for node in markers:
                    k=node.get(q('fldCharType'))
                    if k=='begin':
                        self.assertEqual(node.get(q('dirty')),'true')
                        depth+=1
                    elif k=='end':
                        depth-=1
                    self.assertGreaterEqual(depth,0)
                self.assertEqual(depth,0)
            self.assertEqual(len(list(d._element.iter(tf.MC+'AlternateContent'))),2)
        d.save(self.out)
        self.assertEqual(word_desktop.text_signature(word_desktop.gate(self.out)),
                         ['Contents','Alpha','A paragraph.','Beta'])

    def test_repeat_on_plain_legacy_nested_fields(self):
        d=self.doc
        align.cache(d,[1,1])
        for wrap in list(d._element.iter(tf.MC+'AlternateContent')):
            for child in list(wrap[0]):
                wrap.addprevious(child)
            wrap.getparent().remove(wrap)
        self.assertEqual(align.recache(d,[1,2]),2)
        self.assertEqual(len(list(d._element.iter(tf.MC+'AlternateContent'))),2)
        self.assertEqual(align.rows(d)[1].text,'Beta\t2')

    def test_reject_broken_and_ambiguous_links(self):
        self.doc.save(self.source)
        for case in ('unclosed','duplicate','lock','hidden','new_heading','link'):
            with self.subTest(case=case):
                d=Document(self.source)
                align.cache(d,[1,1])
                title=d.paragraphs[-1]._p
                if case=='unclosed':
                    title.remove(title.find(q('bookmarkEnd')))
                if case=='duplicate':
                    title.append(deepcopy(title.find(q('bookmarkStart'))))
                if case=='lock':
                    next(d._element.iter(q('fldChar'))).set(q('fldLock'),'1')
                if case=='hidden':
                    next(d._element.iter(tf.MC+'Fallback')).append(sx.elt('r'))
                if case=='new_heading':
                    d.add_heading('New heading',level=1)
                if case=='link':
                    list(d._element.iter(q('instrText')))[-1].text=' PAGEREF PFToc1 '
                with self.assertRaises(ValueError):
                    align.recache(d,[1,2])

    def test_settings_order_and_missing_optional_part(self):
        settings=self.doc.settings.element
        for val in ('0','1'):
            settings.append(sx.elt('updateFields',dict(val=val)))
        tf.request_refresh(settings)
        self.assertEqual(settings.xpath('./w:updateFields/@w:val'),['true'])
        self.assertLess(settings.index(settings.find(q('updateFields'))),settings.index(settings.find(q('compat'))))
        self.doc.save(self.source)
        parts=sx.package(self.source)
        del parts['word/settings.xml']
        rel='word/_rels/document.xml.rels'
        typ='[Content_Types].xml'
        tree=sx.xml(parts[rel])
        for n in list(tree):
            if n.get('Type')==RT.SETTINGS:
                tree.remove(n)
        parts[rel]=sx.serial(tree)
        types=sx.xml(parts[typ])
        types.remove(next(x for x in types if x.get('PartName')=='/word/settings.xml'))
        parts[typ]=sx.serial(types)
        with ZipFile(self.source,'w') as f:
            for k,v in parts.items():
                f.writestr(k,v)
        doc=Document(self.source)
        doc.sections[1].footer.is_linked_to_previous=False
        tf.refresh_package(parts, reserved_ids=doc.part.rels)
        basic_structure.save_copy(doc,self.out,parts,True)
        saved=sx.package(self.out)
        ids=[x.get('Id') for x in sx.xml(saved[rel])]
        self.assertEqual(len(ids),len(set(ids)))
        self.assertEqual(Document(self.out).settings.element.xpath('./w:updateFields/@w:val'),['true'])
        self.assertEqual(Document(self.out).sections[1].footer.part.partname,'/word/footer1.xml')

    def test_cache_and_display_have_separate_counts(self):
        align.cache(self.doc,[1,1])
        pages=[['contents','alpha....1','beta....2'],['alpha','1'],['beta','2']]
        check=rich_fit.toc_verification(self.doc,pages)
        self.assertEqual(check['matched'],1)
        self.assertEqual(check['cache_matched'],1)
        self.assertEqual(check['rendered_matched'],2)
        self.assertEqual(check['status'],'REVIEW_REQUIRED')

    def test_paired_preview_and_collision_protection(self):
        align.cache(self.doc,[1,1])
        self.doc.save(self.source)
        pdf=self.root/'render.pdf'
        pdf.write_bytes(b'paired')
        pages=[['contents','alpha....1','beta....2'],['alpha','1'],['beta','2']]
        with patch.object(align,'render',return_value=(pdf,pages)):
            report=rich_fit.audit_toc(self.source,out=self.out,preview=True)
            self.assertEqual(report['status'],'PASS')
            self.assertEqual(Path(report['preview']).read_bytes(),pdf.read_bytes())
            self.out.unlink()
            with self.assertRaises(ValueError):
                rich_fit.audit_toc(self.source,out=self.out,preview=True)
            self.assertFalse(self.out.exists())
            with self.assertRaises(ValueError):
                rich_fit.audit_toc(self.source,preview=True)

    @unittest.skipUnless(shutil.which('soffice') and shutil.which('pdftotext'),'Needs PDF render tools')
    def test_saved_cache_is_stale_but_visible_page_tracks_moved_heading(self):
        d=self.doc
        for p in align.rows(d):
            p.paragraph_format.line_spacing=Pt(20)
        align.cache(d,[1,1])
        tf.request_refresh(d.settings.element)
        d.paragraphs[-1].paragraph_format.page_break_before=True
        d.save(self.source)
        before=self.source.read_bytes()
        report=rich_fit.audit_toc(self.source,out=self.out,preview=True)
        self.assertEqual(report['previous']['cache_matched'],1)
        self.assertEqual(report['previous']['rendered_matched'],2)
        self.assertEqual(report['matched'],2)
        self.assertEqual(self.source.read_bytes(),before)
        self.assertEqual(align.rows(Document(self.out))[-1].text,'Beta\t2')

    def test_nonstandard_prefix_already_on_document(self):
        from docx.oxml import parse_xml
        from lxml.etree import tostring
        d=self.doc
        xml=tostring(d._element).replace(b'<w:document ',b'<w:document xmlns:other="'+tf.W15.encode()+b'" ',1)
        d.save(self.source)
        parts=sx.package(self.source)
        parts['word/document.xml']=sx.serial(parse_xml(xml))
        with ZipFile(self.source,'w') as f:
            for k,v in parts.items():
                f.writestr(k,v)
        d=Document(self.source)
        self.assertEqual(align.cache(d,[1,1]),2)
        self.assertEqual(align.recache(d,[1,2]),2)
        d.save(self.out)
        self.assertEqual(len(list(select(Document(self.out),True).iter(q('instrText')))),3)

    def test_protected_manuscript_is_only_read(self):
        d=self.doc
        align.cache(d,[1,1])
        d.settings.element.append(sx.elt('documentProtection',dict(enforcement='1')))
        d.save(self.source)
        before=self.source.read_bytes()
        with patch.object(align,'render',side_effect=AssertionError):
            with self.assertRaisesRegex(ValueError,'保护'):
                rich_fit.audit_toc(self.source,out=self.out)
        self.assertEqual(before,self.source.read_bytes())
        self.assertFalse(self.out.exists())

    def test_single_entry_has_one_native_boundary_pair(self):
        d=self.doc
        rows=align.rows(d)
        end=rows[-1]._p[-1]
        rows[0]._p.append(end)
        for p in [rows[1],d.paragraphs[-1]]:
            p._p.getparent().remove(p._p)
        self.assertEqual(align.cache(d,[1]),1)
        self.assertEqual(align.recache(d,[2]),1)
        self.assertEqual(len(list(select(d,True).iter(q('instrText')))),2)
        self.assertEqual(len(list(select(d,False).iter(q('instrText')))),1)
