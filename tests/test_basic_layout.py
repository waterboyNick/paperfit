"""Formatting a draft without assuming a school or a Word style template."""
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, RGBColor
from PIL import Image

from paperfit import reformat, style_extraction as sx


class BasicLayout(unittest.TestCase):
    def setUp(self):
        td=tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.root=Path(td.name)
        self.src=self.root/'draft.docx'
        self.out=self.root/'new.docx'
        self.doc=Document()
        self.doc.add_heading('小标题',4)
        self.doc.add_paragraph('正文中的').add_run('强调').italic=True

    def format_doc(self,layout=None):
        self.doc.save(self.src)
        before=self.src.read_bytes()
        review=None
        if layout is not None:
            review=reformat.inspect(self.src)
            review['layout']=layout
        self.result=reformat.apply(self.src,None,self.out,publication=True,review=review)
        self.assertEqual(self.src.read_bytes(),before)
        return Document(self.out)

    def table(self,caption='表1 测量结果'):
        if caption:
            self.doc.add_paragraph(caption)
        t=self.doc.add_table(rows=3,cols=2,style='Table Grid')
        for i,c in enumerate(t._cells):
            c.text=str(i)
        for c in t.rows[0].cells:
            c._tc.tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="123456"/>'))
        t.cell(0,0).paragraphs[0].runs[0].font.color.rgb=RGBColor.from_string('FFFFFF')
        return t

    def test_complex_portrait_fit_preserves_math_and_picture_data(self):
        p=self.root/'plot.png'
        Image.new('RGB',(180,90),'#003456').save(p)
        self.doc.add_picture(str(p),width=Inches(7))
        self.doc.add_paragraph()._p.append(parse_xml(
            f'<m:oMath {nsdecls("m")}><m:r><m:t>x+y</m:t></m:r></m:oMath>'))
        table=self.table()
        for j,w in enumerate([2,5]):
            table.columns[j].width=Inches(w)
            for c in table.columns[j].cells:
                c.width=Inches(w)
        new=self.format_doc()
        self.assertEqual(self.result['academic_tables'],[0])
        self.assertEqual(self.result['resized_images'],1)
        sec=new.sections[0]
        self.assertAlmostEqual(sec.page_width.mm,210,delta=.1)
        self.assertAlmostEqual(sec.page_height.mm,297,delta=.1)
        frame=sec.page_width-sec.left_margin-sec.right_margin
        self.assertEqual(new.inline_shapes[0].width,frame-20*12700)
        self.assertAlmostEqual(new.inline_shapes[0].width/new.inline_shapes[0].height,2,places=4)
        orig,formatted=map(sx.package,[self.src,self.out])
        self.assertEqual(orig['word/media/image1.png'],formatted['word/media/image1.png'])
        self.assertEqual(self.doc._element.xpath('//m:t/text()'),new._element.xpath('//m:t/text()'))
        t=new.tables[0]
        self.assertEqual(sum(c.width for c in t.columns),frame)
        self.assertAlmostEqual(t.columns[0].width/frame,2/7,places=3)
        self.assertEqual([n.tag for n in t._tbl.xpath('./w:tblPr/w:tblBorders/*[@w:val="single"]')],
                         [qn('w:top'),qn('w:bottom')])
        self.assertEqual(len(t._tbl.xpath('./w:tr[1]//w:tcBorders/w:bottom')),2)
        self.assertFalse(t._tbl.xpath('.//w:shd|./w:tblPr/w:tblStyle'))
        self.assertEqual(t._tbl.xpath('.//w:t/text()'),table._tbl.xpath('.//w:t/text()'))
        self.assertEqual(str(t.cell(0,0).paragraphs[0].runs[0].font.color.rgb),'000000')

    def test_headings_uniform_body_emphasis_preserved(self):
        heading=self.doc.paragraphs[0].runs[0]
        heading.italic=True
        heading.font.color.rgb=RGBColor.from_string('000088')
        new=self.format_doc()
        title=new.paragraphs[0].runs[0]
        self.assertEqual(str(title.font.color.rgb),'000000')
        self.assertFalse(title.italic)
        self.assertTrue(title.bold)
        self.assertTrue(new.paragraphs[1].runs[1].italic)

    def test_preserve_layout_by_review(self):
        self.table()
        new=self.format_doc(dict(tables='preserve',paper='preserve',headings='preserve'))
        self.assertEqual(self.result['academic_tables'],[])
        self.assertEqual(new.sections[0].page_width,self.doc.sections[0].page_width)
        self.assertTrue(new.tables[0]._tbl.xpath('.//w:shd'))
        self.assertIsNone(new.paragraphs[0].runs[0].font.size)
        self.assertFalse(self.result['layout_notes'])

    def test_keep_non_data_layout_and_merged_cells(self):
        table=self.table()
        table.cell(0,0).merge(table.cell(0,1))
        new=self.format_doc(dict(tables='three_line'))
        self.assertEqual(self.result['academic_tables'],[])
        self.assertEqual(new.sections[0].page_width,self.doc.sections[0].page_width)
        self.assertTrue(new.tables[0]._tbl.xpath('.//w:gridSpan'))
        self.assertTrue(self.result['layout_notes'])

    def test_agent_can_recognize_uncaptioned_table(self):
        self.table(caption=None)
        self.format_doc(dict(tables='three_line'))
        self.assertEqual(self.result['academic_tables'],[0])

    def test_keep_highlighted_data(self):
        table=self.table()
        table.cell(1,0)._tc.tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="ABCDEF"/>'))
        new=self.format_doc()
        self.assertEqual(self.result['academic_tables'],[])
        self.assertTrue(new.tables[0]._tbl.xpath('.//w:shd[@w:fill="ABCDEF"]'))

    def test_independent_table_decisions_require_valid_positions(self):
        self.table()
        self.table('表2 对照试验')
        self.table(caption=None)
        new=self.format_doc(dict(table_overrides={'0':'preserve','2':'three_line'}))
        self.assertEqual(self.result['academic_tables'],[1,2])
        self.assertTrue(new.tables[0]._tbl.xpath('.//w:shd'))
        self.assertFalse(new.tables[2]._tbl.xpath('.//w:shd'))
        info=reformat.inspect(self.src)['tables']
        self.assertEqual([t['index'] for t in info],[0,1,2])
        self.assertEqual(info[2]['preview'],['0','1'])
        self.out.unlink()
        with self.assertRaisesRegex(ValueError,'表格位置'):
            self.format_doc(dict(table_overrides={'3':'three_line'}))

    def test_invalid_layout_rejected(self):
        with self.assertRaisesRegex(ValueError,'布局选项'):
            self.format_doc(dict(paper='drop-images'))
        self.assertFalse(self.out.exists())
