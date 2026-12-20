import unittest

from docx import Document
from docx.shared import Inches, Pt

from paperfit import table_flow


def chain(row):
    return [p.paragraph_format.keep_with_next for cell in row.cells for p in cell.paragraphs]


class TableFlowTests(unittest.TestCase):
    def test_caption_and_short_table_stay_together_without_gluing_prose(self):
        doc = Document()
        caption = doc.add_paragraph('表 9-3 市场调查')
        table = doc.add_table(5, 2)
        table.cell(0, 0).text = '城市'
        table.cell(1, 0).text = '杭州'
        doc.add_paragraph('正文')
        old = table._tbl.xpath('.//w:t/text()')
        self.assertEqual(table_flow.apply(doc)['grouped'], 1)
        self.assertTrue(caption.paragraph_format.keep_with_next)
        for row in table.rows[:-1]:
            self.assertTrue(all(chain(row)))
        self.assertFalse(any(chain(table.rows[-1])))
        self.assertEqual(old, table._tbl.xpath('.//w:t/text()'))
        once = table._tbl.xml
        table_flow.apply(doc)
        self.assertEqual(once, table._tbl.xml)
        self.assertEqual(len(table._tbl.xpath('./w:tr/w:trPr/w:cantSplit')), 5)
        self.assertFalse(doc._element.xpath('.//w:br|.//w:pageBreakBefore'))

    def test_long_table_repeats_header_and_allows_breaks_inside(self):
        doc = Document()
        doc.add_paragraph('Table 5.1 Samples')
        table = doc.add_table(40, 3)
        self.assertEqual(table_flow.apply(doc)['flowing'], 1)
        self.assertTrue(table.rows[0]._tr.xpath('./w:trPr/w:tblHeader'))
        self.assertTrue(all(chain(table.rows[0])))
        self.assertFalse(any(chain(table.rows[12])))
        self.assertTrue(all(chain(table.rows[-2])))
        self.assertFalse(any(chain(table.rows[-1])))

    def test_tall_content_can_flow_and_page_height_changes_policy(self):
        doc = Document()
        doc.add_paragraph('表 3 记录')
        table = doc.add_table(4, 2)
        for row in table.rows:
            row.height = Pt(50)
        self.assertEqual(table_flow.apply(doc)['grouped'], 1)
        doc.add_section().page_height = Inches(6)
        doc.add_paragraph('表 4 记录')
        table = doc.add_table(4, 2)
        for row in table.rows:
            row.height = Pt(50)
        report = table_flow.apply(doc)
        self.assertEqual((report['grouped'], report['flowing']), (1, 1))
        self.assertFalse(any(chain(table.rows[1])))
        doc.add_paragraph('表 5 记录')
        tall = doc.add_table(3, 2)
        tall.cell(1, 0).text = '大量文字' * 150
        table_flow.apply(doc)
        self.assertFalse(tall.rows[1]._tr.xpath('./w:trPr/w:cantSplit'))
        self.assertFalse(any(chain(tall.rows[1])))

    def test_selection_preserves_forms_and_complex_tables(self):
        doc = Document()
        form = doc.add_table(2, 2)
        doc.add_paragraph('表1 合并单元格')
        complex_table = doc.add_table(2, 2)
        complex_table.cell(1, 0).merge(complex_table.cell(1, 1))
        data = doc.add_table(3, 2)
        previous = doc._element.xml
        self.assertEqual(table_flow.apply(doc)['skipped'], 3)
        self.assertEqual(previous, doc._element.xml)
        self.assertEqual(table_flow.apply(doc, tables=[data])['grouped'], 1)
        self.assertFalse(form._tbl.xpath('.//w:keepNext'))
        self.assertFalse(complex_table._tbl.xpath('.//w:keepNext'))


class FigureFlowTests(unittest.TestCase):
    def test_keeps_original_image_and_respects_gutter_and_caption(self):
        from io import BytesIO
        from PIL import Image
        from docx.enum.style import WD_STYLE_TYPE
        doc = Document()
        picture = BytesIO()
        Image.new('RGB', (40, 20), 'orange').save(picture, format='PNG')
        logo = doc.add_picture(picture, width=Pt(400))
        section = doc.sections[-1]
        section.gutter = Pt(24)
        style = doc.styles.add_style('AW Learned Figure', WD_STYLE_TYPE.PARAGRAPH)
        p = doc.add_paragraph(style=style)
        figure = p.add_run().add_picture(picture, width=Pt(495))
        caption = doc.add_paragraph('图 1 分布', style='Caption')
        small = doc.add_paragraph(style=style).add_run().add_picture(picture, width=Pt(60))
        self.assertEqual(table_flow.fit_figures(doc), {'checked': 2, 'resized': 1, 'skipped': 0})
        self.assertEqual(logo.width, Pt(400))
        self.assertEqual(small.width, Pt(60))
        self.assertEqual(figure.width, section.page_width - section.left_margin -
                         section.right_margin - section.gutter - Pt(20))
        self.assertAlmostEqual(figure.width / figure.height, 2)
        self.assertTrue(p.paragraph_format.keep_with_next)
        self.assertTrue(caption.paragraph_format.keep_together)
        self.assertEqual(table_flow.fit_figures(doc)['resized'], 0)
        self.assertEqual(next(iter(doc.part.package.image_parts)).blob, picture.getvalue())
