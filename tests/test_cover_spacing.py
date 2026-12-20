"""Synthetic cover templates. None of the layouts rely on institutional names."""
import unittest
from docx import Document
from docx.oxml import OxmlElement
from docx.shared import Pt
from paperfit import auto_cover as cover


class CoverSpacing(unittest.TestCase):
    def replay(self, width=340, label_width=70, extra=None, spacing=0):
        source = Document()
        heading = source.add_paragraph('高等教育自学考试学士学位论文')
        heading.runs[0].font.size=Pt(24)
        sp=OxmlElement('w:spacing')
        sp.set(cover.q('val'),str(spacing))
        heading.runs[0]._r.get_or_add_rPr().append(sp)
        fields = source.add_table(5,2)
        for row,label in zip(fields.rows,['姓名','题目','指导教师：','培养层次','校外导师']):
            row.cells[0].width=Pt(label_width)
            row.cells[0].text=label
            row.cells[1].text='OLD'
        doc=Document()
        doc.styles.add_style('PFPlancover_title',1)
        doc.add_paragraph('OLD','PFPlancover_title')
        doc.sections[0].page_width=Pt(width+120)
        doc.sections[0].left_margin=doc.sections[0].right_margin=Pt(60)
        doc.add_section()
        values={'name':'Test','title':'一段需要正常折行而不应修改内容的研究标题'*3,'advisor':'Doctor'}
        values.update(extra or {})
        report=cover.insert(doc,[heading._p,fields._tbl],[],values,[])
        self.assertNotIn('OLD',doc._element.xml)
        self.assertEqual(doc.tables[0].cell(1,1).text,values['title'])
        return doc,report

    def test_width_and_tracking_control_only_the_document_designation(self):
        doc,report=self.replay(width=340,spacing=100)
        self.assertTrue(report['balanced_heading'])
        self.assertEqual(doc.paragraphs[0].text,'高等教育自学考试\n学士学位论文')
        self.assertEqual(doc.paragraphs[0].runs[0].font.size.pt,24)
        same,report=self.replay(width=340)
        self.assertNotIn('balanced_heading',report)
        self.assertEqual(same.paragraphs[0].text,'高等教育自学考试学士学位论文')

    def test_cell_padding_not_column_width_and_never_reuse_another_advisor(self):
        doc,report=self.replay()
        table=doc.tables[0]
        self.assertEqual(table.cell(2,0).width.pt,70)
        self.assertIn('指导教师',report['adjusted_label_padding'])
        self.assertEqual(report['unfilled'],['company','level'])
        self.assertEqual(table.cell(2,1).text,'Doctor')
        self.assertEqual(table.cell(3,0).text,'培养层次')
        self.assertEqual(table.cell(3,1).text,'________')
        self.assertEqual(table.cell(4,1).text,'________')
        doc,report=self.replay(extra={'company':'Second','level':'硕士'})
        self.assertEqual(report['unfilled'],[])
        self.assertEqual(doc.tables[0].cell(3,1).text,'硕士')
        self.assertEqual(doc.tables[0].cell(4,1).text,'Second')

    def test_impossibly_narrow_label_is_reported_without_squeezing_text(self):
        doc,report=self.replay(label_width=40)
        self.assertIn('指导教师',report['narrow_label_review'])
        self.assertEqual(doc.tables[0].cell(2,0).text,'指导教师：')
        self.assertEqual(doc.tables[0].cell(2,0).width.pt,40)

    def test_typed_fields_never_copy_example_data_or_mix_classification_schemes(self):
        report=dict(filled=[],unfilled=[],omitted_blocks=0)
        values={'classification':'A5'}
        for example,expected in [('考生编号098765','考生编号'),('申请学位工学博士','申请学位'),
                                  ('答辩委员会主席某某教授','答辩委员会主席'),('UDC分类号：12','UDC分类号')]:
            self.assertEqual(cover.rewrite(example,values,report),expected+'：________')
        self.assertEqual(cover.rewrite('中图分类号：S3',values,report),'中图分类号：A5')
        self.assertEqual(report['unfilled'],['exam_id','degree','defense_chair','udc'])
