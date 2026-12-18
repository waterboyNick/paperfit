import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.oxml import parse_xml

from paperfit import draft, fidelity, style_extraction as sx


class Draft(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.path=Path(temp.name)/'raw.docx'
        d=self.d=Document()
        for t in ['Sample title','姓名：Smith   指导教师：Brown','摘要','摘要正文。','关键词：示例；测试',
                  'Abstract','Sample paragraph.','Key words: format; example','1 Introduction',
                  'See 表1 and [1].','表1 Data']:
            d.add_paragraph(t)
        table=d.add_table(rows=2,cols=2)
        for row,vals in zip(table.rows,[['A','B'],['1','2']]):
            for cell,val in zip(row.cells,vals):
                cell.text=val
        for t in ['1.1 Details','Sample text.','参考文献','[1] Synthetic.']:
            d.add_paragraph(t)

    def read(self):
        self.d.save(self.path)
        return draft.import_docx(self.path)

    def test_order_and_citations(self):
        self.d.paragraphs[0].insert_paragraph_before('')
        spec,fields,_,_,stats=self.read()
        self.assertEqual(fields['advisor'],'Brown')
        self.assertEqual(stats['citations'],1)
        self.assertEqual(stats['table_links'],1)
        self.assertEqual(spec['blocks'][2]['rows'][1],['1','2'])
        self.assertEqual(spec['blocks'][3]['level'],2)

    def test_native_math_slot_and_tamper(self):
        eq=parse_xml('<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>')
        self.d.paragraphs[-2].insert_paragraph_before()._p.append(eq)
        spec,_,equations,expected,stats=self.read()
        self.assertEqual(stats['equations'],1)
        draft.verify(self.d,spec,equations,expected)
        eq[0][0].text='y'
        with self.assertRaisesRegex(ValueError,'Equation XML'):
            draft.verify(self.d,spec,equations,expected)

    def test_merged_cells_stop(self):
        self.d.tables[0].cell(0,0).merge(self.d.tables[0].cell(0,1))
        with self.assertRaisesRegex(ValueError,'Merged'):
            self.read()

    def test_unknown_reference_stops(self):
        self.d.paragraphs[9].text='Missing [9]'
        with self.assertRaisesRegex(ValueError,'Unknown reference'):
            self.read()

    def test_metrics_use_reference_hash(self):
        self.d.save(self.path)
        with self.assertRaisesRegex(ValueError,'hash'):
            fidelity.score(self.path,self.path,{'source_sha256':'changed'})

    def test_reject_unrecoverable_header(self):
        self.d.sections[0].header.paragraphs[0].text='Keep this'
        with self.assertRaisesRegex(ValueError,'header/footer'):
            self.read()

    def test_fidelity_detects_change_beyond_first_paragraph(self):
        from docx.shared import Pt
        a=self.d.styles.add_style('AWLearnedBody',1)
        p=self.d.add_paragraph('first',a)
        p.runs[0].font.size=Pt(12)
        self.d.save(self.path)
        target=dict(source_sha256=sx.digest(self.path.read_bytes()),
                    samples=dict(body=dict(section=1,block=len(self.d._element.body)-2)))
        other=self.path.with_name('other.docx')
        self.d.add_paragraph('second',a).runs[0].font.size=Pt(14)
        self.d.save(other)
        score=fidelity.score(self.path,other,target)['roles']['body']['size']
        self.assertFalse(score['match'])
        self.assertEqual(score['matches'],1)
