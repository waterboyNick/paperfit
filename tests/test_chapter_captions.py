import io
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.oxml.ns import qn
from lxml import etree as ET
from PIL import Image

from paperfit import chapter_captions as captions, crossref_gate as gate, word_desktop


def draft():
    d=Document()
    d.add_heading('引言',1)
    d.add_paragraph('见表1至2与图1，另见表3。')
    d.add_heading('实验',1)
    d.add_paragraph('表1 原始数据')
    d.add_table(2,2)
    d.add_paragraph('表2 第二组')
    d.add_table(2,2)
    img=io.BytesIO()
    Image.new('RGB',(10,10),'navy').save(img,'PNG')
    d.add_picture(img)
    d.add_paragraph('图1 变化趋势')
    d.add_heading('结果',1)
    d.add_paragraph('表3 结果概览')
    d.add_table(2,2)
    return d


class ChapterCaptions(unittest.TestCase):
    def setUp(self):
        work=tempfile.TemporaryDirectory()
        self.addCleanup(work.cleanup)
        self.ref=Path(work.name)/'reference.docx'
        self.out=Path(work.name)/'candidate.docx'
        self.sample('表2.1 案例','图2-1 分布','公式（2.1）')

    def sample(self,*examples):
        ref=Document()
        for text in examples:
            ref.add_paragraph(text)
        ref.save(self.ref)

    def apply(self):
        d=draft()
        for p in d.paragraphs:
            if p.text.startswith(('图','表')):
                p.style='Caption'
        self.assertEqual(gate.link_static(d)['status'],'PASS')
        report=captions.apply(d,self.ref)
        d.save(self.out)
        word_desktop.gate(self.out)
        audit=gate.require_complete(self.out)
        self.assertEqual(audit['labels'],{'Table':3,'Figure':1})
        self.assertEqual(audit['recognized_references'],4)
        return d,report

    def test_static_in_normal_style_visible_text_and_untouched_tables(self):
        d=draft()
        old=[p.text for p in d.paragraphs]
        xml=[ET.tostring(t._tbl) for t in d.tables]
        before=gate.audit_root(d._element)
        self.assertEqual(before['status'],'BLOCKED')
        self.assertEqual(len(before['static_tokens']),8)
        result=gate.link_static(d)
        self.assertTrue(result['converted'])
        self.assertEqual((result['labels'],result['references']),(4,4))
        self.assertEqual(old,[p.text for p in d.paragraphs])
        self.assertEqual(xml,[ET.tostring(t._tbl) for t in d.tables])
        self.assertFalse(gate.link_static(d)['converted'])
        self.assertEqual(gate.audit_root(d._element)['status'],'PASS')

    def test_missing_label_and_revision_never_partially_mutate(self):
        for kind in ['revision','dangling','misplaced','duplicate']:
            d=draft()
            if kind=='revision':
                d.paragraphs[1]._p.get_or_add_pPr().append(ET.Element(qn('w:pPrChange')))
            if kind=='dangling':
                d.add_paragraph('参见图4。')
            if kind=='misplaced':
                d.paragraphs[3]._p.addnext(ET.Element(qn('w:p')))
            if kind=='duplicate':
                d.paragraphs[4].text='表1 重号'
            before=ET.tostring(d._element)
            r=gate.link_static(d)
            self.assertFalse(r['converted'])
            self.assertEqual(r['status'],'REVIEW_REQUIRED')
            self.assertEqual(ET.tostring(d._element),before)

    def test_distinct_modes_reset_and_forward_references(self):
        d,r=self.apply()
        self.assertEqual((r['labels'],r['references']),(4,4))
        self.assertEqual(d.paragraphs[1].text,'见表2.1至2.2与图2-1，另见表3.1。')
        self.assertEqual(d.paragraphs[4].text,'表2.2 第二组')
        self.assertEqual(d.paragraphs[-1].text,'表3.1 结果概览')
        self.assertEqual(d.paragraphs[0].text,'引言')
        self.assertTrue(all(r.font.hidden for r in d.paragraphs[0].runs[-5:]))
        self.assertEqual(len([p for p in d.paragraphs if p.text.startswith('图2-1')]),1)

    def test_only_explicit_family_and_separate_equations(self):
        self.sample('公式（1.2）','图号按分章顺序编码，如图2.1。')
        d,r=self.apply()
        self.assertEqual(d.paragraphs[1].text,'见表1至2与图2.1，另见表3。')
        self.assertEqual(r['modes']['Table']['source'],'default')
        self.assertEqual(r['labels'],1)
        self.sample('图2.1 案例','图2-1 案例')
        _,r=self.apply()
        self.assertTrue(r['review_required'])
        self.assertEqual(r['labels'],0)

    def test_written_rules_take_precedence_without_leaking_between_families(self):
        self.sample('图号按章编号，章号与序号之间用短横线。表号全文统一编号。','图1.2 旧示例','表2.5 旧示例')
        d,r=self.apply()
        self.assertEqual(r['modes']['Figure']['source'],'written')
        self.assertEqual(d.paragraphs[1].text,'见表1至2与图2-1，另见表3。')

    def test_wrong_ref_target_or_tampered_counter_is_blocked(self):
        d,_=self.apply()
        ref=d.paragraphs[1]._p.xpath('.//w:instrText')[0]
        original=ref.text
        ref.text=original.replace('PFTable1','PFTable2')
        self.assertEqual(gate.audit_root(d._element)['status'],'BLOCKED')
        ref.text=original
        reset=d.paragraphs[3]._p.xpath('.//w:instrText')[-1]
        reset.text=r' SEQ Table \* ARABIC '
        self.assertEqual(gate.audit_root(d._element)['status'],'BLOCKED')

    def test_chapter_integers_not_misread_or_skipped(self):
        d=Document()
        d.add_paragraph('表2.1 销量','Caption')
        d.add_paragraph('图2-1 趋势','Caption')
        d.add_paragraph('参见表2.1和图2-1。')
        a=gate.audit_root(d._element)
        self.assertEqual(a['status'],'BLOCKED')
        self.assertEqual(a['labels'],{'Table':1,'Figure':1})
        self.assertEqual({x['number'] for x in a['static_tokens']},{'2.1','2-1'})
        self.assertEqual(a['recognized_references'],2)

    def test_compound_words_and_measures_keep_explicit_references_strict(self):
        d=Document()
        for text in ('已发表1篇论文，另有2项专利。','本文用结果代表2025年城市人口。',
                     '该算法1秒内完成。','工作中完成数据报表2份。','项目组尝试绘图3次。'):
            d.add_paragraph(text)
        self.assertEqual(gate.audit_root(d._element)['status'],'PASS')
        d.add_paragraph('见表1和参见图2。')
        report=gate.audit_root(d._element)
        self.assertEqual(report['status'],'BLOCKED')
        self.assertEqual(report['reference_counts'],{'Table':1,'Figure':1})

    def test_bookmark_must_not_span_multiple_labels(self):
        d=draft()
        gate.link_static(d)
        first_end=d.paragraphs[3]._p.xpath('./w:bookmarkEnd')[0]
        d.paragraphs[4]._p.append(first_end)
        ref=d.paragraphs[1]._p.xpath('.//w:instrText')[1]
        ref.text=ref.text.replace('PFTable2','PFTable1')
        report=gate.audit_root(d._element)
        self.assertEqual(report['status'],'BLOCKED')
        self.assertIn('bookmark spans multiple labels',{x['reason'] for x in report['issues']})

    def test_verified_native_formula_chapter_fields(self):
        from docx.enum.style import WD_STYLE_TYPE
        from paperfit.word_engine import el,field
        d=Document()
        d.styles.add_style('AW Equation',WD_STYLE_TYPE.PARAGRAPH)
        for name in ('绪论','方法'):
            h=d.add_heading(name,1)
            field(h,r'SEQ PFChapter \h','')
            for run in h.runs[-5:]: run.font.hidden=True
        p=d.add_paragraph(style='AW Equation')
        p._p.append(ET.Element(qn('m:oMath')))
        p.add_run('\t(')
        p._p.append(el('bookmarkStart',id=73,name='PF_Eq_1'))
        field(p,r'SEQ PFChapter \c \* ARABIC',2)
        p.add_run('.')
        field(p,r'SEQ Equation \r 1 \* ARABIC',1)
        p._p.append(el('bookmarkEnd',id=73))
        p.add_run(')')
        d.save(self.out)
        word_desktop.gate(self.out)
        self.assertEqual(gate.require_complete(self.out)['labels'],{'Equation':1})
        d.add_paragraph('式（2.9）中没有来源。')
        self.assertEqual(gate.audit_root(d._element)['status'],'BLOCKED')

    def test_word_instruction_allowlist_still_bounded(self):
        for code in (r'SEQ PFChapter \h',r'SEQ PFChapter \c \* ARABIC',
                     r'SEQ Table \r 1 \* ARABIC'):
            word_desktop._safe_instruction(code)
            with self.assertRaises(ValueError):
                word_desktop._safe_instruction(code+' EXTRA')
        for code in (r'SEQ Table \r 22 \* ARABIC',r'SEQ Unknown \h'):
            with self.assertRaises(ValueError):
                word_desktop._safe_instruction(code)


if __name__=='__main__':
    unittest.main()
