"""Synthetic fixtures only. No school files or cover identities."""
import io
import json
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.shared import Pt
from PIL import Image
from paperfit import align, auto_cover, auto_fit, cli, style_extraction as sx


class AutoFit(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.path = self.root/'blank.docx'
        self.out = self.root/'output.docx'
        self.values = dict(title='NEW TITLE', name='Synthetic A', advisor='Synthetic B')

    def source(self,extra=0):
        d = Document()
        for _ in range(extra):
            d.add_paragraph('REMOVE ME')
            d.add_section()
        buf = io.BytesIO()
        Image.new('RGB',(50,20),'red').save(buf,format='PNG')
        d.add_picture(buf)
        d.add_paragraph('本科毕业论文')
        t = d.add_table(3,2)
        for row,label in zip(t.rows,('指导老师','论文题目','学生姓名')):
            row.cells[0].text = label
            row.cells[1].text = 'PRIVATE'
        d.add_section()
        d.add_paragraph('摘要')
        d.add_paragraph('这是合成摘要内容。')
        d.add_page_break()
        d.add_paragraph('Abstract')
        d.add_paragraph('Text for testing.')
        d.add_page_break()
        d.add_paragraph('目录')
        d.add_section()
        d.add_heading('1 Overview',1)
        p = d.add_paragraph('This is synthetic body content for sampling.')
        p.runs[0].font.name = 'Arial'
        p.runs[0].font.size = Pt(13)
        d.save(self.path)

    def test_shifted_cover_and_detection(self):
        for extra in (0,2):
            self.source(extra)
            report = auto_fit.inspect(self.path)
            self.assertEqual(report['sections']['cover'],1+extra)
            self.assertEqual(report['samples']['body']['section'],3+extra)
            self.assertNotIn('PRIVATE',json.dumps(report))
            self.assertEqual(len(report['graphics']),1)

    def test_image_consent_and_reordered_cells(self):
        self.source()
        group,_ = auto_cover.region(align.passive_reference(self.path))
        assets = list(auto_cover.graphics(self.path,group))
        for allowed in ([],[assets[0][1]],['unknown']):
            doc = Document()
            doc.styles.add_style('PFPlancover_title',1)
            doc.add_paragraph('OLD','PFPlancover_title')
            doc.add_section()
            if allowed==['unknown']:
                with self.assertRaises(ValueError):
                    auto_cover.insert(doc,group,assets,self.values,allowed)
                continue
            auto_cover.insert(doc,group,assets,self.values,allowed)
            self.assertEqual(len(doc.inline_shapes),len(allowed))
            self.assertEqual([r.cells[1].text for r in doc.tables[0].rows],
                             ['Synthetic B','NEW TITLE','Synthetic A'])
            self.assertNotIn('PRIVATE',doc._element.xml)

    def test_cli_candidate_and_no_overwrite(self):
        self.source()
        src = self.root/'input.json'
        data = dict(title='New title',blocks=[dict(type='heading',text='Start',level=1),
                    dict(type='paragraph',content=['Original text.'])],
                    thesis=dict(cover=dict(institution='示例大学',fields=[
                        dict(label='姓名',value='Alice'),dict(label='导师',value='Bob')]),
                        abstract=dict(paragraphs=['新摘要。'],keywords=['测试']),
                        abstract_en=dict(paragraphs=['Test abstract.'],keywords=['test'])))
        src.write_text(json.dumps(data),encoding='utf-8')
        args = cli.parser().parse_args(['auto-fit',str(self.path),str(src),'--out',str(self.out)])
        before = self.path.read_bytes()
        result = auto_fit.run(args)
        self.assertEqual(result['approval'],'NOT_REVIEWED')
        self.assertEqual(result['cover']['images'],0)
        self.assertEqual(len(result['cover']['pending_graphics']),1)
        self.assertEqual(self.path.read_bytes(),before)
        with self.assertRaises(ValueError):
            auto_fit.run(args)

    def test_no_guess_on_missing_cover(self):
        d = Document()
        d.add_paragraph('本科毕业论文')
        d.add_paragraph('学位论文原创性声明')
        d.add_paragraph('学生姓名：PRIVATE 指导教师：PRIVATE')
        with self.assertRaises(ValueError):
            auto_cover.region(d)

    def test_heading_ignores_longer_instruction(self):
        runs = []
        for t in ['摘要','（三号','Times New Roman','居中加粗）']:
            r = sx.elt('r')
            n = sx.elt('t')
            n.text = t
            r.append(n)
            runs.append(r)
        self.assertEqual(auto_fit.select_run(runs,range(4),'abstract_heading'),0)

    def test_combined_labels_and_year(self):
        fields=dict(self.values,id='123',year='2030',major='Physics',grade='2026')
        report=dict(filled=[],unfilled=[],omitted_blocks=0)
        self.assertIn('123',auto_cover.rewrite('姓名与学号',fields,report))
        self.assertIn('Physics',auto_cover.rewrite('年级专业',fields,report))
        self.assertEqual(auto_cover.rewrite('20XX届本科毕业论文',fields,report),'2030届本科毕业论文')
        self.assertEqual(auto_cover.rewrite('题目（三号）',fields,report),'NEW TITLE')

    def test_toc_alias(self):
        self.source()
        d=Document(self.path)
        next(p for p in d.paragraphs if p.text=='目录').text='目 次'
        d.save(self.path)
        self.assertIn('toc',auto_fit.inspect(self.path)['sections'])

    def test_chapter_evidence_and_conflicts(self):
        self.source()
        d=Document(self.path)
        d.paragraphs[-2].text='第一章 概述'
        d.save(self.path)
        self.assertEqual(auto_fit.inspect(self.path)['heading_policy']['scheme'],'chapter_cn3')
        d.add_heading('第2章 结果',1)
        d.save(self.path)
        policy=auto_fit.inspect(self.path)['heading_policy']
        self.assertEqual(policy['source'],'default')
        self.assertEqual(policy['candidates'],['chapter3','chapter_cn3'])

    def test_declarations_from_draft_only(self):
        self.source()
        d=Document(self.path)
        p=next(p for p in d.paragraphs if p.text=='摘要')
        p.insert_paragraph_before('学位论文原创性声明')
        p.insert_paragraph_before('PRIVATE DECLARATION EXAMPLE')
        d.save(self.path)
        src=self.root/'draft.docx'
        doc=Document()
        for line in ['Paper','姓名：Alice   导师：Bob','原创性声明','My own words.',
                     '学位论文授权书','Second text.','摘要','摘要正文。','关键词：测试',
                     'Abstract','Abstract text.','Keywords: test','1 Intro',
                     'Test [1].','参考文献','[1] Synthetic.']:
            doc.add_paragraph(line)
        doc.save(src)
        args=cli.parser().parse_args(['auto-fit',str(self.path),str(src),'--out',str(self.out)])
        r=auto_fit.run(args)
        self.assertEqual(r['front_matter']['declaration_candidates'],1)
        self.assertEqual(r['front_matter']['manuscript_declarations'],2)
        self.assertNotIn('PRIVATE',json.dumps(r))
        xml=Document(self.out)._element.xml
        self.assertNotIn('PRIVATE',xml)
        self.assertLess(xml.index('My own words.'),xml.index('Second text.'))
        decl=[dict(title='声明'),dict(title='授权书')]
        self.assertTrue(auto_fit.front_pages([[],['声明'],['授权书'],['摘要']],decl))
        self.assertFalse(auto_fit.front_pages([[],['授权书'],['声明'],['摘要']],decl))

    def test_review_missing_and_ambiguous_declarations(self):
        from paperfit import draft
        for title in ['诚信承诺','论文诚信声明书','学位论文知识产权声明书','关于毕业论文（设计）的声明']:
            self.assertTrue(draft.declaration_title(title))
        with self.assertRaisesRegex(ValueError,'Empty declaration'):
            draft.split_front(['原创性声明'])
        with self.assertRaisesRegex(ValueError,'Ambiguous cover'):
            draft.split_front(['原创性声明','姓名：Alice'])

class SemanticAssembly(unittest.TestCase):
    def test_rebuild_without_legacy_anchors(self):
        from paperfit import rule_audit
        with tempfile.TemporaryDirectory() as folder:
            root=Path(folder)
            source=root/'template.docx'
            d=Document()
            d.add_paragraph('正文宋体小四号，行距最小值20磅。')
            d.add_paragraph('普通段落示例。')
            d.save(source)
            review=dict(mode='hybrid',source_sha256=sx.digest(source.read_bytes()),
                        structure={'body':'d1'},rows=[['body','d0',dict(font_pt=12,minimum_pt=20)]])
            spec=dict(title='Synthetic title',blocks=[dict(type='heading',text='Start',level=1),
                      dict(type='paragraph',content=['First paragraph.'])],
                      thesis=dict(cover=dict(label='学位论文',fields=[]),
                      abstract=dict(paragraphs=['这是摘要。'],keywords=['测试']),
                      abstract_en=dict(paragraphs=['Example.'],keywords=['test'])))
            draft=root/'draft.json'
            draft.write_text(json.dumps(spec),encoding='utf-8')
            out=root/'result.docx'
            r=auto_fit.fit(source,draft,out,dict(name='Author',advisor='Advisor'),review=review)
            self.assertEqual(r['assembly'],'semantic_reconstruction')
            self.assertEqual(r['cover']['mode'],'semantic_fields')
            self.assertEqual(rule_audit.audit(out,{'body':dict(minimum_pt=20)})['counts'],{'MATCH':1})
            self.assertEqual(rule_audit.audit(out,{'body':dict(exact_pt=20)})['counts'],{'MISMATCH':1})

    def test_empty_requires_distinct_anchors_and_valid_hash(self):
        from paperfit import hybrid_plan
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/'sample.docx'
            d=Document()
            d.add_paragraph('摘要')
            d.add_paragraph('样例段落')
            d.save(path)
            sha=sx.digest(path.read_bytes())
            response=dict(mode='hybrid',source_sha256=sha,rows=[])
            for anchors in [{},{'body':'d1'},{'body':'d1','abstract':'d1'},{'abstract':'d0','body':'d99'}]:
                with self.assertRaises(ValueError):
                    hybrid_plan.infer(path,dict(response,structure=anchors))
            response.update(structure={'abstract':'d0','body':'d1'})
            _,report=hybrid_plan.infer(path,response)
            self.assertEqual(report['scoped_rule_status'],'NO_WRITTEN_RULES_REVIEW_REQUIRED')
            with self.assertRaises(ValueError):
                hybrid_plan.infer(path,dict(response,source_sha256='0'*64))

    def test_section_inside_control_and_explicit_column(self):
        from paperfit import hybrid_plan
        from docx.oxml import OxmlElement
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/'sample.docx'
            d=Document()
            d.add_paragraph('封面')
            section=d.add_section()
            p=d.paragraphs[-1]._p
            control=OxmlElement('w:sdt')
            p.addprevious(control)
            content=OxmlElement('w:sdtContent')
            control.append(content)
            content.append(p)
            size=p.find('w:pPr/w:sectPr/w:pgSz',sx.NS)
            size.set(sx.q('orient'),'landscape')
            size.set(sx.q('w'),'23000')
            cols=section._sectPr.find(sx.q('cols'))
            cols.set(sx.q('num'),'1')
            cols.append(OxmlElement('w:col'))
            d.add_paragraph('正文')
            d.save(path)
            sha=sx.digest(path.read_bytes())
            response=dict(mode='hybrid',source_sha256=sha,rows=[],structure={'title':'d0','body':'d2'})
            _,report=hybrid_plan.infer(path,response)
            self.assertEqual(report['unwrapped_controls'],1)
            self.assertEqual(report['geometry_substitutions']['cover']['used'],2)
            self.assertEqual(sx.digest(path.read_bytes()),sha)
            cols.append(OxmlElement('w:col'))
            d.save(path)
            with self.assertRaisesRegex(ValueError,'single-column'):
                ref=sx.Reference(path)
                hybrid_plan.unwrap_sections(ref)
                ref.extract(2)
