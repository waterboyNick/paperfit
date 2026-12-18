"""Independent fixtures for locating instructions, resolving conflicts and measuring output."""
import json
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.shared import Pt
from docx.oxml import OxmlElement
from paperfit import written,rule_audit,transfer,style_extraction as sx


class Requirements(unittest.TestCase):
    def setUp(self):
        td=tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.path=Path(td.name)/'input.docx'

    def inspect(self,*texts,review=None):
        d=Document()
        for t in texts:
            d.add_paragraph(t)
        d.save(self.path)
        return written.extract(sx.Reference(self.path),sx.digest(self.path.read_bytes()),review=review)

    def test_paraphrases_and_negation(self):
        examples=[
            ('页码统一采用小五号字，放在页面下方居中。','footer','font_pt',9),
            ('页面底端的页码右对齐。','footer','align','right'),
            ('正文段落按两端对齐，首行空两格。','body','align','both'),
            ('正文首行缩入两个汉字。','body','first_line_chars',2),
            ('正文用宋体，字号为 11.5 pt。','body','font_pt',11.5),
            ('第２级标题：黑体，四号，段前 6 磅。','heading2','before_pt',6),
            ('正文排版使用双倍行距。','body','multiple',2),
            ('正文：行距固定值 22 磅。','body','exact_pt',22),
            ('正文不加粗。','body','bold',False),
            ('英文摘要正文使用 Times New Roman。','abstract_en_body','latin_font','Times New Roman'),
            ('页边距上25毫米、右2厘米。','page','top_cm',2.5)]
        for t,r,k,v in examples:
            with self.subTest(text=t):
                self.assertEqual(self.inspect(t)['rules'][r][k]['value'],v)
        for t in ('正文不得使用黑体','仅供参考：页码采用三号字','表中文字比正文小一号',
                  '参考文献正文使用五号字','目录页码右对齐','建议正文采用五号宋体'):
            with self.subTest(text=t):
                self.assertFalse(self.inspect(t)['rules'])

    def test_conflicting_and_bound_decisions(self):
        r=self.inspect('正文小四号，宋体。','正文为五号。','页脚居中。')
        self.assertEqual(len(r['conflicts']),1)
        self.assertNotIn('font_pt',r['rules']['body'])
        self.assertNotIn('正文小四',json.dumps(r,ensure_ascii=False))
        entry=dict(location='document#0',role='body',field='font_pt',value=12)
        review=dict(source_sha256=r['source_sha256'],decisions=[entry])
        def read():
            ref=sx.Reference(self.path)
            return written.extract(ref,sx.digest(self.path.read_bytes()),review=review)
        self.assertTrue(read()['conflicts'][0]['resolved_by_review'])
        self.assertEqual(read()['rules']['body']['font_pt']['value'],12)
        for k,v in [('location','document#100'),('field','command'),('value',1000),('role','text')]:
            old=entry[k]
            entry[k]=v
            with self.assertRaises(ValueError):
                read()
            entry[k]=old
        review['source_sha256']='0'*64
        with self.assertRaises(ValueError):
            read()

    def test_recursive_containers_and_no_parent_leak(self):
        d=Document()
        t=d.add_table(1,1).cell(0,0).add_table(1,1)
        p=t.cell(0,0).paragraphs[0]
        p.add_run('正文为宋体。')
        box=OxmlElement('w:txbxContent')
        inner=OxmlElement('w:p')
        run=OxmlElement('w:r')
        text=OxmlElement('w:t')
        text.text='页眉为黑体，字号为12磅。'
        run.append(text)
        inner.append(run)
        box.append(inner)
        p.add_run()._r.append(box)
        footer=d.sections[0].footer
        p=footer.paragraphs[0]
        p.add_run('1').font.size=Pt(11)
        wrapper=OxmlElement('w:sdt')
        content=OxmlElement('w:sdtContent')
        footer._element.append(wrapper)
        wrapper.append(content)
        content.append(p._p)
        d.save(self.path)
        ref=sx.Reference(self.path)
        r=written.extract(ref,sx.digest(self.path.read_bytes()))
        self.assertEqual(r['rules']['body']['east_asia_font']['value'],'宋体')
        loc=r['rules']['header']['font_pt']['locations'][0]
        self.assertTrue(r['sources'][loc]['textbox'])
        self.assertEqual(r['sources'][loc]['table_depth'],2)
        self.assertNotIn('font_pt',r['rules']['body'])
        sample=next(pos for role,p,pos in transfer.story_samples(ref,1) if role=='footer')
        self.assertEqual(sample['containers'],['sdtContent'])

    def test_readback_catches_direct_override_and_absent_role(self):
        d=Document()
        d.styles.add_style('AWLearnedBody',1).font.size=Pt(12)
        p=d.add_paragraph('Good','AWLearnedBody')
        p.add_run('Wrong').font.size=Pt(11)
        d.save(self.path)
        report=rule_audit.audit(self.path,{'body':{'font_pt':12},'footer':{'font_pt':9}})
        self.assertEqual(report['counts'],{'MISMATCH':1,'UNMEASURED':1})
        self.assertEqual(report['checks'][0]['different'],1)

    def test_two_column_rules_and_reverse_phrase(self):
        d=Document()
        t=d.add_table(2,2)
        t.cell(0,0).text='页脚'
        t.cell(0,1).text='宋体，字号为 9 磅，居中。'
        t.cell(1,0).text='备注'
        t.cell(1,1).text='黑体三号'
        d.add_paragraph('小四号宋体用于正文。')
        d.save(self.path)
        rules=written.extract(sx.Reference(self.path),sx.digest(self.path.read_bytes()))['rules']
        self.assertEqual(rules['footer']['font_pt']['value'],9)
        self.assertEqual(rules['body']['font_pt']['value'],12)

    def test_independent_baseline_validation(self):
        valid={'source_sha256':'a','expected':{'body':{'font_pt':12}}}
        self.assertEqual(written.expectations(valid,'a'),valid['expected'])
        with self.assertRaises(ValueError):
            written.expectations(valid,'b')
        valid['expected']['body']['top_cm']=2
        with self.assertRaises(ValueError):
            written.expectations(valid,'a')

    def test_relative_subheading_uses_explicit_word_level(self):
        r=self.inspect('章标题使用样式“标题 1”，小三号居中。',
                       '节中的一级标题使用样式“标题 3”，四号靠左对齐。')
        self.assertFalse(r['conflicts'])
        self.assertEqual(r['rules']['heading1']['font_pt']['value'],15)
        self.assertEqual(r['rules']['heading3']['font_pt']['value'],14)

    def test_full_harness_review_is_scoped(self):
        from paperfit import harness_rules as h
        self.inspect('正文宋体小四号，段前6磅。','下一段说明','四号黑体')
        ref=sx.Reference(self.path)
        sha=sx.digest(self.path.read_bytes())
        raw=h.packet(ref,sha,'plain')
        enriched=h.packet(ref,sha,'hybrid')
        self.assertNotIn('candidates',raw)
        self.assertIn('body',enriched['candidates'])
        self.assertIn('d1',enriched['evidence'])
        response=dict(source_sha256=sha,mode='hybrid',rows=[['heading2','d2',{'font_pt':14}]])
        learned=written.extract(ref,sha,review=response)
        self.assertEqual(learned['rules']['heading2']['font_pt']['value'],14)
        self.assertNotIn('font_pt',learned['rules']['body'])
        self.assertIn('before_pt',learned['rules']['body'])
        self.assertNotIn('text',learned['sources']['document#2'])

    def test_reject_bad_harness_evidence_and_duplicates(self):
        self.inspect('正文小四号。')
        ref=sx.Reference(self.path)
        sha=sx.digest(self.path.read_bytes())
        row=['body','d0',{'font_pt':12}]
        for rows in ([],[row,row],[['body','d9',{'font_pt':12}]],
                     [['body','d0',{'multiple':1,'exact_pt':15}]],
                     [['body','d0',{'bold':1}]], [['page','d0',{'font_pt':12}]]):
            with self.assertRaises(ValueError):
                written.extract(ref,sha,review=dict(source_sha256=sha,mode='plain',rows=rows))
        with self.assertRaises(ValueError):
            written.extract(ref,sha,review=dict(source_sha256='wrong',mode='plain',rows=[row]))

    def test_cli_harness_round_trip(self):
        from paperfit import cli,auto_fit
        self.inspect('正文小四号，首行缩进2字符。')
        def run(*args):
            return auto_fit.run(cli.parser().parse_args(['requirements',str(self.path),*args]))
        packet=run('--packet','hybrid')
        response={k:packet[k] for k in ('mode','source_sha256')}
        response['rows']=[['body','d0',dict(font_pt=12,first_line_chars=2)]]
        path=self.path.with_suffix('.json')
        path.write_text(json.dumps(response),encoding='utf-8')
        rules=run('--rules',str(path))['rules']['body']
        self.assertEqual(rules['font_pt']['origin'],'harness_hybrid')
        self.assertEqual(rules['first_line_chars']['locations'],['document#0'])

    def test_minimum_spacing_is_distinct(self):
        from paperfit import role_learning as rl
        parsed=self.inspect('正文行距最小值20磅。')
        self.assertEqual(parsed['rules']['body']['minimum_pt']['value'],20)
        role=dict(p={},r={})
        rl.apply_rule(role,dict(source='reference_instructions',
                      values=dict(line_spacing=dict(mode='minimum_pt',value=18))))
        self.assertEqual(role['p']['spacing']['lineRule'],'atLeast')
        self.assertEqual(role['p']['spacing']['line'],'360')
        bad=dict(mode='hybrid',source_sha256=parsed['source_sha256'],
                 rows=[['body','d0',dict(minimum_pt=18,exact_pt=20)]])
        with self.assertRaises(ValueError):
            written.extract(sx.Reference(self.path),parsed['source_sha256'],review=bad)

    def test_structural_packet_and_rejection(self):
        from paperfit import harness_rules as h
        r=self.inspect('姓名','指导教师','示例','示例','示例','正文小四号')
        ref=sx.Reference(self.path)
        sha=r['source_sha256']
        prev=dict(mode='hybrid',source_sha256=sha,rows=[['body','d5',{'font_pt':12}]])
        packet=h.packet(ref,sha,'hybrid',True,prev)
        self.assertEqual(packet['previous_rows'],prev['rows'])
        self.assertIn('d0',packet['evidence'])
        for anchors in [{'name':'d90'},{'unsafe':'d1'},{'name':'c1'}]:
            with self.assertRaises(ValueError):
                h.validated(ref,sha,dict(prev,structure=anchors))
