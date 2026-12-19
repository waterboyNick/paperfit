"""No proprietary wording or manuscript identifiers in these fixtures."""
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from docx import Document

from paperfit.content_review import evaluate


class ContentReview(TestCase):
    def setUp(self):
        self.td = TemporaryDirectory()
        self.addCleanup(self.td.cleanup)
        self.path = Path(self.td.name) / 'format.docx'
        self.spec = dict(
            thesis=dict(abstract=dict(paragraphs=['甲乙。'],keywords=['甲','乙']),
                        abstract_en=dict(paragraphs=['A well-lit room.'])),
            references=[dict(text='[1] 甲. 示例, 2020.')],
            blocks=[dict(type='paragraph',content=['甲',dict(cite='r1'),'乙']),
                    dict(type='heading',text='不计标题')])

    def check(self,*lines):
        doc=Document()
        for line in lines:
            doc.add_paragraph(line)
        doc.save(self.path)
        old=self.path.read_bytes()
        before=deepcopy(self.spec)
        result=evaluate(self.path,self.spec)
        self.assertEqual(self.path.read_bytes(),old)
        self.assertEqual(before,self.spec)
        return result

    def test_declaration_mismatch_is_advisory_and_private(self):
        self.spec['thesis']['declarations']=[
            dict(title='诚信承诺书',paragraphs=['本页为测试用占位内容。']),
            dict(title='使用授权书',paragraphs=['不作任何实际授权。'])]
        report=self.check('独 创 性 声 明','校内未公开表述。','学生签名：','摘 要','摘要内容')
        info=report['declarations']
        self.assertEqual({row['comparison'] for row in info['forms']},{'UNCONFIRMED','DIFFERENT'})
        self.assertIn('签署',info['message'])
        self.assertIn('占位',info['message'])
        self.assertIn('授权书',info['message'])
        self.assertNotIn('校内未公开表述',str(report))
        self.assertNotIn('不作任何实际授权',str(report))
        self.assertEqual(len(report['reminders']),1)

    def test_equivalent_text_and_missing_form(self):
        self.spec['thesis']['declarations']=[dict(title='原创性声明',paragraphs=['本人独立完成。'])]
        report=self.check('原创性声明','本人 独立','完成。','中文摘要','正文')
        self.assertEqual(report['declarations']['status'],'TEXT_MATCH')
        self.assertFalse(report['reminders'])
        info=self.check('版权使用授权书','作者签名：','摘要')['declarations']
        self.assertIn('MISSING',[r['comparison'] for r in info['forms']])

    def test_numeric_evidence_is_scoped_deduplicated_and_qualified(self):
        report=self.check('中文摘要约１００～２００个汉字；英文摘要约３个实词。',
                          '参考文献（不得少于12篇，其中至少3篇外文文献）',
                          '参考文献数量不少于12篇，其中外文文献不少于3篇。',
                          '关键词建议3—5个。正文部分不低于6000字。',
                          '参考文献见[10]。已发表12篇论文。英文摘要不超过500字。')
        checks={r['topic']:r for r in report['checks']}
        self.assertEqual(len(report['reminders']),6)
        self.assertEqual(len(checks),6)
        self.assertEqual(checks['中文摘要']['strength'],'approximate')
        self.assertIn('实词',checks['英文摘要']['message'])
        self.assertEqual(checks['英文摘要']['measured'],3)
        self.assertEqual(checks['参考文献']['strength'],'required')
        self.assertEqual(checks['外文文献']['measured'],0)
        self.assertEqual(checks['正文']['measured'],2)
        self.assertEqual(checks['关键词']['strength'],'suggested')

    def test_subgroup_requirements_do_not_become_universal(self):
        result=self.check('博士学位论文参考文献至少45篇，其中近5年的参考文献至少22篇。'
                          '硕士学位论文参考文献至少25篇。')
        self.assertEqual({r['qualifier'] for r in result['checks']},{'博士','硕士','近5年'})
        self.assertTrue(all(r['measured'] is None for r in result['checks']))
        self.assertEqual(len(result['reminders']),1)
        self.assertIn('适用条件',result['reminders'][0]['message'])

    def test_contradictory_or_repeated_bounds(self):
        self.assertFalse(self.check('关键词2～4个。关键词至少2个。')['reminders'])
        result=self.check('参考文献至少7篇。参考文献不超过5篇。')
        self.assertEqual(len(result['reminders']),1)
        self.assertIn('差异',result['reminders'][0]['message'])

    def test_unparsed_candidate_is_a_location_not_an_assumed_limit(self):
        result=self.check('中文摘要应尽量完整，择要列明主要成果，建议控制在三百字左右。')
        self.assertFalse(result['checks'])
        self.assertFalse(result['reminders'])
        self.assertEqual(result['agent_review_locations'][0]['paragraph'],0)
        self.assertNotIn('主要成果',str(result))
