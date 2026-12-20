import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from docx import Document
from paperfit import cli, manuscript


class Manuscript(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.source = self.root/'source.docx'
        doc = Document()
        doc.add_paragraph('见表1。')
        doc.add_paragraph('表1结果')
        doc.add_table(rows=2,cols=2)
        doc.add_paragraph('图2说明的是另一件事。')
        doc.save(self.source)
        self.raw = self.source.read_bytes()

    def invoke(self,*args,plan=None):
        cmd = ['format',str(self.source),*args]
        if plan is not None:
            file = self.root/'review.json'
            file.write_text(json.dumps(plan))
            cmd.extend(['--decisions',str(file)])
        with patch.object(cli,'emit') as emit:
            cli.main(cmd)
        self.assertEqual(self.raw,self.source.read_bytes())
        return emit.call_args.args[0]

    def test_narrow_decisions(self):
        packet = self.invoke('--diagnose')
        self.assertEqual(packet['caption_candidates'],{'1':'表1结果'})
        self.assertIn('context',packet)
        plan = packet['plan']
        plan['caption_spaces']={'1':'表格前的表题，正文另有引用。'}
        revised = self.invoke('--diagnose',plan=plan)
        self.assertNotEqual(packet['review_id'],revised['review_id'])
        plan['draft']={'review_id':revised['review_id'],'reason':'表1仍是静态编号，图2未找到。'}
        self.assertEqual(self.invoke(plan=plan)['status'],'BLOCKED')
        target = self.root/'待复核.docx'
        result = self.invoke('--out',str(target),plan=plan)
        self.assertTrue(result.get('draft_only'),str(result)[:300])
        self.assertEqual(result['audit']['status'],'BLOCKED')
        self.assertEqual(result['status'],'REVIEW_REQUIRED')
        self.assertEqual(Document(target).paragraphs[1].text,'表1 结果')
        plan['draft']['review_id']=packet['review_id']
        self.assertEqual(self.invoke('--out',str(self.root/'待复核2.docx'),plan=plan)['status'],'BLOCKED')

    def test_no_free_rewrite(self):
        plan = self.invoke('--diagnose')['plan']
        for change in [{'source_sha256':'bad'}, {'replace':'anything'},
                       {'caption_spaces':{'1':''}}, {'caption_spaces':{'6':'正文'}},
                       {'embedded_images':{'rId0':'未知资源'}}]:
            self.assertEqual(self.invoke(plan={**plan,**change})['status'],'BLOCKED')
        self.assertEqual(list(self.root.glob('*.docx')),[self.source])

    def test_ordinary_repair_without_draft(self):
        doc = Document(self.source)
        p = doc.paragraphs[-1]._p
        p.getparent().remove(p)
        doc.save(self.source)
        self.raw = self.source.read_bytes()
        plan = self.invoke('--diagnose')['plan']
        plan['caption_spaces']={'1':'表前标题，正文引用相符'}
        result = self.invoke(plan=plan)
        self.assertEqual(result['audit']['status'],'PASS')
        self.assertFalse(result.get('draft_only'))
        self.assertEqual(Document(result['output']).paragraphs[1].text,'表1 结果')

    def test_dual_image_needs_readable_local_bytes(self):
        from io import BytesIO
        from PIL import Image
        from lxml import etree as ET
        raw = BytesIO()
        Image.new('RGB',(12,12)).save(raw,format='PNG')
        root = ET.Element('doc')
        ET.SubElement(root,manuscript.VML,{manuscript.R+'id':'inside',manuscript.R+'href':'outside'})
        rels = ET.Element('Relationships')
        ET.SubElement(rels,'Relationship',Id='inside',Type=manuscript.IMAGE,Target='media/image.png')
        ET.SubElement(rels,'Relationship',Id='outside',Type=manuscript.IMAGE,TargetMode='External',
                      Target='https://example.invalid/never-fetch')
        for data, count in [(raw.getvalue(),1),(b'broken',0)]:
            self.assertEqual(len(list(manuscript.images({'word/media/image.png':data},root,rels))),count)

    def test_chapter_repair_and_reject_wrong_target(self):
        doc=Document()
        doc.add_paragraph('第一章 研究')
        doc.add_paragraph('见表1。')
        doc.add_paragraph('表1-1 试验数据')
        doc.add_table(rows=2,cols=2)
        doc.save(self.source)
        self.raw=self.source.read_bytes()
        packet=self.invoke('--diagnose')
        plan=packet['plan']
        plan['links']={'chapters':[0],'resolve':{'1:2':{'label':1,'reason':'相邻数据表'}},'reason':'按章编号'}
        self.assertEqual(self.invoke(plan=plan)['status'],'BLOCKED')
        plan['links']['resolve']['1:2']['label']=2
        result=self.invoke(plan=plan)
        self.assertEqual(result['audit']['status'],'PASS')
        self.assertEqual(Document(result['output']).paragraphs[1].text,'见表1-1。')
        self.assertTrue(any('相邻数据表' in note for note in result['notes']))

    def test_equation_cell(self):
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls
        doc=Document()
        doc.add_paragraph('参见式（1）和式（1）。')
        table=doc.add_table(rows=1,cols=2)
        table.cell(0,0).paragraphs[0]._p.append(parse_xml(
            f'<m:oMath {nsdecls("m")}><m:r><m:t>x</m:t></m:r></m:oMath>'))
        table.cell(0,1).text='（1）'
        doc.save(self.source)
        self.raw=self.source.read_bytes()
        plan=self.invoke('--diagnose')['plan']
        plan['links']={'chapters':[],'resolve':{},'reason':'末列为左侧原生公式编号'}
        result=self.invoke(plan=plan)
        self.assertEqual(result['audit']['cross_reference_audit']['recognized_references'],2)
        self.assertEqual(result['audit']['omml'],1)
        self.assertEqual(result['audit']['status'],'PASS')

    def test_pagetag_and_ambiguous_duplicate(self):
        from paperfit import crossref_gate, word_engine
        doc=Document()
        p=doc.add_paragraph('优化算法\t')
        word_engine.field(p,'PAGEREF _Toc123','9')
        self.assertEqual(list(crossref_gate.candidates(doc._element)),[])
        doc.add_paragraph('见表1。')
        for caption in ['表1 甲','表1 乙']:
            doc.add_paragraph(caption)
            doc.add_table(rows=2,cols=2)
        doc.save(self.source)
        self.raw=self.source.read_bytes()
        packet=self.invoke('--diagnose')
        self.assertTrue(any(i['reason']=='duplicate printed label' for i in packet['audit']['issues']))
        plan=packet['plan']
        plan['links']={'chapters':[],'resolve':{},'reason':'同名表格'}
        self.assertEqual(self.invoke(plan=plan)['status'],'BLOCKED')
        self.assertEqual(list(self.root.glob('*.docx')),[self.source])
