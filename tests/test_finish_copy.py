import json
from tempfile import TemporaryDirectory
from pathlib import Path
from unittest import TestCase
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from paperfit import cli,finish_copy


class Copy(TestCase):
    def setUp(self):
        tmp=TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root=Path(tmp.name)
        self.src=self.root/'original.docx'
        self.copy=self.root/'copy.docx'
        self.out=self.root/'new.docx'
        d=Document()
        d.add_heading('校园调查',0)
        d.add_paragraph('经济学专业 课程作业草稿')
        d.save(self.src)
        d=Document()
        d.add_paragraph('校园调查')
        d.add_table(rows=1,cols=2)
        d.add_section()
        d.add_paragraph('正文内容')
        d.save(self.copy)

    def call(self,*cmd):
        return finish_copy.run(cli.parser().parse_args(['finish-copy',*map(str,cmd)]))

    def test_keep_only_sourced_information(self):
        common=[self.copy,'--reference',self.copy,'--original',self.src]
        plan=self.call(*common,'--inspect')['plan']
        before=self.copy.read_bytes()
        plan.update(reason='恢复专业',spacing={'0':{'after':12}},tables={'1':{'indent':18,'single':True}},
                    retain=dict(block=1,after=0,text='统计学专业',gap=20))
        path=self.root/'plan.json'
        def run():
            path.write_text(json.dumps(plan))
            return self.call(*common,'--plan',path,'--out',self.out)
        with self.assertRaises(ValueError):
            run()
        self.assertFalse(self.out.exists())
        plan['retain']['text']='经济学专业'
        self.assertEqual(run()['audit']['status'],'PASS')
        self.assertEqual(Document(self.out).paragraphs[1].text,'经济学专业')
        self.assertEqual(self.copy.read_bytes(),before)
        self.out.unlink()
        plan['source_sha256']='wrong'
        with self.assertRaises(ValueError):
            run()

    def test_keep_direct_decoration(self):
        d=Document(self.src)
        border=OxmlElement('w:pBdr')
        edge=OxmlElement('w:bottom')
        edge.set(qn('w:val'),'double')
        border.append(edge)
        d.paragraphs[0]._p.get_or_add_pPr().append(border)
        d.save(self.src)
        with self.assertRaises(ValueError):
            self.call(self.src,'--clean-title','--out',self.out)
        self.assertFalse(self.out.exists())
