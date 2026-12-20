"""Local synthetic integration cases for semantic rich assembly."""
import json
from pathlib import Path
import tempfile
import unittest

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.opc.part import Part
from docx.opc.packuri import PackURI
from docx.opc.constants import RELATIONSHIP_TYPE as RT, CONTENT_TYPE as CT
from docx.shared import Inches
from PIL import Image

from paperfit import auto_fit, cli, rich_fit, section_stories, style_extraction as sx


class RichFit(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root=root=Path(temp.name)
        self.template=root/'template.docx'
        self.source=root/'source.docx'
        self.out=root/'result.docx'
        self.rules=root/'rules.json'
        d=Document()
        for line in ['论文题目','姓名','导师','声明','摘要','正文样例']:
            d.add_paragraph(line)
        d.save(self.template)
        self.response=dict(mode='hybrid',source_sha256=sx.digest(self.template.read_bytes()),rows=[],
                           structure=dict(title='d0',name='d1',advisor='d2',declaration='d3',abstract='d4',body='d5'))
        self.rules.write_text(json.dumps(self.response))
        d=Document()
        for line in ['工作区使用情况','姓名：甲方   指导教师：乙方','摘要','样本文字。','关键词：样本',
                     'Abstract','Sample text.','Keywords: sample','1 研究背景','段落内容。']:
            d.add_paragraph(line)
        d.paragraphs[-1]._p.append(parse_xml(f'<w:r {nsdecls("w")}><w:footnoteReference w:id="1"/></w:r>'))
        notes=f'<w:footnotes {nsdecls("w")}><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>合成脚注。</w:t></w:r></w:p></w:footnote></w:footnotes>'
        part=Part(PackURI('/word/footnotes.xml'),CT.WML_FOOTNOTES,notes.encode(),d.part.package)
        d.part.relate_to(part,RT.FOOTNOTES)
        image=root/'sample.png'
        Image.new('RGB',(20,10),'teal').save(image)
        d.add_picture(str(image),width=Inches(1))
        for line in ['图1 测试','参见资料[1]。','参考文献','[1] 合成资料。','附录 A','补充信息。','致谢','致谢内容。']:
            d.add_paragraph(line)
        d.save(self.source)

    def test_cli_roundtrip(self):
        original=self.source.read_bytes()
        args=cli.parser().parse_args(['auto-fit',str(self.template),str(self.source),'--rich',
                                       '--rules',str(self.rules),'--out',str(self.out)])
        report=auto_fit.run(args)
        self.assertEqual(report['rich'],dict(figures=1,footnotes=1,end_paragraphs=4))
        self.assertIn('SEQ Figure',Document(self.out)._element.xml)
        self.assertEqual([z['zone'] for z in report['stories']],['cover','abstract','abstract_en','toc','body'])
        self.assertEqual(report['story_checks'],10)
        self.assertEqual(original,self.source.read_bytes())
        with self.assertRaises(ValueError):
            auto_fit.run(args)

    def test_story_inheritance(self):
        d=Document()
        d.settings.odd_and_even_pages_header_footer=True
        d.sections[0].header.paragraphs[0].text='PRIVATE'
        d.sections[0].even_page_header.paragraphs[0].text='OTHER'
        d.add_section().different_first_page_header_footer=True
        d.sections[1].first_page_footer.paragraphs[0]._p.append(
            parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr=" PAGE "/>'))
        d.save(self.template)
        out=Document()
        for _ in range(5):
            out.add_section()
        indices=dict(cover=1,declaration=1,abstract=1,abstract_en=1,toc=1,body=2)
        records=section_stories.apply(self.template,out,indices,'Local title',{})
        out.save(self.out)
        self.assertEqual(records[-1]['variants']['first_footer'],'page')
        self.assertEqual(records[-1]['variants']['even_header'],'local_title')
        self.assertEqual(section_stories.audit(self.out,records),26)
        self.assertFalse(any(b'PRIVATE' in v or b'OTHER' in v for k,v in sx.package(self.out).items()
                             if k.startswith('word/header')))
        records[-1]['first']=False
        with self.assertRaises(ValueError):
            section_stories.audit(self.out,records)

    def test_no_unapproved_picture_or_stale_response(self):
        for review,approved in [(self.response,['a'*64]),(dict(self.response,source_sha256='0'*64),[])]:
            with self.assertRaises(ValueError):
                rich_fit.build(self.template,self.source,self.out,review,{},approved)
            self.assertFalse(self.out.exists())


class FigureReferences(unittest.TestCase):
    def test_static_figure_reference_is_linked_before_renumbering(self):
        fixture=RichFit('test_cli_roundtrip')
        self.addCleanup(fixture.doCleanups)
        fixture.setUp()
        d=Document(fixture.source)
        next(p for p in d.paragraphs if p.text.startswith('参见资料')).add_run('参见图1，另已绘图2次。')
        d.save(fixture.source)
        t=Document(fixture.template)
        t.add_paragraph('图2-1 说明')
        t.save(fixture.template)
        fixture.response['source_sha256']=sx.digest(fixture.template.read_bytes())
        result=rich_fit.build(fixture.template,fixture.source,fixture.out,fixture.response,{})
        self.assertEqual(result['draft']['figure_links'],1)
        self.assertEqual(result['chapter_captions']['references'],1)
        text=''.join(p.text for p in Document(fixture.out).paragraphs)
        self.assertIn('参见图1-1，另已绘图2次。',text)


class ReviewedSections(unittest.TestCase):
    def test_custom_markers(self):
        fixture=RichFit()
        fixture.setUp()
        self.addCleanup(fixture.doCleanups)
        doc=Document(fixture.source)
        aliases={}
        for i,role,text in [(2,'abstract','内容提要'),(5,'abstract_en','Executive Summary'),(13,'bibliography','Works Cited')]:
            doc.paragraphs[i].text=text
            aliases[role]=dict(paragraph=i,text=text,reason='核对前后文及版式')
        doc.save(fixture.source)
        original=fixture.source.read_bytes()
        result=rich_fit.build(fixture.template,fixture.source,fixture.out,fixture.response,{},sections=aliases)
        self.assertEqual(result['rich']['footnotes'],1)
        self.assertEqual(fixture.source.read_bytes(),original)
        self.assertIn('Sample text.',Document(fixture.out)._element.xml)
        aliases['abstract']['paragraph']=3
        with self.assertRaises(ValueError):
            rich_fit.prepare(fixture.source,fixture.root/'plain.docx',sections=aliases)
