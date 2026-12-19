"""End sections and independent render-cache verification with synthetic input."""
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from docx import Document

from paperfit import align, rich_fit, style_extraction as sx


class Refresh(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root=Path(tmp.name)
        self.ref=self.root/'reference.docx'
        self.source=self.root/'source.docx'
        self.out=self.root/'result.docx'
        d=Document()
        for line in ['论文题目','姓名','导师','声明','摘要','正文样例']:
            d.add_paragraph(line)
        d.save(self.ref)
        self.review=dict(mode='hybrid',source_sha256=sx.digest(self.ref.read_bytes()),rows=[],
                         structure=dict(title='d0',name='d1',advisor='d2',declaration='d3',abstract='d4',body='d5'))
        d=Document()
        self.end=['附录 A','附录中的文字是正文。','','附录 B 原始数据','列表如下。','致  谢','谢谢。','']
        for line in ['测试标题','姓名：甲方   指导教师：乙方','摘要','中文摘要。','关键词：样本',
                     'Abstract','Sample text.','Keywords: sample','1 研究背景','正文资料[1]。',
                     '参考文献','[1] 合成资料。',*self.end]:
            d.add_paragraph(line)
        d.save(self.source)

    @staticmethod
    def render(path,root):
        rows=align.rows(Document(path))
        labels=[align.key(p.text.split('\t')[0]) for p in rows]
        # Later entries also occur on a second TOC page before the body.
        pages=[['测试标题甲方乙方'],['摘要'],['abstract'],['目录',labels[0]],labels[1:]]
        return root/'preview.pdf',pages+[[t,str(i)] for i,t in enumerate(labels,1)]

    def test_automatic_refresh_includes_tail(self):
        original=self.source.read_bytes()
        with patch.object(align,'render',side_effect=self.render) as fn:
            result=rich_fit.build(self.ref,self.source,self.out,self.review,{})
        self.assertEqual(fn.call_count,2)
        self.assertEqual(result['toc'],'LIBREOFFICE_CACHE')
        doc=Document(self.out)
        self.assertEqual([p.text for p in align.rows(doc)][-3:],
                         ['附录 A\t3','附录 B 原始数据\t4','致  谢\t5'])
        self.assertEqual([p.text for p in doc.paragraphs[-len(self.end):]],self.end)
        self.assertEqual(original,self.source.read_bytes())
        self.assertFalse(self.out.with_suffix('.pdf').exists())

    def test_no_stale_cache_on_failure(self):
        for failed_pass in (1,2):
            with self.subTest(failed_pass=failed_pass):
                def fail(path,root):
                    if fn.call_count==failed_pass:
                        raise FileNotFoundError('Missing local renderer')
                    return self.render(path,root)
                out=self.root/f'out{failed_pass}.docx'
                with patch.object(align,'render',side_effect=fail) as fn:
                    result=rich_fit.build(self.ref,self.source,out,self.review,{})
                self.assertEqual(result['toc'],'UPDATE_REQUIRED')
                self.assertIn('更新目录',result['toc_note'])
                self.assertEqual(result['toc_links'],5)
                self.assertTrue(all(p.text.endswith('\t') for p in align.rows(Document(out))))
                self.assertEqual(len(Document(out)._element.xpath(
                    './/w:instrText[contains(.,"PAGEREF")]')),5)
                self.assertEqual(len(align.rows(Document(out))),5)

    def test_unusual_tail_kept_verbatim(self):
        self.assertFalse(rich_fit.end_sections(['附录','']))
        self.assertFalse(rich_fit.end_sections(['致谢','谢谢。','附录 A','附录内容。']))
