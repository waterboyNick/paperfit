import json
import tempfile
import unittest
from pathlib import Path

from paperfit import cli, templates


class BuiltinCatalog(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)

    def test_catalog_has_public_chinese_and_english_entries(self):
        items = templates.list_builtin_templates()
        self.assertEqual([x["id"] for x in items], ["cn-report", "cn-paper", "en-paper"])
        self.assertEqual(items[0]["profile"], "CN_REPORT")
        self.assertEqual(items[1]["profile"], "CN_PAPER")
        self.assertEqual(items[2]["profile"], "EN_PAPER")
        self.assertTrue(all(x["status"] == "BUILTIN" for x in items))

    def test_resolve_alias_and_intent_defaults(self):
        self.assertEqual(templates.builtin_template("中文学术论文")["id"], "cn-paper")
        self.assertEqual(templates.builtin_profile(language="en"), "EN_PAPER")
        self.assertEqual(templates.builtin_profile(genre="thesis"), "CN_PAPER")
        self.assertEqual(templates.builtin_profile(), "CN_REPORT")

    def test_catalog_is_separate_from_user_profiles(self):
        self.assertEqual(templates.list_templates(self.root), [])
        self.assertEqual(len(templates.list_catalog(self.root)), 3)

    def test_build_can_select_builtin_template_without_mutating_source(self):
        source = self.root / "source.json"
        source.write_text(json.dumps({
            "schema_version": "2.0",
            "profile": "CN_REPORT",
            "title": "Synthetic English Paper",
            "blocks": [
                {"type": "heading", "level": 1, "text": "Introduction"},
                {"type": "paragraph", "content": "Synthetic content for the built-in catalog test."},
            ],
        }), encoding="utf-8")
        original = source.read_bytes()
        out = self.root / "paper.docx"
        report = cli.build_document(source, out, builtin_template="en-paper")
        self.assertEqual(report["status"], "PASS")
        self.assertEqual(report["template"], "en-paper")
        self.assertEqual(report["template_kind"], "builtin")
        self.assertEqual(report["word_profile"], "EN_PAPER")
        self.assertEqual(report["word"]["word_profile"], "EN_PAPER")
        self.assertEqual(source.read_bytes(), original)

    def test_cli_template_list_exposes_builtins(self):
        args = cli.parser().parse_args(["template", "list"])
        self.assertEqual(args.action, "list")
        # The public command is checked by its output path in the parser-level
        # contract. Runtime output is exercised by the direct catalog tests.
        self.assertEqual(len(templates.list_catalog()), 3)

    def _write_thesis_source(self, path):
        path.write_text(json.dumps({
            "schema_version": "2.0",
            "profile": "CN_REPORT",
            "title": "Campus Reservation System",
            "thesis": {
                "cover": {
                    "label": "课程论文",
                    "fields": [
                        {"label": "课程名称", "value": "Information Systems"},
                        {"label": "作者", "value": "Li Ming"},
                        {"label": "学号", "value": "20261226001"},
                        {"label": "指导教师", "value": "Wang"},
                    ],
                },
                "abstract": {"paragraphs": ["中文摘要内容"], "keywords": ["系统"]},
                "abstract_en": {"paragraphs": ["English abstract content"], "keywords": ["system"]},
                "toc": False,
            },
            "blocks": [
                {"type": "heading", "level": 1, "text": "1 Introduction"},
                {"type": "paragraph", "content": "Body content."},
            ],
        }, ensure_ascii=False), encoding="utf-8")
        return path

    def test_builtin_contracts_separate_thesis_front_matter(self):
        from docx import Document
        source = self._write_thesis_source(self.root / "thesis.json")
        for template_id, expected in {
            "cn-report": {"course": True, "english_abstract": False},
            "cn-paper": {"course": False, "english_abstract": True},
            "en-paper": {"course": False, "english_abstract": True},
        }.items():
            out = self.root / f"{template_id}.docx"
            cli.build_document(source, out, builtin_template=template_id)
            text = "\n".join(p.text for p in Document(out).paragraphs)
            if expected["course"]:
                self.assertIn("课程名称", text)
            else:
                self.assertNotIn("课程名称", text)
                self.assertNotIn("学号", text)
                self.assertNotIn("指导教师", text)
            if expected["english_abstract"]:
                self.assertIn("English abstract content", text)
            else:
                self.assertNotIn("English abstract content", text)

    def test_structured_request_can_select_builtin_explicitly(self):
        from paperfit.orchestration import run_structured_job
        source = self.root / "source.json"
        source.write_text(json.dumps({
            "schema_version": "2.0", "profile": "CN_REPORT", "title": "Explicit",
            "blocks": [{"type": "heading", "level": 1, "text": "1 Body"},
                       {"type": "paragraph", "content": "Content."}],
        }), encoding="utf-8")
        result = run_structured_job({
            "task": "create_or_format_paper", "source_files": [str(source)],
            "builtin_template": "en-paper",
        }, self.root / "jobs", self.root / "explicit.docx")
        self.assertEqual(result["status"], "DELIVERED")
        self.assertEqual(result["evidence"][0]["selection"], "explicit")
        self.assertEqual(result["evidence"][0]["template"], "en-paper")
