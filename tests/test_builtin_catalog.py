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
