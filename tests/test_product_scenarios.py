"""Product-level synthetic scenarios for the Agent-facing document workflow.

These tests deliberately exercise user journeys instead of internal template
parsers. They are the first regression layer for the future task orchestrator.
"""
from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document

from paperfit import cli


FIXTURE = Path(__file__).parent / "fixtures" / "product_scenarios.json"
VALID_STATES = {
    "INTAKE", "MANUSCRIPT_READY", "TEMPLATE_RESOLVED", "PLAN_READY",
    "BUILT", "AUDITED", "DELIVERED", "REVIEW_REQUIRED", "BLOCKED",
}
VALID_TEMPLATE_STATUSES = {"FULL_TEMPLATE", "ASSISTED_TEMPLATE", "REFERENCE_ONLY", "INVALID_INPUT"}


def write_spec(path: Path, *, profile: str = "CN_REPORT") -> Path:
    path.write_text(json.dumps({
        "schema_version": "2.0",
        "profile": profile,
        "title": "Synthetic PaperFit Scenario",
        "blocks": [
            {"type": "heading", "level": 1, "text": "1 Introduction"},
            {"type": "paragraph", "content": "This paragraph is synthetic and contains no user data."},
        ],
    }, ensure_ascii=False), encoding="utf-8")
    return path


def write_docx(path: Path, *paragraphs: str) -> Path:
    doc = Document()
    for text in paragraphs:
        doc.add_paragraph(text)
    doc.save(path)
    return path


class ProductScenarioFixture(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        payload = json.loads(FIXTURE.read_text(encoding="utf-8"))
        cls.payload = payload

    def test_fixture_has_product_journeys_and_valid_contract_values(self):
        self.assertEqual(self.payload["schema_version"], "paperfit-product-scenarios/1")
        scenarios = self.payload["scenarios"]
        self.assertEqual(len(scenarios), 6)
        ids = {item["id"] for item in scenarios}
        self.assertEqual(len(ids), len(scenarios))
        self.assertIn("default_cn_report", ids)
        self.assertIn("default_en_paper", ids)
        self.assertIn("external_template_requires_review", ids)
        self.assertIn("external_template_reference_only", ids)
        for item in scenarios:
            self.assertIn(item["template_status"], VALID_TEMPLATE_STATUSES)
            self.assertTrue(item["expected_states"])
            self.assertTrue(set(item["expected_states"]).issubset(VALID_STATES))
            self.assertEqual(item["expected_states"][0], "INTAKE")

    def test_default_cn_report_creates_editable_docx(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = write_spec(root / "manuscript.json")
            output = root / "cn-report.docx"
            result = cli.build_document(source, output, builtin=True)
            self.assertEqual(result["status"], "PASS")
            self.assertEqual(result["word"]["word_profile"], "CN_REPORT")
            self.assertTrue(output.is_file())
            self.assertEqual(cli.audit_document(output)["status"], "PASS")
            self.assertIn("Synthetic PaperFit Scenario", Document(output).paragraphs[0].text)

    def test_default_english_paper_creates_editable_docx(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = write_spec(root / "manuscript-en.json", profile="EN_PAPER")
            output = root / "en-paper.docx"
            result = cli.build_document(source, output, builtin=True)
            self.assertEqual(result["status"], "PASS")
            self.assertTrue(output.is_file())
            self.assertEqual(result["word"]["equations"], 0)
            document = Document(output)
            self.assertEqual(document.paragraphs[0].text, "Synthetic PaperFit Scenario")

    def test_existing_docx_format_keeps_original_and_delivers_copy(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = write_docx(root / "draft.docx", "用户初稿标题", "原稿正文，必须保留。")
            before = source.read_bytes()
            output = root / "draft-formatted.docx"
            with patch.object(cli, "emit") as emit:
                exit_code = cli.main(["format", str(source), "--out", str(output)])
            self.assertEqual(exit_code, 0)
            result = emit.call_args.args[0]
            self.assertEqual(result["status"], "PASS")
            self.assertTrue(output.is_file())
            self.assertEqual(before, source.read_bytes())
            self.assertNotEqual(before, output.read_bytes())
            self.assertIn("原稿正文", " ".join(p.text for p in Document(output).paragraphs))

    def test_external_template_enters_review_before_output(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = write_docx(root / "draft.docx", "论文标题", "正文内容。")
            reference = write_docx(root / "school-template.docx", "论文题目", "姓名", "导师", "声明", "正文示例")
            output = root / "should-not-be-published.docx"
            with patch.object(cli, "emit") as emit:
                exit_code = cli.main(["format", str(source), "--reference", str(reference), "--out", str(output)])
            self.assertEqual(exit_code, 0)
            result = emit.call_args.args[0]
            self.assertEqual(result["next_action"], "REVIEW_TEMPLATE")
            self.assertEqual(result["status"], "REVIEW_REQUIRED")
            self.assertFalse(output.exists())
            self.assertIn("packet", result)
            self.assertEqual(result["packet"]["mode"], "hybrid")

    def test_iterative_revision_creates_new_version_without_overwriting(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = write_docx(root / "draft.docx", "第一版标题", "第一版正文。")
            before = source.read_bytes()
            first = root / "paper-v1.docx"
            second = root / "paper-v2.docx"
            with patch.object(cli, "emit") as emit:
                cli.main(["format", str(source), "--out", str(first)])
                first_result = emit.call_args.args[0]
                cli.main(["format", str(first), "--out", str(second)])
                second_result = emit.call_args.args[0]
            self.assertEqual(first_result["status"], "PASS")
            self.assertEqual(second_result["status"], "PASS")
            self.assertTrue(first.is_file())
            self.assertTrue(second.is_file())
            self.assertEqual(before, source.read_bytes())
            self.assertNotEqual(first, second)
            self.assertIn("第一版正文", " ".join(p.text for p in Document(second).paragraphs))


if __name__ == "__main__":
    unittest.main()
