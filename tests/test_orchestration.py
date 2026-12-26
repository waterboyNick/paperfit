import json
import tempfile
import unittest
from pathlib import Path

from paperfit.orchestration import (
    AgentRequest,
    JobStatus,
    TemplateSupport,
    create_job,
    load_job,
)


class OrchestrationContract(unittest.TestCase):
    def test_request_round_trip(self):
        request = AgentRequest.from_dict({
            "task": "create_or_format_paper",
            "intent": "按默认模板生成可编辑 Word",
            "source_files": ["draft.docx"],
            "reference_files": [],
            "language": "zh-CN",
            "genre": "report",
            "output": {"docx": True, "pdf_preview": True},
        })
        self.assertEqual(request.source_files, (Path("draft.docx"),))
        self.assertEqual(AgentRequest.from_dict(request.to_dict()).to_dict(), request.to_dict())
        self.assertEqual(TemplateSupport.FULL_TEMPLATE.value, "FULL_TEMPLATE")

    def test_empty_task_is_rejected(self):
        with self.assertRaises(ValueError):
            AgentRequest.from_dict({"task": ""})

    def test_job_persists_manifest_and_transitions(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "draft.docx"
            src.write_bytes(b"source")
            job = create_job({"task": "format", "source_files": [str(src)]}, Path(td) / "jobs")
            self.assertEqual(job.status, JobStatus.INTAKE)
            self.assertTrue(job.manifest_path.exists())
            job.transition(JobStatus.MANUSCRIPT_READY, next_action="resolve_template")
            job.transition(JobStatus.TEMPLATE_RESOLVED, next_action="plan")
            job.transition(JobStatus.PLAN_READY, next_action="render")
            job.transition(JobStatus.BUILT, next_action="audit")
            job.transition(JobStatus.AUDITED, next_action="deliver")
            job.save()
            loaded = load_job(job.manifest_path)
            self.assertEqual(loaded.status, JobStatus.AUDITED)
            self.assertEqual(loaded.request.source_files[0], src)
            raw = json.loads(job.manifest_path.read_text(encoding="utf-8"))
            self.assertEqual(raw["schema_version"], "1.0")

    def test_invalid_transition_is_rejected(self):
        with tempfile.TemporaryDirectory() as td:
            job = create_job({"task": "format"}, Path(td) / "jobs")
            with self.assertRaises(ValueError):
                job.transition(JobStatus.DELIVERED)
            job.transition(JobStatus.BLOCKED, reason="模板受保护")
            self.assertEqual(job.error["code"], "BLOCKED")

    def test_artifact_cannot_replace_source(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "draft.docx"
            src.write_bytes(b"source")
            job = create_job({"task": "format", "source_files": [str(src)]}, Path(td) / "jobs")
            with self.assertRaises(ValueError):
                job.add_artifact(src, kind="docx")
            output = Path(td) / "result.docx"
            output.write_bytes(b"output")
            artifact = job.add_artifact(output, kind="docx", role="delivery")
            self.assertEqual(len(artifact["sha256"]), 64)
            self.assertEqual(job.artifacts[0]["role"], "delivery")

    def test_tool_call_contract(self):
        with tempfile.TemporaryDirectory() as td:
            job = create_job({"task": "format"}, Path(td) / "jobs")
            job.add_tool_call("paperfit.template.inspect", status="REVIEW_REQUIRED",
                              inputs={"reference": "template.docx"},
                              outputs={"support": "ASSISTED_TEMPLATE"})
            self.assertEqual(job.tool_calls[0]["name"], "paperfit.template.inspect")
            self.assertEqual(job.tool_calls[0]["outputs"]["support"], "ASSISTED_TEMPLATE")

    def test_structured_job_builds_builtin_and_delivers(self):
        from paperfit.orchestration import run_structured_job
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            source = root / "manuscript.json"
            source.write_text(json.dumps({
                "schema_version": "2.0",
                "profile": "CN_REPORT",
                "title": "Agent 生成的测试论文",
                "blocks": [
                    {"type": "heading", "level": 1, "text": "研究概述"},
                    {"type": "paragraph", "content": "这是一段用于验证任务级编排的合成内容。"},
                ],
            }, ensure_ascii=False), encoding="utf-8")
            before = source.read_bytes()
            output = root / "result.docx"
            result = run_structured_job(
                {"task": "create_or_format_paper", "source_files": [str(source)]},
                root / "jobs", output,
            )
            self.assertEqual(result["status"], "DELIVERED")
            self.assertEqual(result["desktop_word"], "NOT_REQUESTED")
            self.assertTrue(output.exists())
            self.assertEqual(len(result["artifacts"]), 1)
            self.assertEqual(result["artifacts"][0]["role"], "delivery")
            self.assertEqual(source.read_bytes(), before)
            self.assertEqual([call["name"] for call in result["tool_calls"]],
                             ["paperfit.document.render", "paperfit.document.audit"])
            self.assertEqual(result["evidence"][0]["template"], "cn-report")

    def test_structured_job_chooses_english_builtin_from_request(self):
        from paperfit.orchestration import run_structured_job
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            source = root / "manuscript.json"
            source.write_text(json.dumps({
                "schema_version": "2.0",
                "profile": "CN_REPORT",
                "title": "Synthetic English Agent Paper",
                "blocks": [{"type": "paragraph", "content": "Synthetic English content."}],
            }), encoding="utf-8")
            result = run_structured_job(
                {"task": "create_or_format_paper", "source_files": [str(source)],
                 "language": "en-US", "genre": "paper"},
                root / "jobs", root / "english.docx",
            )
            self.assertEqual(result["status"], "DELIVERED")
            self.assertEqual(result["evidence"][0]["template"], "en-paper")
            self.assertEqual(result["tool_calls"][0]["inputs"]["profile"], "EN_PAPER")

    def test_structured_job_with_reference_waits_for_agent_review(self):
        from docx import Document
        from paperfit.orchestration import run_structured_job
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            source = root / "manuscript.json"
            source.write_text(json.dumps({"blocks": []}), encoding="utf-8")
            reference = root / "school-template.docx"
            doc = Document()
            doc.add_paragraph("1 Introduction")
            doc.add_paragraph("This is a synthetic body paragraph long enough to be a candidate sample. " * 2)
            doc.save(reference)
            result = run_structured_job(
                {"task": "create_or_format_paper", "source_files": [str(source)],
                 "reference_files": [str(reference)]},
                root / "jobs", root / "result.docx",
            )
            self.assertEqual(result["status"], "REVIEW_REQUIRED")
            self.assertFalse((root / "result.docx").exists())
            self.assertEqual(result["next_action"], "choose_body_section")
            self.assertEqual(result["template_profile"]["support"], "ASSISTED_TEMPLATE")
            self.assertEqual(result["tool_calls"][0]["name"], "paperfit.template.inspect")
            self.assertTrue(result["template_profile"]["profile"]["body_candidates"])

    def test_understand_template_invalid_input_is_blocked_without_output(self):
        from paperfit.orchestration import run_structured_job
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            source = root / "manuscript.json"
            source.write_text(json.dumps({"blocks": []}), encoding="utf-8")
            reference = root / "school-template.txt"
            reference.write_text("not a docx", encoding="utf-8")
            result = run_structured_job(
                {"task": "create_or_format_paper", "source_files": [str(source)],
                 "reference_files": [str(reference)]},
                root / "jobs", root / "result.docx",
            )
            self.assertEqual(result["status"], "BLOCKED")
            self.assertEqual(result["template_profile"]["support"], "INVALID_INPUT")
            self.assertFalse((root / "result.docx").exists())

    def test_cli_run_exposes_agent_job_contract(self):
        from unittest.mock import patch
        from paperfit import cli
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            source = root / "manuscript.json"
            source.write_text(json.dumps({
                "schema_version": "2.0",
                "profile": "CN_REPORT",
                "title": "CLI Agent Job",
                "blocks": [{"type": "paragraph", "content": "Synthetic content."}],
            }), encoding="utf-8")
            request = root / "request.json"
            request.write_text(json.dumps({
                "task": "create_or_format_paper",
                "source_files": [str(source)],
                "language": "zh-CN",
                "genre": "course_report",
            }), encoding="utf-8")
            output = root / "result.docx"
            with patch.object(cli, "emit") as emit:
                exit_code = cli.main(["run", str(request), "--workspace", str(root / "jobs"),
                                      "--out", str(output)])
            self.assertEqual(exit_code, 0)
            self.assertEqual(emit.call_args.args[0]["status"], "DELIVERED")
            self.assertTrue(output.exists())


if __name__ == "__main__":
    unittest.main()
