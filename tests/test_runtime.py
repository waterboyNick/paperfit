"""Environment probes and failure isolation; no changes to host permissions."""
import importlib.util
from io import BytesIO
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import Mock, patch

from paperfit import cli, runtime
from paperfit._math_worker import probe_upstream_temp, preview_metrics


class Environment(unittest.TestCase):
    def setUp(self):
        t = tempfile.TemporaryDirectory()
        self.addCleanup(t.cleanup)
        self.root = Path(t.name)

    def test_directory_probe_and_missing_path(self):
        sentinel = self.root / "original.txt"
        sentinel.write_text("original", encoding="utf-8")
        self.assertEqual(runtime.probe_directory(self.root)["status"], "PASS")
        self.assertEqual(list(self.root.iterdir()), [sentinel])
        self.assertEqual(sentinel.read_text(encoding="utf-8"), "original")
        missing = self.root / "missing"
        r = runtime.probe_directory(missing)
        self.assertEqual(r["code"], "MISSING_PATH")
        self.assertFalse(missing.exists())

    def test_windows_directory_creation_policy(self):
        path = Mock()
        with patch.object(runtime.sys, "platform", "win32"):
            runtime.make_child(path)
        path.mkdir.assert_called_once_with()
        path.reset_mock()
        with patch.object(runtime.sys, "platform", "linux"):
            runtime.make_child(path)
        path.mkdir.assert_called_once_with(mode=0o700)

    def test_permission_and_upstream_temp_failures(self):
        with patch.object(runtime, "make_child", side_effect=PermissionError("denied")):
            self.assertEqual(runtime.probe_directory(self.root)["code"], "PERMISSION_DENIED")
        with patch.dict(os.environ, {"TMPDIR": str(self.root)}), \
                patch("paperfit._math_worker.tempfile.gettempdir", return_value=str(self.root)), \
                patch("paperfit._math_worker.tempfile.TemporaryDirectory", side_effect=PermissionError("denied")):
            with self.assertRaises(runtime.RuntimeIssue) as raised:
                probe_upstream_temp(self.root)
        self.assertEqual(raised.exception.code, "UPSTREAM_TEMP_FAILED")
        self.assertEqual(list(self.root.iterdir()), [])

    def test_text_doctor_never_requires_math(self):
        with patch.object(runtime, "probe_math", side_effect=AssertionError("unexpected math")):
            report = cli.doctor(work_dir=self.root, output_dir=self.root, template_dir=self.root)
        self.assertEqual(report["status"], "PASS")
        self.assertEqual(report["math"]["status"], "NOT_REQUIRED")
        self.assertEqual(report["directories"]["templates"]["status"], "PASS")
        self.assertEqual(list(self.root.iterdir()), [])

    def test_missing_dependencies_reported_without_generation(self):
        with patch.object(runtime, "import_module", side_effect=ImportError("simulated missing dependency")), \
                patch.object(runtime, "probe_math", side_effect=AssertionError("unexpected generation")):
            r = cli.doctor(math=True, work_dir=self.root)
        self.assertEqual(r["status"], "BLOCKED")
        self.assertTrue(all(x["code"] == "MISSING_DEPENDENCY" for x in r["dependencies"].values()))
        self.assertEqual(r["math"]["status"], "BLOCKED")

    def test_version_constraints(self):
        self.assertTrue(runtime.supported_dependency("python-docx", "1.2.0"))
        self.assertFalse(runtime.supported_dependency("python-docx", "0.8.11"))
        self.assertFalse(runtime.supported_dependency("lxml", "5.4.0"))
        self.assertTrue(runtime.supported_dependency("lxml", "6.1.3"))
        self.assertTrue(runtime.supported_dependency("Pillow", "12.3.0"))
        self.assertFalse(runtime.supported_dependency("Pillow", "13.0.0"))

    def test_blank_preview_rejected_and_metrics_recorded(self):
        from PIL import Image
        def png(blank):
            im = Image.new("RGB", (20, 10), "white")
            if not blank:
                im.putpixel((5, 4), (0, 0, 0))
            buf = BytesIO()
            im.save(buf, format="PNG")
            return buf.getvalue()
        shape = {"style":"width:4.00pt;height:2.00pt"}
        with self.assertRaises(runtime.RuntimeIssue) as raised:
            preview_metrics(png(True), shape, "test")
        self.assertEqual(raised.exception.code, "PREVIEW_BLANK")
        result = preview_metrics(png(False), shape, "test")
        self.assertEqual(result["preview_pixels"], [20,10])
        self.assertEqual(result["ink_bbox_pixels"], [5,4,6,5])
        self.assertEqual(result["donor_object_points"], [4.0,2.0])

    def test_worker_timeout_no_output_or_residual_stage(self):
        out = self.root / "failed.docx"
        with patch.object(runtime.subprocess, "run", side_effect=subprocess.TimeoutExpired("worker", 1)):
            with self.assertRaises(runtime.RuntimeIssue) as raised:
                runtime.math_collection([runtime.PROBES[0]], out, work_dir=self.root)
        self.assertEqual(raised.exception.code, "TIMEOUT")
        self.assertFalse(out.exists())
        self.assertEqual(list(self.root.iterdir()), [])

    def test_failed_worker_cannot_publish_partial_document(self):
        out = self.root / "failed.docx"
        def fail_after_write(args, **kwargs):
            Path(args[-2]).write_bytes(b"not a valid Word")
            Path(args[-1]).write_text(json.dumps({"status":"BLOCKED", "code":"NATIVE_PAYLOAD_MISMATCH",
                                                 "phase":"native_payload", "detail":"Formula fraction"}), encoding="utf-8")
            return subprocess.CompletedProcess(args, 1)
        with patch.object(runtime.subprocess, "run", side_effect=fail_after_write):
            with self.assertRaises(runtime.RuntimeIssue) as raised:
                runtime.math_collection([runtime.PROBES[0]], out, work_dir=self.root)
        self.assertEqual(raised.exception.code, "NATIVE_PAYLOAD_MISMATCH")
        self.assertFalse(out.exists())
        self.assertEqual(list(self.root.iterdir()), [])

    def test_cleanup_failure_retains_original_blocker(self):
        stage = None
        try:
            with patch.object(runtime.shutil, "rmtree", side_effect=PermissionError("cleanup denied")):
                with self.assertRaises(runtime.RuntimeIssue) as raised:
                    with runtime.staging(self.root) as stage:
                        raise runtime.RuntimeIssue("UPSTREAM_TEMP_FAILED", "upstream_temp", "denied")
            self.assertEqual(raised.exception.code, "UPSTREAM_TEMP_FAILED")
            self.assertEqual(raised.exception.context["cleanup_status"], "BLOCKED")
        finally:
            if stage is not None and stage.exists():
                shutil.rmtree(stage)

    @unittest.skipIf(importlib.util.find_spec("academic_mathtype"), "Requires missing optional backend")
    def test_math_doctor_missing_backend(self):
        r = cli.doctor(math=True, work_dir=self.root)
        self.assertEqual(r["status"], "BLOCKED")
        self.assertEqual(r["math"]["probes"][0]["code"], "MISSING_DEPENDENCY")
        self.assertEqual(r["math"]["probes"][1]["status"], "NOT_RUN")
        self.assertEqual(list(self.root.iterdir()), [])


@unittest.skipUnless(importlib.util.find_spec("academic_mathtype"), "Optional MathType package not installed")
class MathEnvironment(unittest.TestCase):
    def setUp(self):
        t = tempfile.TemporaryDirectory()
        self.addCleanup(t.cleanup)
        self.root = Path(t.name)

    @unittest.skipUnless(shutil.which("latex") and shutil.which("dvipng"), "Working TeX required for full probes")
    def test_real_fraction_and_matrix(self):
        r = runtime.probe_math(self.root, self.root)
        self.assertEqual(r["status"], "PASS")
        self.assertEqual([p["preview_backend"] for p in r["probes"]], ["tex", "tex"])
        self.assertTrue(all(p["native_payload"] == "PASS" for p in r["probes"]))
        self.assertEqual(r["preview_quality"], "NOT_RUN")
        self.assertTrue(all(p["formulas"][0]["ink_bbox_pixels"] and len(p["formulas"][0]["ole_sha256"]) == 64 for p in r["probes"]))
        self.assertEqual(list(self.root.iterdir()), [])

    @unittest.skipUnless(sys.platform != "win32", "POSIX fixture uses a shell script")
    def test_present_but_failing_tex(self):
        fake = self.root / "bin"
        fake.mkdir()
        calls = self.root / "calls.txt"
        for name in ("latex", "dvipng"):
            p = fake / name
            p.write_text('#!/bin/sh\nprintf "called\\n" >> "$PAPERFIT_TEST_CALLS"\nexit 7\n', encoding="utf-8")
            p.chmod(0o700)
        with patch.dict(os.environ, {"PATH": str(fake), "PAPERFIT_TEST_CALLS": str(calls)}):
            r = cli.doctor(math=True, work_dir=self.root)
        self.assertEqual(r["status"], "BLOCKED")
        self.assertTrue(r["latex"])
        self.assertEqual(r["math"]["probes"][0]["code"], "TEX_EXECUTION_FAILED")
        self.assertEqual(r["math"]["probes"][0]["preview_backend_expected"], "tex")
        self.assertEqual(r["math"]["probes"][1]["status"], "NOT_RUN")
        self.assertEqual(calls.read_text(encoding="utf-8").splitlines(), ["called"])
        self.assertEqual(set(self.root.iterdir()), {fake, calls})

    @unittest.skipUnless(sys.platform != "win32", "POSIX PATH isolation fixture")
    def test_mathtext_capability_and_real_failure_no_output(self):
        empty = self.root / "empty-bin"
        empty.mkdir()
        with patch.dict(os.environ, {"PATH": str(empty)}):
            r = runtime.probe_math(self.root, self.root)
            self.assertEqual(r["status"], "BLOCKED")
            fraction, matrix = r["probes"]
            self.assertEqual(fraction["preview_backend"], "mathtext")
            self.assertEqual(fraction["native_payload"], "PASS")
            self.assertEqual(matrix["code"], "PREVIEW_UNSUPPORTED")
            self.assertEqual(matrix["preview_backend_expected"], "mathtext")
            source = self.root / "cases.json"
            source.write_text(json.dumps(list(runtime.PROBES)), encoding="utf-8")
            with patch.dict(os.environ, {"PAPERFIT_WORK_DIR": str(self.root)}):
                with self.assertRaises(runtime.RuntimeIssue):
                    cli.math_document(source, self.root / "blocked.docx")
        self.assertFalse((self.root / "blocked.docx").exists())
        self.assertEqual(set(self.root.iterdir()), {empty, source})


if __name__ == "__main__":
    unittest.main()
