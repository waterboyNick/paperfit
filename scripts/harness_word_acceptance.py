"""Run the managed .dsh launcher through a real Windows Word acceptance flow.

This command is intentionally Windows-only in practice. It refuses sidecar
``.agents`` installations, creates only synthetic output under ``--out-dir``,
and never attaches to or terminates an existing Word process. It always
delivers the task-level DOCX first. A low-integrity host returns ``DEFERRED``
with the delivered output and does not ask the user to switch terminals. The
launcher is expected to route through ``paperfit.desktop`` so desktop checks
retain their safety boundary.
"""
from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile


def parse_args(argv=None):
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--workspace", required=True, type=Path,
                   help="Harness project workspace containing the managed .dsh Skill")
    p.add_argument("--fixture", type=Path,
                   default=Path(__file__).resolve().parents[1]
                   / "tests" / "fixtures" / "harness_smoke_manuscript.json")
    p.add_argument("--out-dir", type=Path,
                   help="Output directory. Defaults to a disposable child of workspace")
    p.add_argument("--confirm-idle", action="store_true",
                   help="Pass the explicit Word idle confirmation to desktop commands")
    p.add_argument("--check-edit", action="store_true",
                   help="Ask word-finalize to run the native heading/TOC edit check")
    return p.parse_args(argv)


def locate_managed_skill(workspace: Path) -> Path:
    root = workspace / ".dsh" / "skills" / "paperfit"
    if not root.is_dir():
        raise RuntimeError("MANAGED_SKILL_NOT_FOUND")
    if not all((root / name).is_file() for name in ("SKILL.md", "launch.py", "install.json")):
        raise RuntimeError("MANAGED_SKILL_LAYOUT_INVALID")
    return root


def launcher_vector(skill: Path) -> tuple[Path, Path]:
    text = (skill / "SKILL.md").read_text(encoding="utf-8")
    start = text.find("```json")
    if start < 0:
        raise RuntimeError("SKILL_VECTOR_NOT_FOUND")
    start = text.find("\n", start) + 1
    end = text.find("\n```", start)
    if end < 0:
        raise RuntimeError("SKILL_VECTOR_NOT_CLOSED")
    vector = json.loads(text[start:end].strip())
    if not isinstance(vector, list) or len(vector) != 2:
        raise RuntimeError("SKILL_VECTOR_INVALID")
    python, launcher = Path(vector[0]), Path(vector[1])
    if launcher.resolve() != (skill / "launch.py").resolve():
        raise RuntimeError("SKILL_LAUNCHER_MISMATCH")
    if not python.is_file() or not launcher.is_file():
        raise RuntimeError("LAUNCHER_RUNTIME_NOT_FOUND")
    return python, launcher


def call(python: Path, launcher: Path, args: list[str], *, cwd: Path) -> tuple[int, dict, str]:
    env = dict(os.environ)
    env.pop("PYTHONPATH", None)
    env.pop("PYTHONHOME", None)
    proc = subprocess.run(
        [str(python), "-I", str(launcher), *args],
        cwd=str(cwd), env=env, capture_output=True, text=True,
        encoding="utf-8", errors="replace", timeout=600,
    )
    stdout = proc.stdout.strip()
    try:
        result = json.loads(stdout) if stdout else {}
    except json.JSONDecodeError:
        result = {"status": "INVALID_JSON", "stdout_tail": stdout[-1000:]}
    return proc.returncode, result, proc.stderr[-2000:]


def run_acceptance(args) -> dict:
    workspace = args.workspace.expanduser().resolve(strict=True)
    fixture = args.fixture.expanduser().resolve(strict=True)
    if fixture.suffix.lower() != ".json" or not fixture.is_file():
        raise RuntimeError("FIXTURE_MUST_BE_JSON")
    skill = locate_managed_skill(workspace)
    python, launcher = launcher_vector(skill)
    out = (args.out_dir.expanduser().resolve() if args.out_dir else
           Path(tempfile.mkdtemp(prefix="paperfit-word-acceptance-", dir=str(workspace))))
    out.mkdir(parents=True, exist_ok=True)
    request = out / "request.json"
    manuscript = out / "manuscript.json"
    jobs = out / "jobs"
    generated = out / "generated.docx"
    finalized = out / "word-finalized.docx"
    probe_workspace = out / "word-probe"
    request.write_text(json.dumps({
        "task": "create_or_format_paper",
        "intent": "合成论文，使用 PaperFit 内置中文课程报告模板并生成可编辑 Word",
        "source_files": [str(manuscript)],
        "language": "zh-CN",
        "genre": "course_report",
        "output": {"docx": True},
        "constraints": {"preserve_content": True, "preserve_original": True},
    }, ensure_ascii=False, indent=2), encoding="utf-8")
    fixture_bytes = fixture.read_bytes()
    manuscript.write_bytes(fixture_bytes)
    report = {"status": "BLOCKED", "scope": "managed .dsh launcher, run, optional Word probe, Word finalize and audit",
              "skill": str(skill), "output_dir": str(out), "desktop_word": "NOT_RUN",
              "product_delivery": "NOT_RUN"}
    rc, result, err = call(python, launcher, ["run", str(request), "--workspace", str(jobs), "--out", str(generated)], cwd=workspace)
    report["run"] = {"exit": rc, "result": result, "stderr_tail": err}
    if rc or result.get("status") != "DELIVERED" or not generated.is_file():
        report["code"] = "RUN_FAILED"
        return report
    if manuscript.read_bytes() != fixture_bytes:
        report["code"] = "SOURCE_CHANGED"
        return report
    rc, result, err = call(python, launcher, ["desktop-status"], cwd=workspace)
    report["desktop_status"] = {"exit": rc, "result": result, "stderr_tail": err}
    if result.get("status") == "DEFERRED" and result.get("code") == "NORMAL_USER_SESSION_REQUIRED":
        report.update(status="DEFERRED", product_delivery="DELIVERED", desktop_word="DEFERRED",
                      code="DESKTOP_HOST_UNAVAILABLE",
                      next_action="Word desktop requires a normal interactive user session")
        return report
    if rc or result.get("status") != "PASS":
        report["code"] = "DESKTOP_STATUS_FAILED"
        return report
    probe_workspace.mkdir(exist_ok=True)
    probe_args = ["word-probe", "--workspace", str(probe_workspace)]
    if args.confirm_idle:
        probe_args.append("--confirm-idle")
    rc, result, err = call(python, launcher, probe_args, cwd=workspace)
    report["word_probe"] = {"exit": rc, "result": result, "stderr_tail": err}
    if rc or result.get("status") != "PASS":
        report["code"] = "WORD_PROBE_FAILED"
        return report
    finalize_args = ["word-finalize", str(generated), "--out", str(finalized)]
    if args.confirm_idle:
        finalize_args.append("--confirm-idle")
    if args.check_edit:
        finalize_args.append("--check-edit")
    rc, result, err = call(python, launcher, finalize_args, cwd=workspace)
    report["word_finalize"] = {"exit": rc, "result": result, "stderr_tail": err}
    if rc or result.get("status") != "PASS" or not finalized.is_file():
        report["code"] = "WORD_FINALIZE_FAILED"
        return report
    rc, result, err = call(python, launcher, ["audit", str(finalized)], cwd=workspace)
    report["audit"] = {"exit": rc, "result": result, "stderr_tail": err}
    if rc or result.get("status") != "PASS":
        report["code"] = "FINAL_AUDIT_FAILED"
        return report
    report.update(status="PASS", product_delivery="DELIVERED", desktop_word="PASS", source_unchanged=True,
                  generated=str(generated), finalized=str(finalized))
    return report


def main(argv=None):
    args = parse_args(argv)
    try:
        report = run_acceptance(args)
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0 if report.get("status") in ("PASS", "DEFERRED") else 1
    except Exception as exc:
        print(json.dumps({"status": "BLOCKED", "code": type(exc).__name__,
                          "message": str(exc)[:500], "desktop_word": "NOT_RUN"},
                         ensure_ascii=False, indent=2))
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
