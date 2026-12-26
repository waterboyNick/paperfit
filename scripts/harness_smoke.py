"""Run a deterministic smoke check through an installed PaperFit Harness launcher.

This script is for a real Windows Harness acceptance session. It creates only
synthetic data under a disposable workspace child and never touches user files.
A successful run proves launcher discovery, the Agent-facing ``run`` command,
DOCX delivery, manifest persistence and audit status. It does not prove Word
Desktop visual or editing acceptance.
"""
from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile


MANAGED_MARKER = ".dsh/skills/paperfit"
SIDECAR_MARKER = ".agents/skills/paperfit"


def parse_args(argv=None):
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--workspace", required=True, type=Path)
    p.add_argument("--fixture", type=Path,
                   default=Path(__file__).resolve().parents[1] / "tests" / "fixtures" / "harness_smoke_manuscript.json")
    p.add_argument("--keep", action="store_true", help="keep the disposable smoke directory")
    p.add_argument("--sidecar", action="store_true",
                   help="explicitly test the .agents sidecar installation instead of the managed .dsh Skill")
    return p.parse_args(argv)


def locate_skill(workspace: Path, *, sidecar=False) -> Path:
    root = workspace / (SIDECAR_MARKER if sidecar else MANAGED_MARKER)
    if (root / "SKILL.md").is_file() and (root / "launch.py").is_file() and (root / "install.json").is_file():
        return root
    raise RuntimeError("INSTALLED_SKILL_NOT_FOUND")


def launcher_vector(skill: Path) -> tuple[Path, Path]:
    skill_text = (skill / "SKILL.md").read_text(encoding="utf-8")
    start = skill_text.find("```json")
    if start < 0:
        raise RuntimeError("SKILL_VECTOR_NOT_FOUND")
    start = skill_text.find("\n", start) + 1
    end = skill_text.find("\n```", start)
    if end < 0:
        raise RuntimeError("SKILL_VECTOR_NOT_CLOSED")
    vector = json.loads(skill_text[start:end].strip())
    if not isinstance(vector, list) or len(vector) != 2:
        raise RuntimeError("SKILL_VECTOR_INVALID")
    python, launcher = Path(vector[0]), Path(vector[1])
    if launcher.resolve() != (skill / "launch.py").resolve():
        raise RuntimeError("SKILL_LAUNCHER_MISMATCH")
    if not python.is_file() or not launcher.is_file():
        raise RuntimeError("LAUNCHER_RUNTIME_NOT_FOUND")
    return python, launcher


def run_smoke(workspace: Path, fixture: Path, *, keep=False, sidecar=False) -> dict:
    workspace = workspace.expanduser().resolve(strict=True)
    fixture = fixture.expanduser().resolve(strict=True)
    if fixture.suffix.lower() != ".json":
        raise RuntimeError("FIXTURE_MUST_BE_JSON")
    source_bytes = fixture.read_bytes()
    skill = locate_skill(workspace, sidecar=sidecar)
    python, launcher = launcher_vector(skill)
    root = Path(tempfile.mkdtemp(prefix="paperfit-harness-smoke-", dir=str(workspace)))
    request = root / "request.json"
    manuscript = root / "manuscript.json"
    jobs = root / "jobs"
    output = root / "smoke-output.docx"
    try:
        manuscript.write_bytes(source_bytes)
        request.write_text(json.dumps({
            "task": "create_or_format_paper",
            "intent": "Agent 生成的合成论文，使用内置模板并生成可编辑 Word",
            "source_files": [str(manuscript)],
            "language": "zh-CN",
            "genre": "course_report",
            "output": {"docx": True},
            "constraints": {"preserve_content": True, "preserve_original": True},
        }, ensure_ascii=False, indent=2), encoding="utf-8")
        env = dict(os.environ)
        env.pop("PYTHONPATH", None)
        env.pop("PYTHONHOME", None)
        proc = subprocess.run(
            [str(python), "-I", str(launcher), "run", str(request),
             "--workspace", str(jobs), "--out", str(output)],
            cwd=str(workspace), env=env, capture_output=True, text=True,
            encoding="utf-8", errors="replace", timeout=300,
        )
        stdout = proc.stdout.strip()
        result = json.loads(stdout) if stdout else {}
        manifests = list(jobs.glob("*/manifest.json"))
        manifest = json.loads(manifests[0].read_text(encoding="utf-8")) if len(manifests) == 1 else {}
        checks = {
            "launcher_discovered": True,
            "process_exit_code": proc.returncode,
            "job_status": result.get("status"),
            "manifest_status": manifest.get("status"),
            "docx_exists": output.is_file(),
            "source_unchanged": manuscript.read_bytes() == source_bytes,
            "artifact_count": len(result.get("artifacts") or []),
            "audit_tool_called": any(c.get("name") == "paperfit.document.audit"
                                     for c in result.get("tool_calls") or []),
        }
        checks["status"] = "PASS" if (
            proc.returncode == 0
            and result.get("status") == "DELIVERED"
            and manifest.get("status") == "DELIVERED"
            and checks["docx_exists"]
            and checks["source_unchanged"]
            and checks["artifact_count"] == 1
            and checks["audit_tool_called"]
        ) else "FAIL"
        return {
            "status": checks["status"],
            "scope": ("sidecar launcher discovery, Agent run, DOCX delivery and manifest audit"
                      if sidecar else "managed .dsh Skill discovery, Agent run, DOCX delivery and manifest audit"),
            "checks": checks,
            "output": str(output) if output.is_file() else None,
            "manifest": str(manifests[0]) if len(manifests) == 1 else None,
            "stderr_tail": proc.stderr[-1000:] if proc.returncode else "",
            "desktop_word": "NOT_RUN",
            "visual_review": "NOT_RUN",
            "cleanup": "KEPT" if keep else "REMOVED",
        }
    finally:
        if not keep:
            shutil.rmtree(root, ignore_errors=True)


def main(argv=None):
    args = parse_args(argv)
    try:
        print(json.dumps(run_smoke(args.workspace, args.fixture, keep=args.keep, sidecar=args.sidecar),
                         ensure_ascii=False, indent=2))
        return 0
    except Exception as exc:
        print(json.dumps({"status": "BLOCKED", "code": type(exc).__name__,
                          "message": str(exc)[:500], "desktop_word": "NOT_RUN"},
                         ensure_ascii=False, indent=2))
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
