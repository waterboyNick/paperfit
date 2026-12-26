"""Agent-facing task contract and lightweight job orchestration.

This module deliberately does not generate DOCX files.  It gives a Harness Agent a
stable request/result contract around the existing deterministic document engine.
Jobs are append-only at the artifact level and never overwrite user inputs.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime, timezone
from enum import Enum
import hashlib
import json
from pathlib import Path
import uuid
from typing import Any, Mapping, Sequence


class JobStatus(str, Enum):
    INTAKE = "INTAKE"
    MANUSCRIPT_READY = "MANUSCRIPT_READY"
    TEMPLATE_RESOLVED = "TEMPLATE_RESOLVED"
    PLAN_READY = "PLAN_READY"
    BUILT = "BUILT"
    AUDITED = "AUDITED"
    DELIVERED = "DELIVERED"
    REVIEW_REQUIRED = "REVIEW_REQUIRED"
    BLOCKED = "BLOCKED"


class TemplateSupport(str, Enum):
    FULL_TEMPLATE = "FULL_TEMPLATE"
    ASSISTED_TEMPLATE = "ASSISTED_TEMPLATE"
    REFERENCE_ONLY = "REFERENCE_ONLY"
    INVALID_INPUT = "INVALID_INPUT"


_ALLOWED_TRANSITIONS: dict[JobStatus, frozenset[JobStatus]] = {
    JobStatus.INTAKE: frozenset({JobStatus.MANUSCRIPT_READY, JobStatus.TEMPLATE_RESOLVED,
                                 JobStatus.REVIEW_REQUIRED, JobStatus.BLOCKED}),
    JobStatus.MANUSCRIPT_READY: frozenset({JobStatus.TEMPLATE_RESOLVED, JobStatus.REVIEW_REQUIRED,
                                           JobStatus.BLOCKED}),
    JobStatus.TEMPLATE_RESOLVED: frozenset({JobStatus.PLAN_READY, JobStatus.REVIEW_REQUIRED,
                                            JobStatus.BLOCKED}),
    JobStatus.PLAN_READY: frozenset({JobStatus.BUILT, JobStatus.REVIEW_REQUIRED,
                                     JobStatus.BLOCKED}),
    JobStatus.BUILT: frozenset({JobStatus.AUDITED, JobStatus.REVIEW_REQUIRED,
                                JobStatus.BLOCKED}),
    JobStatus.AUDITED: frozenset({JobStatus.DELIVERED, JobStatus.REVIEW_REQUIRED,
                                  JobStatus.BLOCKED}),
    JobStatus.REVIEW_REQUIRED: frozenset({JobStatus.MANUSCRIPT_READY, JobStatus.TEMPLATE_RESOLVED,
                                          JobStatus.PLAN_READY, JobStatus.BUILT, JobStatus.AUDITED,
                                          JobStatus.DELIVERED, JobStatus.BLOCKED}),
    JobStatus.BLOCKED: frozenset(),
    JobStatus.DELIVERED: frozenset(),
}


def _utc_now() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def _path_list(values: Sequence[str | Path] | None) -> tuple[Path, ...]:
    if values is None:
        return ()
    return tuple(Path(value).expanduser() for value in values)


@dataclass(frozen=True)
class AgentRequest:
    """Validated input exchanged between Harness Agent and PaperFit."""

    task: str
    intent: str = ""
    source_files: tuple[Path, ...] = ()
    reference_files: tuple[Path, ...] = ()
    language: str | None = None
    genre: str | None = None
    builtin_template: str | None = None
    output: Mapping[str, Any] = field(default_factory=lambda: {"docx": True})
    constraints: Mapping[str, Any] = field(default_factory=lambda: {
        "preserve_content": True,
        "preserve_original": True,
    })
    metadata: Mapping[str, Any] = field(default_factory=dict)

    def __post_init__(self) -> None:
        if not isinstance(self.task, str) or not self.task.strip():
            raise ValueError("task must be a non-empty string")
        if not isinstance(self.intent, str):
            raise ValueError("intent must be a string")
        if not isinstance(self.output, Mapping) or not isinstance(self.constraints, Mapping):
            raise ValueError("output and constraints must be objects")
        if not isinstance(self.metadata, Mapping):
            raise ValueError("metadata must be an object")

    @classmethod
    def from_dict(cls, value: Mapping[str, Any]) -> "AgentRequest":
        if not isinstance(value, Mapping):
            raise ValueError("request must be an object")
        source = value.get("source_files", ())
        reference = value.get("reference_files", ())
        if not isinstance(source, (list, tuple)) or not isinstance(reference, (list, tuple)):
            raise ValueError("source_files and reference_files must be arrays")
        return cls(
            task=value.get("task", ""),
            intent=value.get("intent", ""),
            source_files=_path_list(source),
            reference_files=_path_list(reference),
            language=value.get("language"),
            genre=value.get("genre"),
            builtin_template=value.get("builtin_template", value.get("template")),
            output=dict(value.get("output") or {"docx": True}),
            constraints=dict(value.get("constraints") or {
                "preserve_content": True,
                "preserve_original": True,
            }),
            metadata=dict(value.get("metadata") or {}),
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "task": self.task,
            "intent": self.intent,
            "source_files": [str(p) for p in self.source_files],
            "reference_files": [str(p) for p in self.reference_files],
            "language": self.language,
            "genre": self.genre,
            "builtin_template": self.builtin_template,
            "output": dict(self.output),
            "constraints": dict(self.constraints),
            "metadata": dict(self.metadata),
        }


@dataclass
class JobManifest:
    """Persistable state for one Agent/PaperFit task."""

    job_id: str
    request: AgentRequest
    workspace: Path
    status: JobStatus = JobStatus.INTAKE
    artifacts: list[dict[str, Any]] = field(default_factory=list)
    evidence: list[dict[str, Any]] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    questions: list[str] = field(default_factory=list)
    next_action: str | None = "inspect_request"
    tool_calls: list[dict[str, Any]] = field(default_factory=list)
    template_profile: dict[str, Any] | None = None
    desktop_word: str = "NOT_REQUESTED"
    error: dict[str, Any] | None = None
    created_at: str = field(default_factory=_utc_now)
    updated_at: str = field(default_factory=_utc_now)

    @property
    def manifest_path(self) -> Path:
        return self.workspace / "manifest.json"

    def transition(self, status: JobStatus | str, *, next_action: str | None = None,
                   reason: str | None = None) -> "JobManifest":
        target = status if isinstance(status, JobStatus) else JobStatus(status)
        if target == self.status:
            if next_action is not None:
                self.next_action = next_action
            self.updated_at = _utc_now()
            return self
        if target not in _ALLOWED_TRANSITIONS[self.status]:
            raise ValueError(f"invalid job transition {self.status.value} -> {target.value}")
        previous = self.status.value
        self.status = target
        self.next_action = next_action
        if reason:
            self.evidence.append({"kind": "state_transition", "from": previous,
                                  "to": target.value, "reason": reason})
        self.updated_at = _utc_now()
        if target == JobStatus.BLOCKED and reason:
            self.error = {"code": "BLOCKED", "message": reason}
        return self

    def add_tool_call(self, name: str, *, status: str = "PASS",
                      inputs: Mapping[str, Any] | None = None,
                      outputs: Mapping[str, Any] | None = None) -> None:
        if not isinstance(name, str) or not name.strip():
            raise ValueError("tool call name must be non-empty")
        self.tool_calls.append({
            "name": name,
            "status": status,
            "inputs": dict(inputs or {}),
            "outputs": dict(outputs or {}),
            "at": _utc_now(),
        })
        self.updated_at = _utc_now()

    def add_artifact(self, path: str | Path, *, kind: str, label: str | None = None,
                     role: str | None = None) -> dict[str, Any]:
        candidate = Path(path).expanduser().resolve()
        protected = {p.expanduser().resolve() for p in (*self.request.source_files,
                                                        *self.request.reference_files)}
        if candidate in protected:
            raise ValueError("artifact cannot overwrite a source or reference file")
        if not candidate.exists() or not candidate.is_file():
            raise FileNotFoundError(candidate)
        item: dict[str, Any] = {
            "kind": kind,
            "path": str(candidate),
            "sha256": hashlib.sha256(candidate.read_bytes()).hexdigest(),
            "size_bytes": candidate.stat().st_size,
        }
        if label is not None:
            item["label"] = label
        if role is not None:
            item["role"] = role
        self.artifacts.append(item)
        self.updated_at = _utc_now()
        return item

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": "1.0",
            "job_id": self.job_id,
            "status": self.status.value,
            "workspace": str(self.workspace),
            "request": self.request.to_dict(),
            "artifacts": list(self.artifacts),
            "evidence": list(self.evidence),
            "warnings": list(self.warnings),
            "questions": list(self.questions),
            "next_action": self.next_action,
            "tool_calls": list(self.tool_calls),
            "template_profile": self.template_profile,
            "desktop_word": self.desktop_word,
            "error": self.error,
            "created_at": self.created_at,
            "updated_at": self.updated_at,
        }

    def save(self) -> Path:
        self.workspace.mkdir(parents=True, exist_ok=True)
        temp = self.manifest_path.with_suffix(".json.tmp")
        temp.write_text(json.dumps(self.to_dict(), ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        temp.replace(self.manifest_path)
        return self.manifest_path


def create_job(request: AgentRequest | Mapping[str, Any], workspace: str | Path) -> JobManifest:
    """Create and persist a new job without touching any input file."""
    req = request if isinstance(request, AgentRequest) else AgentRequest.from_dict(request)
    root = Path(workspace).expanduser().resolve()
    root.mkdir(parents=True, exist_ok=True)
    job_id = f"job-{datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%SZ')}-{uuid.uuid4().hex[:8]}"
    job = JobManifest(job_id=job_id, request=req, workspace=root / job_id)
    job.save()
    return job


def load_job(manifest: str | Path) -> JobManifest:
    path = Path(manifest).expanduser().resolve()
    data = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(data, Mapping) or data.get("schema_version") != "1.0":
        raise ValueError("unsupported job manifest")
    job = JobManifest(
        job_id=data["job_id"],
        request=AgentRequest.from_dict(data["request"]),
        workspace=Path(data["workspace"]),
        status=JobStatus(data["status"]),
        artifacts=list(data.get("artifacts") or []),
        evidence=list(data.get("evidence") or []),
        warnings=list(data.get("warnings") or []),
        questions=list(data.get("questions") or []),
        next_action=data.get("next_action"),
        tool_calls=list(data.get("tool_calls") or []),
        template_profile=data.get("template_profile"),
        desktop_word=data.get("desktop_word", "NOT_REQUESTED"),
        error=data.get("error"),
        created_at=data.get("created_at", _utc_now()),
        updated_at=data.get("updated_at", _utc_now()),
    )
    if job.manifest_path != path:
        raise ValueError("manifest path does not match workspace")
    return job


def understand_template(reference: str | Path) -> dict[str, Any]:
    """Build an Agent-facing profile from one external DOCX without writing it.

    The profile is an evidence packet, not an approval. It deliberately keeps
    the existing read-only diagnosis scoped and maps its observations into the
    product support levels used by the orchestration contract.
    """
    from . import template_diagnosis

    path = Path(reference).expanduser().resolve()
    base: dict[str, Any] = {
        "path": str(path),
        "support": TemplateSupport.INVALID_INPUT.value,
        "status": "BLOCKED",
        "evidence": [],
        "risks": [],
        "questions": [],
        "next_action": "provide_valid_docx",
    }
    if path.suffix.lower() != ".docx":
        base["risks"].append("参考模板必须是 DOCX 文件。")
        return base
    if not path.exists() or not path.is_file():
        base["risks"].append("参考模板文件不存在。")
        return base
    try:
        report = template_diagnosis.diagnose(path)
    except Exception as exc:
        base["risks"].append(f"模板无法读取或诊断失败：{str(exc)[:240]}")
        return base

    sections = report.get("sections") or []
    candidates = list(report.get("body_candidates") or [])
    full = report.get("full_thesis") or {}
    suggested = full.get("suggested_mapping_check") or {}
    table_review = bool(full.get("table_review_required"))
    if suggested.get("status") == "PASS" and not table_review:
        support = TemplateSupport.ASSISTED_TEMPLATE
        next_action = "review_template_profile"
        questions = ["请核对封面字段、页眉页脚和目录规则后再生成。"]
    elif candidates:
        support = TemplateSupport.ASSISTED_TEMPLATE
        next_action = "choose_body_section"
        questions = ["请确认哪个分节代表正文，再决定是否复用正文样式。"]
    else:
        support = TemplateSupport.REFERENCE_ONLY
        next_action = "use_builtin_or_manual_mapping"
        questions = ["模板缺少可安全迁移的正文样本，请选择内置模板或人工确认映射。"]

    risks: list[str] = []
    if table_review:
        risks.append("封面字段表需要人工核对。")
    if full.get("status") == "BLOCKED":
        risks.append("完整论文结构未通过只读检查。")
    if not candidates:
        risks.append("没有发现可安全学习的正文候选分节。")
    observed = sorted({role for row in sections for role in row.get("observed_roles", [])})
    sha = report.get("source_sha256")
    profile = {
        "schema": "paperfit-template-profile/1",
        "source_sha256": sha,
        "sections": sections,
        "body_candidates": candidates,
        "observed_roles": observed,
        "full_thesis": full,
    }
    return {
        "status": "PASS",
        "support": support.value,
        "profile": profile,
        "evidence": [
            {"kind": "template_diagnosis", "scope": report.get("scope"),
             "source_sha256": sha},
            {"kind": "body_candidates", "sections": candidates,
             "observed_roles": observed},
        ],
        "risks": risks,
        "questions": questions,
        "next_action": next_action,
    }


def run_structured_job(request: AgentRequest | Mapping[str, Any], workspace: str | Path,
                       output: str | Path | None = None) -> dict[str, Any]:
    """Run the first thin vertical slice for an Agent-produced manuscript JSON.

    This deliberately handles only the no-reference, built-in-template path.  A
    supplied reference is returned as ``REVIEW_REQUIRED`` so the Agent can call
    template understanding before any document is generated.
    """
    from .cli import audit_document, build_document
    from . import templates

    req = request if isinstance(request, AgentRequest) else AgentRequest.from_dict(request)
    job = create_job(req, workspace)

    def blocked(code: str, message: str) -> dict[str, Any]:
        job.error = {"code": code, "message": message}
        job.transition(JobStatus.BLOCKED, reason=message, next_action=None)
        job.save()
        return job.to_dict()

    if len(req.source_files) != 1:
        return blocked("SOURCE_COUNT", "structured job requires exactly one manuscript JSON source")
    source = req.source_files[0].expanduser().resolve()
    if not source.exists() or not source.is_file():
        return blocked("MISSING_SOURCE", f"manuscript source does not exist: {source}")
    if source.suffix.lower() != ".json":
        return blocked("UNSUPPORTED_MANUSCRIPT", "structured job requires a .json manuscript source")

    job.transition(JobStatus.MANUSCRIPT_READY, next_action="resolve_template")
    if req.reference_files:
        if len(req.reference_files) != 1:
            job.questions.append("当前任务只支持一个参考模板，请保留一个模板后重试。")
            job.transition(JobStatus.REVIEW_REQUIRED, next_action="choose_one_reference",
                           reason="multiple external references require Agent selection")
            job.save()
            return job.to_dict()
        profile = understand_template(req.reference_files[0])
        job.template_profile = profile
        job.add_tool_call("paperfit.template.inspect",
                          inputs={"reference": str(req.reference_files[0])},
                          outputs={"status": profile.get("status"),
                                   "support": profile.get("support"),
                                   "next_action": profile.get("next_action")})
        job.evidence.append({"kind": "template", "support": profile.get("support"),
                             "reference_files": [str(p) for p in req.reference_files],
                             "source_sha256": (profile.get("profile") or {}).get("source_sha256")})
        job.questions.extend(profile.get("questions") or [])
        job.warnings.extend(profile.get("risks") or [])
        if profile.get("support") == TemplateSupport.INVALID_INPUT.value:
            job.transition(JobStatus.BLOCKED, next_action="provide_valid_docx",
                           reason="external reference is invalid")
        else:
            job.transition(JobStatus.REVIEW_REQUIRED, next_action=profile.get("next_action"),
                           reason="external reference requires Agent review")
        job.save()
        return job.to_dict()

    selected = templates.builtin_template(req.builtin_template,
                                          language=req.language, genre=req.genre)
    job.evidence.append({"kind": "template", "support": "FULL_TEMPLATE",
                         "selection": "explicit" if req.builtin_template else "automatic",
                         "template": selected["id"],
                         "template_name": selected["name"],
                         "profile": selected["profile"],
                         "contract": selected.get("contract")})
    job.transition(JobStatus.TEMPLATE_RESOLVED, next_action="plan_layout")
    job.transition(JobStatus.PLAN_READY, next_action="render_document")

    if output is None:
        destination = job.workspace / "paperfit-output.docx"
    else:
        destination = Path(output).expanduser().resolve()
    protected = {p.expanduser().resolve() for p in (*req.source_files, *req.reference_files)}
    if destination in protected:
        return blocked("OUTPUT_OVERWRITES_INPUT", "output cannot overwrite a source or reference file")
    if destination.exists():
        return blocked("OUTPUT_EXISTS", f"output already exists: {destination}")

    try:
        result = build_document(source, destination, builtin_template=selected["id"])
    except Exception as exc:
        return blocked("BUILD_FAILED", str(exc))
    job.add_tool_call("paperfit.document.render",
                      inputs={"template": selected["id"], "profile": selected["profile"]},
                      outputs={"status": result.get("status", "PASS"),
                               "template": selected["id"],
                               "contract": result.get("template_contract"),
                               "equations": result.get("word", {}).get("equations", 0),
                               "math_backend": result.get("word", {}).get("engine")})
    equation_count = result.get("word", {}).get("equations", 0)
    job.evidence.append({
        "kind": "math",
        "status": "PASS" if equation_count else "NOT_REQUESTED",
        "equations": equation_count,
        "engine": result.get("word", {}).get("engine"),
        "message": ("已调用固定 academic-mathtype-engine 生成原生 MathType 对象。"
                    if equation_count else "本次稿件没有公式块，因此未调用 MathType。"),
    })
    job.transition(JobStatus.BUILT, next_action="audit_document")

    try:
        audit = audit_document(destination)
    except Exception as exc:
        return blocked("AUDIT_FAILED", str(exc))
    job.add_tool_call("paperfit.document.audit", inputs={"output": str(destination)},
                      outputs={"status": audit.get("status", "UNKNOWN")})
    job.evidence.append({"kind": "audit", "status": audit.get("status"),
                         "scope": audit.get("scope")})
    if audit.get("status") != "PASS":
        job.warnings.append("document audit did not pass")
        job.transition(JobStatus.REVIEW_REQUIRED, next_action="review_audit",
                       reason="generated document requires review")
        job.save()
        return job.to_dict()
    job.transition(JobStatus.AUDITED, next_action="deliver")
    job.add_artifact(destination, kind="docx", label="PaperFit generated document", role="delivery")
    job.transition(JobStatus.DELIVERED, next_action=None)
    job.evidence.append({
        "kind": "desktop_word",
        "status": job.desktop_word,
        "required": False,
        "message": "PaperFit 交付可编辑 DOCX 不依赖 Word 桌面自动化。",
    })
    job.save()
    return job.to_dict()
