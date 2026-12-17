"""Explicit local workspace, executable probes and classified failures.

No permissions are changed. Upstream MathType is called as installed, in a
normal child process with a scoped environment; no encoder or tempfile patch.
"""
from __future__ import annotations

from contextlib import contextmanager
from importlib import import_module, metadata
import json
import os
import re
from pathlib import Path
import shutil
import subprocess
import sys
import uuid


class RuntimeIssue(RuntimeError):
    def __init__(self, code, phase, detail, context=None):
        super().__init__(detail)
        self.code, self.phase = code, phase
        self.context = context or {}


def failure(exc, phase="operation"):
    if isinstance(exc, RuntimeIssue):
        code, phase = exc.code, exc.phase
    elif isinstance(exc, PermissionError) or getattr(exc, "winerror", None) == 5:
        code = "PERMISSION_DENIED"
    elif isinstance(exc, subprocess.TimeoutExpired):
        code = "TIMEOUT"
    elif isinstance(exc, (ImportError, metadata.PackageNotFoundError)) or any(x in str(exc) for x in ("MathType dependency unavailable", "Cannot import the installed MathType dependency")):
        code = "MISSING_DEPENDENCY"
    elif "requires academic-mathtype-engine==" in str(exc) or "MathType import does not match" in str(exc):
        code = "DEPENDENCY_VERSION_MISMATCH"
    elif "failed to render preview" in str(exc):
        code = "TEX_EXECUTION_FAILED"
    elif "Mathtext rejected the preview" in str(exc):
        code = "PREVIEW_UNSUPPORTED"
    elif "timed out" in str(exc).lower():
        code = "TIMEOUT"
    elif isinstance(exc, FileNotFoundError):
        code = "MISSING_PATH"
    elif isinstance(exc, ValueError):
        code = "INVALID_OR_UNSUPPORTED_INPUT"
    else:
        code = "OPERATION_FAILED"
    hints = {"PERMISSION_DENIED": "工作区或输出目录权限不足，请使用宿主正式授权流程。",
             "UPSTREAM_TEMP_FAILED": "当前环境无法使用公式引擎所需的临时目录；停止生成，请确认宿主权限。",
             "MISSING_DEPENDENCY": "缺少所需依赖，请使用正式安装流程。",
             "DEPENDENCY_VERSION_MISMATCH": "依赖版本不受支持，请核对固定发行版本。",
             "TEX_EXECUTION_FAILED": "已找到 TeX 工具，但实际渲染失败；当前版本不会自动切换后端。",
             "PREVIEW_UNSUPPORTED": "当前渲染后端不支持该公式结构，无法交付正确预览。",
             "TIMEOUT": "运行超时，请停止重复尝试。",
             "MISSING_PATH": "请选择已存在且获得授权的工作目录。"}
    return {"status": "BLOCKED", "code": code, "phase": phase, "detail": str(exc)[:2000],
            "message_zh": hints.get(code, "操作受阻，请核对具体原因。"),
            **(exc.context if isinstance(exc, RuntimeIssue) else {})}


def workspace():
    return Path(os.environ.get("PAPERFIT_WORK_DIR", str(Path.cwd()))).expanduser().resolve()


def make_child(path):
    # Python 3.12.4+ Windows gives 0o700 special ACL semantics (gh-118486).
    # Use normal inherited access in the already authorized private workspace.
    if sys.platform == "win32":
        path.mkdir()
    else:
        path.mkdir(mode=0o700)


@contextmanager
def staging(parent=None):
    """Create a private-name child in an authorized existing directory.

    Use ordinary mkdir/inherited permissions, not a system ACL modification.
    Never relocate a failed request to another directory automatically.
    """
    parent = Path(parent if parent is not None else workspace()).expanduser().resolve()
    if not parent.is_dir():
        raise RuntimeIssue("MISSING_PATH", "staging", "工作或输出目录不存在，请选择已授权的现有目录。")
    child = parent / (".paperfit-" + uuid.uuid4().hex)
    make_child(child)
    try:
        yield child
    except BaseException as original:
        try:
            shutil.rmtree(child)
        except OSError as cleanup:
            if isinstance(original, Exception):
                info = failure(original)
                context = {**(original.context if isinstance(original, RuntimeIssue) else {}),
                           "cleanup_status": "BLOCKED", "cleanup_detail": str(cleanup)[:500]}
                raise RuntimeIssue(info["code"], info["phase"], info["detail"], context) from original
        raise
    else:
        try:
            shutil.rmtree(child)
        except OSError as exc:
            raise RuntimeIssue("CLEANUP_FAILED", "staging_cleanup", str(exc)) from exc


def probe_directory(path):
    """Perform actual create/write/read/replace/cleanup on synthetic files."""
    try:
        with staging(path) as folder:
            source = folder / "source"
            target = folder.with_suffix(".probe")
            source.write_bytes(b"paperfit probe")
            with target.open("xb"):
                pass
            try:
                target.write_bytes(b"replace me")
                source.replace(target)
                if source.exists() or target.read_bytes() != b"paperfit probe":
                    raise RuntimeIssue("PUBLISH_CHECK_FAILED", "directory", "Atomic replacement probe mismatch")
            finally:
                target.unlink()
        if folder.exists():
            raise RuntimeIssue("CLEANUP_FAILED", "directory", "Probe directory was not removed")
        return {"status": "PASS", "path": str(Path(path).resolve()),
                "create_write_read_replace_cleanup": "PASS"}
    except Exception as exc:
        return {**failure(exc, "directory"), "path": str(Path(path).resolve())}


def math_collection(cases, out, *, work_dir=None):
    """Call the pinned public collection writer through a bounded local worker."""
    if not isinstance(cases, list) or not 1 <= len(cases) <= 1000:
        raise ValueError("Supply 1 to 1000 equation cases")
    out = Path(out).resolve()
    if out.exists():
        raise ValueError("Use a new output path")
    with staging(work_dir) as folder, staging(out.parent) as output_stage:
        staged = output_stage / "collection.docx"
        temp, cache = folder / "tmp", folder / "cache"
        make_child(temp)
        if "PAPERFIT_CACHE_DIR" in os.environ:
            cache = Path(os.environ["PAPERFIT_CACHE_DIR"]).expanduser().resolve()
            check = probe_directory(cache)
            if check["status"] != "PASS":
                raise RuntimeIssue(check["code"], "cache", check["detail"])
        else:
            make_child(cache)
        request, response = folder / "cases.json", folder / "result.json"
        request.write_text(json.dumps(cases, ensure_ascii=False), encoding="utf-8")
        env = {**os.environ, "TMP": str(temp), "TEMP": str(temp), "TMPDIR": str(temp),
               "MPLCONFIGDIR": str(cache), "MPLBACKEND": "Agg", "PYTHONUTF8": "1"}
        # The pinned writer bounds each TeX subprocess to 20 s. This outer
        # limit also covers the remaining worker work; no automatic retries.
        try:
            result = subprocess.run([sys.executable, "-m", "paperfit._math_worker",
                                     str(request), str(staged), str(response)],
                                    env=env, stdin=subprocess.DEVNULL, capture_output=True,
                                    timeout=60 + 45 * len(cases))
        except subprocess.TimeoutExpired as exc:
            raise RuntimeIssue("TIMEOUT", "math_worker", "公式生成超过执行时限。") from exc
        if not response.is_file():
            raise RuntimeIssue("WORKER_FAILED", "math_worker", f"公式进程未返回有效报告 (exit {result.returncode})")
        report = json.loads(response.read_text(encoding="utf-8"))
        if report.get("status") != "PASS":
            raise RuntimeIssue(report.get("code", "WORKER_FAILED"), report.get("phase", "math_worker"),
                               report.get("detail", "公式生成失败"),
                               {k:report[k] for k in ("preview_backend_expected",) if k in report})
        if result.returncode or not staged.is_file():
            raise RuntimeIssue("WORKER_FAILED", "math_worker", "公式进程未成功生成文件")
        if out.exists():
            raise ValueError("Use a new output path")
        staged.replace(out)
        return report


# The exact formulas from the redacted compatibility handoff; no user text.
PROBES = (
    {"id": "fraction", "label": "Fraction", "latex": r"x=\frac{-b\pm\sqrt{b^2-4ac}}{2a}"},
    {"id": "matrix", "label": "Matrix", "latex": r"\begin{pmatrix}a&b\\c&d\end{pmatrix}"},
)


def probe_math(work_dir, output_dir):
    """Actually exercise the official writer, independently for both structures."""
    rows = []
    with staging(output_dir) as folder:
        for case in PROBES:
            if rows and rows[0]["status"] != "PASS":
                rows.append({"id": case["id"], "status": "NOT_RUN", "reason": "first probe blocked; no repeated execution"})
                break
            try:
                rows.append({"id": case["id"], **math_collection([case], folder / (case["id"] + ".docx"), work_dir=work_dir)})
            except Exception as exc:
                rows.append({"id": case["id"], **failure(exc, "math_probe")})
    return {"status": "PASS" if all(r["status"] == "PASS" for r in rows) else "BLOCKED",
            "probes": rows, "preview_quality": "NOT_RUN", "desktop_editing": "NOT_RUN"}


def command_probe(args):
    try:
        result = subprocess.run(args, stdin=subprocess.DEVNULL, capture_output=True,
                                text=True, encoding="utf-8", errors="replace", timeout=15)
        return {"status": "PASS" if result.returncode == 0 else "BLOCKED",
                "returncode": result.returncode,
                "detail": (result.stdout or result.stderr).strip()[:400]}
    except Exception as exc:
        return failure(exc, "command_probe")


def supported_dependency(distribution, value):
    # The supported release ranges are also declared in pyproject.toml.
    if distribution == "python-docx":
        return value == "1.2.0"
    if not re.fullmatch(r"[0-9]+(?:\.[0-9]+)*", value):
        return False
    major = int(value.split(".")[0])
    return major == 6 if distribution == "lxml" else major in (11, 12)


def doctor(*, math=False, work_dir=None, output_dir=None, template_dir=None):
    """Stdlib entry: even absent document dependencies can be diagnosed."""
    from . import __version__
    from .mathtype_release import VERSION as pin
    work_dir = Path(work_dir if work_dir is not None else workspace()).resolve()
    output_dir = Path(output_dir if output_dir is not None else work_dir).resolve()
    dirs = {"workspace": probe_directory(work_dir), "output": probe_directory(output_dir)}
    if template_dir is not None:
        dirs["templates"] = probe_directory(template_dir)
    deps = {}
    for distribution, module in (("python-docx", "docx"), ("lxml", "lxml.etree"), ("Pillow", "PIL.Image")):
        try:
            import_module(module)
            actual = metadata.version(distribution)
            if not supported_dependency(distribution, actual):
                raise RuntimeIssue("DEPENDENCY_VERSION_MISMATCH", "dependency_import", distribution + "==" + actual)
            deps[distribution] = {"status": "PASS", "version": actual}
        except Exception as exc:
            deps[distribution] = failure(exc, "dependency_import")
    try:
        mv = metadata.version("academic-mathtype-engine")
    except metadata.PackageNotFoundError:
        mv = None
    base_ok = sys.version_info >= (3, 10) and all(x["status"] == "PASS" for x in [*dirs.values(), *deps.values()])
    if math and base_ok:
        try:
            formulas = probe_math(work_dir, output_dir)
        except Exception as exc:
            formulas = failure(exc, "math_probe")
    else:
        formulas = {"status": "BLOCKED" if math else "NOT_REQUIRED", "preview_quality": "NOT_RUN",
                    "desktop_editing": "NOT_RUN"}
    return {"status": "PASS" if base_ok and (not math or formulas["status"] == "PASS") else "BLOCKED",
            "paperfit": __version__, "python": sys.version.split()[0], "interpreter": sys.executable,
            "home": os.environ.get("PAPERFIT_HOME", str(Path.home() / ".paperfit")),
            "directories": dirs, "dependencies": deps,
            "installer": command_probe([sys.executable, "-m", "pip", "--version"]),
            "math_installed": mv, "math_version_matches": mv == pin,
            "pandoc": shutil.which("pandoc"), "latex": shutil.which("latex"), "dvipng": shutil.which("dvipng"),
            "math": formulas, "note": "Installer/PATH inventory is separate from generation; math probes are not visual or desktop acceptance."}
