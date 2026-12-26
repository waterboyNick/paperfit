"""Local, content-free named reference profiles; no uploads or executable assets."""
from __future__ import annotations

import json
import os
from pathlib import Path
from .runtime import staging
import re
import unicodedata

from . import style_extraction

SCHEMA = "paperfit-template/1"
PLAN_SCHEMA = "paperfit-thesis-template/1"

# First-class, content-free built-in templates. These entries resolve to
# deterministic word_engine profiles and never write a user template file.
BUILTIN_CATALOG = (
    {
        "id": "cn-report",
        "name": "中文课程报告",
        "profile": "CN_REPORT",
        "language": "zh-CN",
        "genre": "course_report",
        "description": "中文课程报告。保留课程归属信息，只生成中文摘要，不默认生成英文摘要。",
        "contract": {
            "cover": "course_assignment",
            "abstracts": ["zh"],
            "course_fields": True,
        },
    },
    {
        "id": "cn-paper",
        "name": "中文学术论文",
        "profile": "CN_PAPER",
        "language": "zh-CN",
        "genre": "paper",
        "description": "中文学术论文。去除课程作业字段，保留正文和学术论文结构，可保留中英文摘要。",
        "contract": {
            "cover": "academic_title",
            "abstracts": ["zh", "en"],
            "course_fields": False,
        },
    },
    {
        "id": "en-paper",
        "name": "English Academic Paper",
        "profile": "EN_PAPER",
        "language": "en",
        "genre": "paper",
        "description": "English academic paper. No course cover, student ID, supervisor, or assignment date unless explicitly supplied as author metadata.",
        "contract": {
            "cover": "academic_title",
            "abstracts": ["en"],
            "course_fields": False,
        },
    },
)

_BUILTIN_ALIASES = {
    "cn-report": "cn-report", "CN_REPORT": "cn-report", "中文课程报告": "cn-report",
    "course-report": "cn-report", "course_report": "cn-report",
    "cn-paper": "cn-paper", "CN_PAPER": "cn-paper", "中文学术论文": "cn-paper",
    "en-paper": "en-paper", "EN_PAPER": "en-paper", "English Academic Paper": "en-paper",
}

def list_builtin_templates():
    """Return the public built-in template catalog without touching user files."""
    return [dict(item, status="BUILTIN", source="package") for item in BUILTIN_CATALOG]

def builtin_template(name=None, *, language=None, genre=None):
    """Resolve a built-in template by id, profile, display name, or intent.

    Explicit names win. With no name, English selects the English paper profile,
    Chinese paper/thesis selects the Chinese paper profile, and other requests
    use the Chinese course-report default.
    """
    if name is not None:
        key = str(name).strip()
        key = _BUILTIN_ALIASES.get(key, key)
        matches = [x for x in BUILTIN_CATALOG if x["id"] == key or x["profile"] == key]
        if not matches:
            raise ValueError("找不到内置模板：" + str(name))
        return dict(matches[0], status="BUILTIN", source="package")
    lang = str(language or "").lower().replace("_", "-")
    g = str(genre or "").lower().replace("-", "_")
    if lang.startswith("en"):
        return builtin_template("en-paper")
    if g in {"paper", "thesis", "academic_paper", "academic"}:
        return builtin_template("cn-paper")
    return builtin_template("cn-report")

def builtin_profile(name=None, *, language=None, genre=None):
    return builtin_template(name, language=language, genre=genre)["profile"]

def home():
    return Path(os.environ.get("PAPERFIT_HOME", str(Path.home() / ".paperfit"))).expanduser().resolve()

def name_key(name):
    name = unicodedata.normalize("NFKC", name).strip()
    if not 1 <= len(name) <= 48 or not all(c.isalnum() or c in "-_" for c in name):
        raise ValueError("模板名称只允许中文、字母、数字、短横线和下划线（1–48 字）。")
    if re.fullmatch(r"(?i:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])", name):
        raise ValueError("请更换模板名称（系统保留名称）。")
    return name

def directory(root=None):
    return Path(root if root is not None else home()) / "templates"

def path_for(name, root=None):
    return directory(root) / (name_key(name) + ".json")

def atomic_json(path, value, *, replace=False):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists() and not replace:
        raise ValueError("模板或设置已存在，请使用新名称。")
    with staging(path.parent) as td:
        temp = Path(td) / "value.json"
        temp.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        if path.exists() and not replace:
            raise ValueError("模板已存在。")
        temp.replace(path)

def learn(reference, name, root=None, *, section_index=None):
    name = name_key(name)
    reference = Path(reference)
    if reference.suffix.lower() != ".docx":
        raise ValueError("请提供可信的 .docx 格式参考 Word。")
    profile = style_extraction.extract(reference, section_index)
    # Validate the profile is usable by the current formatter before saving.
    _, _, notes = style_extraction.prepare(profile, page_mode="reference")
    item = {
        "schema": SCHEMA,
        "name": name,
        "reference_scope": "one selected single-column section; typography and page geometry only",
        "profile": profile,
        "review_notes": notes,
        "status": "EXTRACTED_REVIEW_REQUIRED",
    }
    atomic_json(path_for(name, root), item)
    return item

def get(name, root=None):
    path = path_for(name, root)
    if not path.is_file():
        raise ValueError("找不到模板：" + name_key(name))
    item = json.loads(path.read_text(encoding="utf-8"))
    if item.get("schema") not in (SCHEMA, PLAN_SCHEMA) or item.get("name") != name_key(name):
        raise ValueError("模板数据不匹配或版本不支持。")
    style_extraction.prepare(item["profile"], page_mode="reference")
    if item.get("schema") == PLAN_SCHEMA:
        from . import thesis_plan
        plan=thesis_plan.validate(item.get("thesis_plan"))
        if plan["source_sha256"]!=item["profile"].get("source_sha256"):
            raise ValueError("论文组装配置与正文模板来源不一致。")
    elif "thesis_plan" in item:
        raise ValueError("论文组装配置需要新版模板 schema。")
    return item

def list_catalog(root=None):
    """Return built-ins and project templates for Agent-facing discovery."""
    return list_builtin_templates() + list_templates(root)

def list_templates(root=None):
    folder = directory(root)
    if not folder.exists():
        return []
    return [
        {"name": item["name"], "status": item["status"],
         "observed_roles": sorted(k for k,v in item["profile"]["roles"].items() if v["origin"] == "observed")}
        for item in (get(p.stem, root) for p in sorted(folder.glob("*.json")))
    ]

def default_path(root=None):
    return Path(root if root is not None else home()) / "settings.json"

def default_name(root=None):
    p = default_path(root)
    if not p.exists():
        return None
    value = json.loads(p.read_text(encoding="utf-8")).get("default_template")
    if value is not None:
        get(value, root)
    return value

def set_default(name, root=None):
    item = get(name, root)
    p = default_path(root)
    value = json.loads(p.read_text(encoding="utf-8")) if p.exists() else {}
    value["default_template"] = item["name"]
    atomic_json(p, value, replace=True)
    return item["name"]
