from __future__ import annotations

import json
import re
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from . import config
from .config import BUNDLED_SKILLS_DIR, SESSIONS_DIR, SKILLS_DIR, ensure_dirs

_SAFE_NAME_RE = re.compile(r"[^a-zA-Z0-9_\-\u4e00-\u9fff]+")


def _now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def _session_path(session_id: str) -> Path:
    if not re.fullmatch(r"[a-zA-Z0-9_-]{1,64}", session_id):
        raise ValueError(f"Invalid session id: {session_id}")
    return SESSIONS_DIR / f"{session_id}.json"


def list_sessions() -> list[dict[str, Any]]:
    ensure_dirs()
    items: list[dict[str, Any]] = []
    for p in SESSIONS_DIR.glob("*.json"):
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
            items.append(
                {
                    "id": data["id"],
                    "name": data.get("name", "New Chat"),
                    "created_at": data.get("created_at", ""),
                    "updated_at": data.get("updated_at", ""),
                    "host": data.get("host"),
                    "doc": data.get("doc"),
                    "message_count": len(data.get("messages", [])),
                    "stats": data.get("stats", {"input_tokens": 0, "output_tokens": 0}),
                }
            )
        except Exception:
            continue
    items.sort(key=lambda x: x.get("updated_at", ""), reverse=True)
    return items


def create_session(
    name: str | None = None, host: str | None = None, doc: dict[str, Any] | None = None
) -> dict[str, Any]:
    ensure_dirs()
    now = _now_iso()
    session_id = uuid.uuid4().hex[:12]
    session: dict[str, Any] = {
        "id": session_id,
        "name": (name or "New Chat").strip() or "New Chat",
        "created_at": now,
        "updated_at": now,
        "host": host,
        "doc": doc,
        "messages": [],
        "stats": {"input_tokens": 0, "output_tokens": 0},
    }
    save_session(session)
    return session


def get_session(session_id: str) -> dict[str, Any]:
    ensure_dirs()
    path = _session_path(session_id)
    if not path.exists():
        raise FileNotFoundError(f"Session not found: {session_id}")
    return json.loads(path.read_text(encoding="utf-8"))


def save_session(session: dict[str, Any]) -> dict[str, Any]:
    ensure_dirs()
    session["updated_at"] = _now_iso()
    path = _session_path(session["id"])
    tmp = path.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(session, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)
    return session


def delete_session(session_id: str) -> bool:
    ensure_dirs()
    path = _session_path(session_id)
    if not path.exists():
        return False
    path.unlink()
    return True


def clear_session(session_id: str) -> dict[str, Any]:
    session = get_session(session_id)
    session["messages"] = []
    session.pop("summary", None)
    session.pop("undo_restore", None)
    session.pop("allowed", None)
    session["stats"] = {"input_tokens": 0, "output_tokens": 0}
    return save_session(session)


def export_session(session: dict[str, Any]) -> str:
    """Write a chat as Markdown to workspace/ and return its path."""
    file = (session.get("doc") or {}).get("name", "")
    lines = [f"# {session['name']}", "", f"檔案：{file or '（沒有）'}　匯出時間：{datetime.now():%Y-%m-%d %H:%M}", ""]
    for m in session["messages"]:
        lines += ["## " + ("我" if m["role"] == "user" else "AI") + ("（已復原）" if m.get("reverted") else ""), "", m.get("content") or "", ""]
        lines += [f"（圖片：{p}）" for p in m.get("images", []) if m["role"] == "user"]
        if tools := m.get("tool_calls"):
            lines += ["執行的步驟：", *(f"- {'失敗：' if t.get('is_error') else ''}{t['name']}" for t in tools), ""]
    stem = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', "-", session["name"]).strip(" .-")[:40] or "對話"
    path = config.WORKSPACE_DIR / f"對話_{stem}_{datetime.now():%Y%m%d-%H%M%S}.md"
    path.write_text("\n".join(lines), encoding="utf-8")
    return f"workspace/{path.name}"


def _sanitize_skill_name(name: str) -> str:
    raw = name.strip()
    if raw.lower().endswith(".md"):
        raw = raw[:-3]
    cleaned = _SAFE_NAME_RE.sub("-", raw).strip("-_")
    if not cleaned:
        raise ValueError(f"Invalid skill name: {name}")
    return cleaned[:80]


def _resolve_skill_file(name: str) -> Path:
    ensure_dirs()
    safe = _sanitize_skill_name(name)
    direct = SKILLS_DIR / f"{safe}.md"
    if direct.exists():
        return direct
    nested = SKILLS_DIR / safe / "SKILL.md"
    if nested.exists():
        return nested
    return direct


def _parse_skill(content: str) -> dict[str, Any]:
    """A `description` in the front matter means: list only that, and read the rest when needed.
    Skills without one are always in force, as before."""
    match = re.match(r"\ufeff?---\s*\n(.*?)\n---\s*\n?(.*)", content, re.DOTALL)
    meta = dict(re.findall(r"^(\w+):\s*(.*?)\s*$", match[1], re.MULTILINE)) if match else {}
    body = match[2].strip() if match else content
    description = meta.get("description", "").strip("\"'")
    return {"description": description, "app": meta.get("app", ""), "body": body, "content": content,
            "preview": description or body[:160].replace("\n", " ").strip()}


def list_skills() -> list[dict[str, Any]]:
    """The user's skills, then the built-in ones they have not replaced with one of the same name."""
    ensure_dirs()
    seen: set[str] = set()
    skills: list[dict[str, Any]] = []

    for p in sorted(SKILLS_DIR.glob("*.md")):
        name = p.stem
        seen.add(name)
        content = p.read_text(encoding="utf-8", errors="replace")
        skills.append(
            {
                "name": name,
                "filename": p.name,
                "size": p.stat().st_size,
                "builtin": False,
                **_parse_skill(content),
            }
        )

    for sub in sorted(SKILLS_DIR.iterdir()):
        if not sub.is_dir():
            continue
        skill_md = sub / "SKILL.md"
        if skill_md.exists() and sub.name not in seen:
            content = skill_md.read_text(encoding="utf-8", errors="replace")
            seen.add(sub.name)
            skills.append(
                {
                    "name": sub.name,
                    "filename": f"{sub.name}/SKILL.md",
                    "size": skill_md.stat().st_size,
                    "builtin": False,
                    **_parse_skill(content),
                }
            )

    for p in sorted((BUNDLED_SKILLS_DIR / "builtin").glob("*.md")):
        if p.stem not in seen:
            content = p.read_text(encoding="utf-8")
            size = p.stat().st_size
            skills.append({"name": p.stem, "filename": p.name, "size": size, "builtin": True, **_parse_skill(content)})
    return skills


def read_skill(name: str) -> dict[str, Any]:
    path = _resolve_skill_file(name)
    if not path.exists():
        raise FileNotFoundError(f"Skill not found: {name}")
    content = path.read_text(encoding="utf-8", errors="replace")
    return {
        "name": _sanitize_skill_name(name),
        "filename": str(path.relative_to(SKILLS_DIR)).replace("\\", "/"),
        "content": content,
    }


def save_skill(name: str, content: str) -> dict[str, Any]:
    ensure_dirs()
    safe = _sanitize_skill_name(name)
    path = _resolve_skill_file(safe)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")
    return {
        "name": safe,
        "filename": str(path.relative_to(SKILLS_DIR)).replace("\\", "/"),
        "size": path.stat().st_size,
        "content": content,
    }


def delete_skill(name: str) -> bool:
    path = _resolve_skill_file(name)
    if not path.exists():
        return False
    path.unlink()
    if path.name == "SKILL.md" and path.parent != SKILLS_DIR:
        try:
            if not any(path.parent.iterdir()):
                path.parent.rmdir()
        except OSError:
            pass
    return True
