"""Copies a chat's file before the AI edits it, and puts such a copy back (Windows COM only)."""

from __future__ import annotations

import shutil
import uuid
from pathlib import Path
from typing import Any

from . import config
from .com_worker import run_com
from .office import excel, powerpoint, word
from .office_js_bridge import host_for_tool
from .scope import _DOC_ARG, CROSS_APP_READS, same_document
from .tool_registry import TOOL_SCHEMAS

KEEP_PER_CHAT = 10
_FIND = {
    "word": word._get_word_and_doc,
    "powerpoint": powerpoint._get_ppt_and_pres,
    "excel": excel._get_excel_and_wb,
}
_EXT = {"word": ".docx", "powerpoint": ".pptx", "excel": ".xlsx"}
_READS = CROSS_APP_READS | {"word_get_ooxml", "ppt_verify_slides"}
_READ_ACTIONS = {"list", "get", "read"}
_DEFAULT_ACTION = {
    s["function"]["name"]: s["function"]["parameters"].get("properties", {}).get("action", {}).get("default")
    for s in TOOL_SCHEMAS
}


def folder(session_id: str) -> Path:
    return config.DATA_DIR / "backups" / session_id


def edits_document(name: str, args: dict[str, Any], host: str, doc: dict[str, Any]) -> bool:
    """Whether this call may change the chat's own file."""
    if host_for_tool(name, args) != host or name in _READS or name.endswith("_open_or_new"):
        return False
    if (args.get("action") or _DEFAULT_ACTION.get(name)) in _READ_ACTIONS:
        return False
    target = args.get("document" if name == "office_exec_com" else _DOC_ARG[host]) or ""
    return str(target).strip().lower() in {doc["name"].lower(), (doc["path"] or doc["name"]).lower()}


def _save_copy_sync(host: str, identity: str, dest_without_ext: str) -> str:
    _, doc = _FIND[host](identity)
    ext = Path(str(doc.Name)).suffix if doc.Path else ""
    dest = dest_without_ext + (ext or _EXT[host])
    if host == "word":  # Document.SaveCopyAs does not work in Word 2019
        import pythoncom

        doc._oleobj_.QueryInterface(pythoncom.IID_IPersistFile).Save(dest, False)
    else:
        doc.SaveCopyAs(dest)
    return dest


def _target_sync(host: str, identity: str) -> str | None:
    """Path of the file on this computer, or None if it cannot be replaced (unsaved, cloud, read-only)."""
    _, doc = _FIND[host](identity)
    path = str(doc.FullName) if doc.Path else ""
    return path if path and not doc.ReadOnly and Path(path).is_file() else None


def _close_sync(host: str, identity: str) -> None:
    _, doc = _FIND[host](identity)
    if host == "powerpoint":
        doc.Saved = True
        doc.Close()
    else:
        doc.Close(0)


def _app(host: str) -> Any:
    from .office.common import get_or_launch_app

    return get_or_launch_app({"word": "Word", "powerpoint": "PowerPoint", "excel": "Excel"}[host] + ".Application")[0]


def _open_sync(host: str, path: str) -> None:
    app = _app(host)
    {"word": lambda: app.Documents, "powerpoint": lambda: app.Presentations, "excel": lambda: app.Workbooks}[
        host
    ]().Open(path)


def _open_as_new_sync(host: str, path: str) -> str:
    app = _app(host)
    if host == "word":
        doc = app.Documents.Add(Template=path)
    elif host == "powerpoint":
        doc = app.Presentations.Open(path, Untitled=True)
    else:
        doc = app.Workbooks.Add(path)
    return str(doc.Name)


def snapshot(session_id: str, host: str, doc: dict[str, Any], keep: str = "") -> dict[str, str]:
    """Copy the file as it is now, unsaved changes included. The open file is left alone."""
    where = folder(session_id)
    where.mkdir(parents=True, exist_ok=True)
    backup_id = uuid.uuid4().hex[:12]
    dest = Path(run_com(_save_copy_sync, host, doc["path"] or doc["name"], str(where / backup_id)))
    old = sorted((p for p in where.iterdir() if p.name != keep), key=lambda p: p.stat().st_mtime, reverse=True)
    for p in old[KEEP_PER_CHAT:]:
        p.unlink(missing_ok=True)
    return {"id": backup_id, "file": dest.name, "name": doc["name"], "path": doc["path"]}


def restore(session_id: str, host: str, doc: dict[str, Any], backup: dict[str, str]) -> dict[str, Any]:
    """Put a copy back in place of the file. If that is not possible, or the chat has since moved to
    another file, open the copy in a new window and change nothing."""
    source = folder(session_id) / backup["file"]
    if not source.is_file():
        raise FileNotFoundError("這份備份已經不在了")
    identity = doc["path"] or doc["name"]
    target = run_com(_target_sync, host, identity)
    if target is None or not same_document(backup, doc):
        return {"in_place": False, "name": run_com(_open_as_new_sync, host, str(source))}

    # Each step is its own COM call: a busy Office makes the worker retry a whole call.
    before = snapshot(session_id, host, doc, keep=source.name)
    current = folder(session_id) / before["file"]
    run_com(_close_sync, host, identity)
    try:
        shutil.copyfile(source, target)
    except OSError as exc:
        try:
            shutil.copyfile(current, target)
            run_com(_open_sync, host, target)
        except OSError:  # still locked: show the user's latest content in a new window
            run_com(_open_as_new_sync, host, str(current))
        raise RuntimeError(f"無法寫入檔案，沒有復原：{exc.strerror or exc}") from exc
    run_com(_open_sync, host, target)
    return {"in_place": True, "name": Path(target).name, "before": before}


def mark_restored(session: dict[str, Any], backup_id: str, before: dict[str, str]) -> None:
    """Record a restore, or the undo of one, so that both the user and the model see it."""
    messages, undo = session["messages"], session.pop("undo_restore", None)
    if undo and undo["id"] == backup_id:
        changed = undo["messages"]
        for i in changed:
            messages[i].pop("reverted", None)
    else:
        start = next(i for i, m in enumerate(messages) if (m.get("backup") or {}).get("id") == backup_id)
        changed = [i for i in range(start, len(messages)) if messages[i]["role"] == "assistant" and not messages[i].get("reverted")]
        for i in changed:
            messages[i]["reverted"] = True
        session["undo_restore"] = {**before, "messages": changed}
    summary = session.get("summary")
    if summary and changed and min(changed) < summary["upto"]:
        del session["summary"]  # it describes edits as they were; it is rebuilt when needed


def forget_missing(session: dict[str, Any]) -> None:
    for m in session["messages"]:
        if m.get("backup") and not (folder(session["id"]) / m["backup"]["file"]).is_file():
            del m["backup"]


def delete_all(session_id: str) -> None:
    shutil.rmtree(folder(session_id), ignore_errors=True)
