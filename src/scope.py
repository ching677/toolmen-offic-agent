"""Ties a chat to one Office app and one open file, so a sidebar cannot edit another one."""

from __future__ import annotations

import asyncio
from pathlib import PurePosixPath
from typing import Any
from urllib.parse import unquote

from . import assistant_tools, deck
from .com_worker import run_com
from .config import AppConfig
from .driver import effective_driver
from .office.common import get_active_app
from .office_js_bridge import host_for_tool
from .tool_registry import available_tools

HOST_LABELS = {"word": "Word", "powerpoint": "PowerPoint", "excel": "Excel"}
_COM = {
    "word": ("Word.Application", "Documents", "ActiveDocument"),
    "powerpoint": ("PowerPoint.Application", "Presentations", "ActivePresentation"),
    "excel": ("Excel.Application", "Workbooks", "ActiveWorkbook"),
}
_DOC_ARG = {"word": "doc_name", "powerpoint": "pres_name", "excel": "workbook_name"}

# A chat may read the other apps ("turn my Word file into slides"), and change them only when the user allows it.
CROSS_APP_READS = {
    "word_get_info",
    "word_get_document_text",
    "word_get_document_structure",
    "word_check_document",
    "word_screenshot",
    "ppt_get_info",
    "ppt_list_slide_shapes",
    "ppt_read_slide",
    "ppt_screenshot",
    "ppt_read_template",
    "excel_get_info",
    "excel_get_cell_ranges",
    "excel_get_range_as_csv",
    "excel_search_data",
    "excel_screenshot",
}


def _norm(path: str) -> str:
    path = unquote(path or "").replace("\\", "/").lower()
    return path.removeprefix("file:///")


def same_document(a: dict[str, Any] | None, b: dict[str, Any] | None) -> bool:
    if not a or not b:
        return a == b
    return _norm(a["path"] or a["name"]) == _norm(b["path"] or b["name"])


def match_document(
    docs: list[dict[str, str]], active: dict[str, str] | None, url: str
) -> dict[str, str] | None:
    """Pick the open file a sidebar belongs to from the URL Office.js reports for it."""
    target = _norm(url)
    if target:
        for doc in docs:
            if _norm(doc["path"]) == target:
                return doc
        # OneDrive files can be a web address on one side and a local path on the other.
        name = PurePosixPath(target).name
        same_name = [d for d in docs if d["name"].lower() == name]
        if len(same_name) == 1:
            return same_name[0]
    # Never saved, or just saved under a new name. The user is typing in this window's sidebar,
    # so its file is the active one.
    return active


def _resolve_sync(host: str, url: str) -> dict[str, str] | None:
    prog_id, collection, active_attr = _COM[host]
    app = get_active_app(prog_id)
    if app is None:
        return None

    def describe(doc: Any) -> dict[str, str]:
        return {"name": str(doc.Name), "path": str(doc.FullName) if doc.Path else ""}

    items = getattr(app, collection)
    docs = [describe(items(i)) for i in range(1, items.Count + 1)]
    if not docs:
        return None
    try:
        active = describe(getattr(app, active_attr))
    except Exception:  # e.g. PowerPoint has no active window
        active = docs[0] if len(docs) == 1 else None
    return match_document(docs, active, url)


async def resolve_document(cfg: AppConfig, host: str, url: str) -> dict[str, str] | None:
    if host not in HOST_LABELS:
        raise ValueError(f"Unknown Office app: {host}")
    if effective_driver(cfg) == "com":
        return await asyncio.to_thread(run_com, _resolve_sync, host, url, timeout=15.0)
    name = PurePosixPath(unquote(url or "").replace("\\", "/")).name
    return {"name": name, "path": url} if url else None


def tools_for_host(host: str | None, cfg: AppConfig) -> list[dict[str, Any]]:
    tools = [*available_tools(cfg), *assistant_tools.schemas(cfg)]
    if host == "powerpoint" or (host and cfg.cross_app_edit):
        if effective_driver(cfg) == "com":
            tools = [*tools, deck.SCHEMA]
    if host:  # it writes files anywhere the agent says; a sidebar works in its own open file
        tools = [s for s in tools if s["function"]["name"] != "ppt_create_deck"]
    if not host or cfg.cross_app_edit:
        return tools
    return [
        s
        for s in tools
        if host_for_tool(s["function"]["name"]) in (None, host)
        or s["function"]["name"] in CROSS_APP_READS
    ]


def bind_tool_call(
    name: str, args: dict[str, Any], host: str | None, doc: dict[str, Any] | None, cross_app: bool = False
) -> dict[str, Any]:
    """Return the arguments to run with, or raise if this chat may not run the tool."""
    if not host:
        return args
    target = host_for_tool(name, args)
    if target is not None and target != host:
        if name in CROSS_APP_READS:
            return args
        if cross_app:
            key = "document" if name == "office_exec_com" else _DOC_ARG[target]
            if name.endswith("_open_or_new") or str(args.get(key) or "").strip():
                return args
            raise ValueError(f"Pass `{key}`: say which open {HOST_LABELS[target]} file to work on. Nothing was changed.")
        label = HOST_LABELS[host]
        raise PermissionError(
            f"This chat belongs to {label} and cannot change {HOST_LABELS[target]}. "
            f"Do the task in {label}, or tell the user to open the sidebar in {HOST_LABELS[target]}."
        )
    if target == host and doc:
        identity = doc["path"] or doc["name"]
        if name == "office_exec_com":
            return {**args, "document": identity}
        if not name.endswith("_open_or_new") and not args.get(_DOC_ARG[host]):
            return {**args, _DOC_ARG[host]: identity}
    return args


def other_file(name: str, args: dict[str, Any], host: str | None) -> tuple[str, dict[str, str]] | None:
    """(app, file) when a bound call works on a file of another app than the chat's."""
    target = host_for_tool(name, args)
    if not host or target in (None, host):
        return None
    identity = str(args.get("document" if name == "office_exec_com" else _DOC_ARG[target]) or "").strip()
    file = PurePosixPath(identity.replace("\\", "/")).name
    return target, {"name": file, "path": identity if file != identity else ""}


def describe_scope(host: str, doc: dict[str, Any] | None, cross_app: bool = False) -> str:
    label = HOST_LABELS[host]
    name = f"`{doc['name']}`" if doc else "the open file"
    return (
        f"## This Chat's Target\nThe user is chatting from the **{label}** sidebar of {name}.\n"
        f"- Requests such as \"this file\", \"here\" or \"write it in\" always mean {name} in {label}.\n"
        f"- `{_DOC_ARG[host]}` already defaults to {name}. Pass it only when the user explicitly names "
        f"another open {label} file, or for a file you just created with the open_or_new tool.\n"
        + (
            "- The user also lets you change files in the other Office apps, but only when the request is about them. "
            f"Name the file every time: {', '.join(f'`{_DOC_ARG[h]}` for {HOST_LABELS[h]}' for h in HOST_LABELS if h != host)}. "
            "Never guess which file is meant; ask if several fit."
            if cross_app
            else "- Other Office apps are read-only here. Read them only when the user refers to them."
        )
    )


def scope_status(
    status: dict[str, Any], host: str, doc: dict[str, Any] | None, cross_app: bool = False
) -> dict[str, Any]:
    """Keep only what concerns this chat, so another app's open file does not look like the target."""
    own = status.get(host, {})
    own_doc = {
        "name": own.get("active_document") or own.get("active_presentation") or own.get("active_workbook") or "",
        "path": own.get("path", ""),
    }
    out: dict[str, Any] = {host: own if doc is None or same_document(own_doc, doc) else {"file": doc}}
    others = {
        h: s.get("active_document") or s.get("active_presentation") or s.get("active_workbook")
        for h, s in status.items()
        if h in HOST_LABELS and h != host
    }
    out["other_open_files" if cross_app else "other_open_files_read_only"] = {h: n for h, n in others.items() if n}
    return out
