from __future__ import annotations

import csv
import datetime as dt
import html
import io
import re
from pathlib import Path
from typing import Any
from urllib.parse import unquote

import docx
import httpx
import openpyxl
from pptx import Presentation

from .com_worker import run_com
from .config import (
    UPLOADS_DIR,
    WORKSPACE_DIR,
    AppConfig,
    ensure_dirs,
    load_config,
    safe_resolve_path,
)
from .office.common import get_active_app, serialize_com_value

_SCRIPT_STYLE_RE = re.compile(r"<(script|style|noscript)[^>]*>.*?</\1>", re.IGNORECASE | re.DOTALL)
_TAG_RE = re.compile(r"<[^>]+>")
_WS_RE = re.compile(r"\n{3,}")
_DDG_LINK_RE = re.compile(
    r'<a[^>]+class="[^"]*result__a[^"]*"[^>]+href="([^"]+)"[^>]*>(.*?)</a>',
    re.IGNORECASE | re.DOTALL,
)
_DDG_SNIPPET_RE = re.compile(
    r'<a[^>]+class="[^"]*result__snippet[^"]*"[^>]*>(.*?)</a>',
    re.IGNORECASE | re.DOTALL,
)


def _strip_html(raw: str) -> str:
    cleaned = _SCRIPT_STYLE_RE.sub(" ", raw)
    cleaned = re.sub(r"<(br|p|div|li|tr|h[1-6])[^>]*>", "\n", cleaned, flags=re.IGNORECASE)
    cleaned = _TAG_RE.sub(" ", cleaned)
    cleaned = html.unescape(cleaned)
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in cleaned.splitlines()]
    text = "\n".join(ln for ln in lines if ln)
    return _WS_RE.sub("\n\n", text).strip()


def list_files(folder: str = "all") -> dict[str, Any]:
    ensure_dirs()
    f = folder.strip().lower()
    targets: list[tuple[str, Path]] = []
    if f in ("all", "uploads"):
        targets.append(("uploads", UPLOADS_DIR))
    if f in ("all", "workspace"):
        targets.append(("workspace", WORKSPACE_DIR))

    files: list[dict[str, Any]] = []
    for label, root in targets:
        for p in sorted(root.rglob("*")):
            if not p.is_file():
                continue
            st = p.stat()
            rel = str(p.relative_to(root)).replace("\\", "/")
            files.append(
                {
                    "folder": label,
                    "name": p.name,
                    "path": f"{label}/{rel}",
                    "size": st.st_size,
                    "modified_at": dt.datetime.fromtimestamp(st.st_mtime).isoformat(timespec="seconds"),
                }
            )
    return {"count": len(files), "files": files}


def read_text_file(
    path: str,
    start_line: int = 1,
    end_line: int = 200,
) -> dict[str, Any]:
    target = safe_resolve_path(path, must_exist=True)
    text = target.read_text(encoding="utf-8", errors="replace")
    lines = text.splitlines()
    s = max(1, int(start_line))
    e = min(len(lines), int(end_line))
    slice_text = "\n".join(lines[s - 1 : e])
    return {
        "path": str(target.name),
        "total_lines": len(lines),
        "range": [s, e],
        "content": slice_text,
    }


def write_text_file(path: str, content: str) -> dict[str, Any]:
    target = safe_resolve_path(path, base_dirs=(WORKSPACE_DIR,), for_write=True)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(content, encoding="utf-8")
    return {
        "path": f"workspace/{target.relative_to(WORKSPACE_DIR).as_posix()}",
        "bytes_written": len(content.encode("utf-8")),
    }


def docx_to_text(path: str) -> dict[str, Any]:
    target = safe_resolve_path(path, must_exist=True)
    doc = docx.Document(str(target))
    parts: list[str] = []
    for p in doc.paragraphs:
        if p.text.strip():
            parts.append(p.text)
    for ti, tbl in enumerate(doc.tables):
        parts.append(f"\n[Table {ti}]")
        for row in tbl.rows:
            parts.append(" | ".join(c.text.replace("\n", " ").strip() for c in row.cells))
    full = "\n".join(parts)
    out = WORKSPACE_DIR / f"{target.stem}_docx.txt"
    out.write_text(full, encoding="utf-8")
    return {
        "file": target.name,
        "output_file": f"workspace/{out.name}",
        "chars": len(full),
        "preview": full[:12000],
    }


def pptx_to_text(path: str) -> dict[str, Any]:
    target = safe_resolve_path(path, must_exist=True)
    prs = Presentation(str(target))
    parts: list[str] = []
    for si, slide in enumerate(prs.slides, start=1):
        parts.append(f"## Slide {si}")
        for sh in slide.shapes:
            if sh.has_text_frame:
                txt = sh.text_frame.text.strip()
                if txt:
                    parts.append(txt)
            if sh.has_table:
                for row in sh.table.rows:
                    parts.append(" | ".join(c.text.replace("\n", " ").strip() for c in row.cells))
    full = "\n\n".join(parts)
    out = WORKSPACE_DIR / f"{target.stem}_pptx.md"
    out.write_text(full, encoding="utf-8")
    return {
        "file": target.name,
        "slides": len(prs.slides),
        "output_file": f"workspace/{out.name}",
        "chars": len(full),
        "preview": full[:12000],
    }


def xlsx_to_csv(path: str, sheet: str | None = None) -> dict[str, Any]:
    target = safe_resolve_path(path, must_exist=True)
    wb = openpyxl.load_workbook(str(target), data_only=True, read_only=True)
    try:
        sheet_names = list(wb.sheetnames)
        ws = wb[sheet] if sheet and sheet in wb.sheetnames else wb.active
        buf = io.StringIO()
        writer = csv.writer(buf, lineterminator="\n")
        row_count = 0
        for row in ws.iter_rows(values_only=True):
            writer.writerow(["" if v is None else serialize_com_value(v) for v in row])
            row_count += 1
            if row_count >= 5000:
                break
        csv_text = buf.getvalue()
        out = WORKSPACE_DIR / f"{target.stem}_{ws.title}.csv"
        out.write_text(csv_text, encoding="utf-8-sig")
        return {
            "file": target.name,
            "sheet": ws.title,
            "sheets": sheet_names,
            "row_count": row_count,
            "output_file": f"workspace/{out.name}",
            "csv_preview": csv_text[:12000],
        }
    finally:
        wb.close()


def web_search(
    query: str,
    max_results: int = 5,
    config: AppConfig | None = None,
) -> dict[str, Any]:
    cfg = config or load_config()
    provider = cfg.web_search_provider
    limit = max(1, min(15, int(max_results)))
    results: list[dict[str, str]] = []

    with httpx.Client(timeout=20.0, follow_redirects=True) as client:
        if provider == "brave" and cfg.web_search_api_key:
            r = client.get(
                "https://api.search.brave.com/res/v1/web/search",
                params={"q": query, "count": limit},
                headers={"X-Subscription-Token": cfg.web_search_api_key},
            )
            r.raise_for_status()
            for item in r.json().get("web", {}).get("results", [])[:limit]:
                results.append(
                    {
                        "title": item.get("title", ""),
                        "url": item.get("url", ""),
                        "snippet": item.get("description", ""),
                    }
                )
        elif provider == "serper" and cfg.web_search_api_key:
            r = client.post(
                "https://google.serper.dev/search",
                json={"q": query, "num": limit},
                headers={"X-API-KEY": cfg.web_search_api_key},
            )
            r.raise_for_status()
            for item in r.json().get("organic", [])[:limit]:
                results.append(
                    {
                        "title": item.get("title", ""),
                        "url": item.get("link", ""),
                        "snippet": item.get("snippet", ""),
                    }
                )
        else:
            r = client.post(
                "https://html.duckduckgo.com/html/",
                data={"q": query},
                headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"},
            )
            r.raise_for_status()
            body = r.text
            links = _DDG_LINK_RE.findall(body)
            snippets = _DDG_SNIPPET_RE.findall(body)
            for idx, (href, title_html) in enumerate(links[:limit]):
                url = html.unescape(href)
                if "uddg=" in url:
                    m = re.search(r"uddg=([^&]+)", url)
                    if m:
                        url = unquote(m.group(1))
                snip = _strip_html(snippets[idx]) if idx < len(snippets) else ""
                results.append(
                    {
                        "title": _strip_html(title_html),
                        "url": url,
                        "snippet": snip,
                    }
                )

    return {"provider": provider, "query": query, "results": results}


def web_fetch(url: str, max_chars: int = 15000) -> dict[str, Any]:
    if not url.startswith(("http://", "https://")):
        raise ValueError("Only http:// and https:// URLs are allowed")
    with httpx.Client(timeout=20.0, follow_redirects=True) as client:
        r = client.get(url, headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"})
        r.raise_for_status()
        ctype = r.headers.get("content-type", "")
        text = _strip_html(r.text) if "html" in ctype.lower() else r.text
        limit = max(500, min(50000, int(max_chars)))
        return {
            "url": str(r.url),
            "status_code": r.status_code,
            "content_type": ctype,
            "truncated": len(text) > limit,
            "content": text[:limit],
        }


def office_exec_com(
    app_name: str,
    code: str,
    document: str | None = None,
    config: AppConfig | None = None,
) -> dict[str, Any]:
    cfg = config or load_config()
    if not cfg.allow_raw_com_exec:
        raise PermissionError(
            "office_exec_com is disabled by default for safety. "
            "Enable 'Allow raw COM execution' in Settings (or ALLOW_RAW_COM_EXEC=true in .env) to use it."
        )

    prog_map = {
        "word": "Word.Application",
        "powerpoint": "PowerPoint.Application",
        "excel": "Excel.Application",
    }
    key = app_name.strip().lower()
    if key not in prog_map:
        raise ValueError("app must be word, powerpoint, or excel")

    def _run() -> dict[str, Any]:
        app = get_active_app(prog_map[key])
        if app is None:
            raise RuntimeError(f"{key} is not currently running")
        active = None
        if document:
            items = {"word": "Documents", "powerpoint": "Presentations", "excel": "Workbooks"}[key]
            items = getattr(app, items)
            for i in range(1, items.Count + 1):
                if document.lower() in (items(i).FullName.lower(), items(i).Name.lower()):
                    active = items(i)
            if active is None:
                raise FileNotFoundError(f"File not open: {document}")
        elif key == "word" and app.Documents.Count > 0:
            active = app.ActiveDocument
        elif key == "powerpoint" and app.Presentations.Count > 0:
            active = app.ActivePresentation
        elif key == "excel" and app.Workbooks.Count > 0:
            active = app.ActiveWorkbook

        ns: dict[str, Any] = {"app": app, "active": active, "result": None}
        exec(code, {"__builtins__": __builtins__}, ns)
        return {"ok": True, "result": serialize_com_value(ns.get("result"))}

    return run_com(_run)
