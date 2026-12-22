from __future__ import annotations

import base64
import datetime as dt
import os
import re
import sys
import uuid
from pathlib import Path
from typing import Any

import pymupdf as fitz

if sys.platform == "win32":
    try:
        import pywintypes
        import win32com.client
    except ImportError:
        pywintypes = None  # type: ignore[assignment]
        win32com = None  # type: ignore[assignment]
else:
    pywintypes = None  # type: ignore[assignment]
    win32com = None  # type: ignore[assignment]

from ..com_worker import run_com
from ..config import SCREENSHOTS_DIR, ensure_dirs

_HEX_RE = re.compile(r"^#?([0-9a-fA-F]{6}|[0-9a-fA-F]{3})$")


def hex_to_bgr(hex_color: str) -> int:
    s = hex_color.strip()
    m = _HEX_RE.match(s)
    if not m:
        raise ValueError(f"Invalid hex color: {hex_color}")
    h = m.group(1)
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    r = int(h[0:2], 16)
    g = int(h[2:4], 16)
    b = int(h[4:6], 16)
    return r + (g << 8) + (b << 16)


def bgr_to_hex(bgr: int) -> str:
    val = int(bgr) & 0xFFFFFF
    r = val & 0xFF
    g = (val >> 8) & 0xFF
    b = (val >> 16) & 0xFF
    return f"#{r:02X}{g:02X}{b:02X}"


def serialize_com_value(val: Any) -> Any:
    if val is None or isinstance(val, (bool, int, float, str)):
        return val
    if isinstance(val, (dt.datetime, dt.date, dt.time)):
        return val.isoformat()
    if pywintypes is not None and isinstance(val, pywintypes.TimeType):
        return dt.datetime(
            val.year, val.month, val.day, val.hour, val.minute, val.second
        ).isoformat()
    if isinstance(val, (tuple, list)):
        return [serialize_com_value(v) for v in val]
    if isinstance(val, dict):
        return {str(k): serialize_com_value(v) for k, v in val.items()}
    return str(val)


def get_active_app(prog_id: str) -> Any | None:
    if win32com is None or pywintypes is None:
        return None
    try:
        return win32com.client.GetActiveObject(prog_id)
    except pywintypes.com_error:
        return None


def get_or_launch_app(prog_id: str) -> tuple[Any, bool]:
    if win32com is None:
        raise RuntimeError(
            "Windows COM is only available on Windows; use driver_mode='officejs' on macOS."
        )
    app = get_active_app(prog_id)
    if app is not None:
        return app, False
    app = win32com.client.DispatchEx(prog_id)
    app.Visible = True
    return app, True


def save_base64_screenshot(
    b64_data: str,
    prefix: str = "shot",
    ext: str = "png",
) -> dict[str, Any]:
    ensure_dirs()
    clean_b64 = b64_data.split(",", 1)[-1].strip()
    raw = base64.b64decode(clean_b64)
    safe_ext = ext.lstrip(".").lower() or "png"
    filename = f"{prefix}_{uuid.uuid4().hex[:8]}.{safe_ext}"
    out_path = SCREENSHOTS_DIR / filename
    out_path.write_bytes(raw)
    return {
        "path": str(out_path),
        "url": f"/screenshots/{filename}",
        "base64": clean_b64,
        "mime_type": f"image/{'jpeg' if safe_ext in ('jpg', 'jpeg') else safe_ext}",
    }


def parse_page_ranges(spec: str | None, total_pages: int) -> list[int]:
    if not spec or not spec.strip():
        return list(range(1, total_pages + 1))
    pages: set[int] = set()
    for part in spec.split(","):
        p = part.strip()
        if not p:
            continue
        if "-" in p:
            a_str, b_str = p.split("-", 1)
            a = int(a_str.strip())
            b = int(b_str.strip())
            if a > b:
                a, b = b, a
            for n in range(max(1, a), min(total_pages, b) + 1):
                pages.add(n)
        else:
            n = int(p)
            if 1 <= n <= total_pages:
                pages.add(n)
    return sorted(pages)


def render_pdf_pages_to_pngs(
    pdf_path: str | Path,
    pages: str | list[int] | None = None,
    dpi: int = 150,
    out_dir: Path | None = None,
    prefix: str = "shot",
    include_base64: bool = True,
) -> dict[str, Any]:
    ensure_dirs()
    target_dir = out_dir or SCREENSHOTS_DIR
    target_dir.mkdir(parents=True, exist_ok=True)
    abs_pdf = os.path.abspath(str(pdf_path))

    doc = fitz.open(abs_pdf)
    try:
        total_pages = doc.page_count
        if isinstance(pages, list):
            selected = sorted({int(p) for p in pages if 1 <= int(p) <= total_pages})
        else:
            selected = parse_page_ranges(pages, total_pages)
        if not selected:
            raise ValueError(f"No valid pages selected (total pages: {total_pages})")

        zoom = max(0.5, min(4.0, dpi / 72.0))
        matrix = fitz.Matrix(zoom, zoom)
        results: list[dict[str, Any]] = []
        run_tag = uuid.uuid4().hex[:8]
        for page_num in selected:
            page = doc.load_page(page_num - 1)
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            if out_dir is not None:
                filename = f"page-{page_num}.png"
            else:
                filename = f"{prefix}_{run_tag}_p{page_num}.png"
            out_path = target_dir / filename
            pix.save(str(out_path))
            item: dict[str, Any] = {
                "page": page_num,
                "path": str(out_path),
                "width": pix.width,
                "height": pix.height,
            }
            if target_dir.resolve() == SCREENSHOTS_DIR.resolve():
                item["url"] = f"/screenshots/{filename}"
            if include_base64:
                item["base64"] = base64.b64encode(out_path.read_bytes()).decode("ascii")
                item["mime_type"] = "image/png"
            results.append(item)
        return {"total_pages": total_pages, "images": results}
    finally:
        doc.close()


def _probe_office_status_sync() -> dict[str, Any]:
    status: dict[str, Any] = {
        "word": {"running": False},
        "powerpoint": {"running": False},
        "excel": {"running": False},
    }

    # Word
    word = get_active_app("Word.Application")
    if word is not None:
        info: dict[str, Any] = {"running": True}
        try:
            if word.Documents.Count > 0:
                doc = word.ActiveDocument
                info["active_document"] = doc.Name
                info["path"] = getattr(doc, "FullName", "")
                info["open_count"] = word.Documents.Count
                try:
                    info["track_changes"] = bool(doc.TrackRevisions)
                except Exception:
                    info["track_changes"] = None
                try:
                    info["page_count"] = int(doc.ComputeStatistics(2))
                except Exception:
                    info["page_count"] = None
                try:
                    sel = word.Selection  # a cursor also has Text: the character after it
                    chosen = 2 <= int(sel.Type) <= 6 and sel.End > sel.Start
                    info["selection"] = str(sel.Text or "").replace("\r", " ").strip()[:200] if chosen else ""
                except Exception:
                    info["selection"] = ""
            else:
                info["open_count"] = 0
        except Exception as exc:
            info["error"] = str(exc)
        status["word"] = info

    # PowerPoint
    ppt = get_active_app("PowerPoint.Application")
    if ppt is not None:
        info = {"running": True}
        try:
            if ppt.Presentations.Count > 0:
                pres = ppt.ActivePresentation
                info["active_presentation"] = pres.Name
                info["path"] = getattr(pres, "FullName", "")
                info["open_count"] = ppt.Presentations.Count
                info["slide_count"] = int(pres.Slides.Count)
                try:
                    win = ppt.ActiveWindow
                    sel = win.Selection
                    if sel.Type == 2:  # ppSelectionSlides
                        info["selected_slides"] = [
                            int(s.SlideIndex) - 1 for s in sel.SlideRange
                        ]
                    elif win.View and win.View.Slide:
                        info["selected_slides"] = [int(win.View.Slide.SlideIndex) - 1]
                except Exception:
                    info["selected_slides"] = []
                try:
                    sel = ppt.ActiveWindow.Selection
                    if sel.Type == 3:  # ppSelectionText; a cursor has no text
                        info["selection"] = str(sel.TextRange.Text or "").replace("\r", " ").strip()[:200]
                    elif sel.Type == 2:  # ppSelectionShapes: whole text boxes
                        texts = [str(s.TextFrame.TextRange.Text) for s in sel.ShapeRange if s.HasTextFrame]
                        info["selection"] = " ".join(texts).replace("\r", " ").strip()[:200]
                except Exception:
                    info["selection"] = ""
            else:
                info["open_count"] = 0
        except Exception as exc:
            info["error"] = str(exc)
        status["powerpoint"] = info

    # Excel
    xl = get_active_app("Excel.Application")
    if xl is not None:
        info = {"running": True}
        try:
            if xl.Workbooks.Count > 0:
                wb = xl.ActiveWorkbook
                ws = wb.ActiveSheet
                info["active_workbook"] = wb.Name
                info["path"] = getattr(wb, "FullName", "")
                info["open_count"] = xl.Workbooks.Count
                info["active_sheet"] = ws.Name
                info["sheet_count"] = int(wb.Worksheets.Count)
                try:
                    info["selection"] = str(xl.Selection.Address).replace("$", "")
                except Exception:
                    info["selection"] = ""
            else:
                info["open_count"] = 0
        except Exception as exc:
            info["error"] = str(exc)
        status["excel"] = info

    return status


def get_live_office_status() -> dict[str, Any]:
    return run_com(_probe_office_status_sync, timeout=15.0)
