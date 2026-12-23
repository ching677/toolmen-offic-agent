from __future__ import annotations

import os
import re
import tempfile
from pathlib import Path
from typing import Any

from ..com_worker import run_com
from ..config import safe_resolve_path
from .common import bgr_to_hex, get_active_app, get_or_launch_app, hex_to_bgr, pywintypes, render_pdf_pages_to_pngs

# Word COM explicit integer constants (never rely on win32com.client.constants)
WD_ALIGN = {
    "left": 0,
    "center": 1,
    "centered": 1,
    "right": 2,
    "justify": 3,
    "justified": 3,
}
WD_ALIGN_NAMES = {0: "left", 1: "center", 2: "right", 3: "justify", 4: "distribute"}

WD_EXPORT_FORMAT_PDF = 17
WD_STATISTIC_PAGES = 2
WD_FIND_CONTINUE = 1
WD_REPLACE_ONE = 1
WD_REPLACE_ALL = 2
WD_COLLAPSE_END = 0
WD_COLLAPSE_START = 1
WD_STYLE_TYPE_PARAGRAPH = 1
WD_LINE_STYLE_SINGLE = 1
WD_LINE_STYLE_NONE = 0
WD_BORDER_IDS = (-1, -2, -3, -4, -5, -6)  # top, left, bottom, right, innerH, innerV
WD_AUTO_FIT_WINDOW = 2
WD_OUTLINE_BODY = 10
WD_HEADER_FOOTER_PRIMARY = 1
WD_FIELD_PAGE = 33
WD_ORIENT_PORTRAIT = 0
WD_ORIENT_LANDSCAPE = 1
WD_UNDERLINE_SINGLE = 1
WD_UNDERLINE_NONE = 0
CM_TO_PT = 28.3465
_PAPER_SIZES_PT = {
    "a4": (595.3, 841.9),
    "letter": (612.0, 792.0),
    "b5": (498.9, 708.7),
}
WD_HIGHLIGHT = {
    "none": 0,
    "auto": 0,
    "yellow": 7,
    "green": 4,
    "cyan": 3,
    "pink": 5,
    "blue": 2,
    "red": 6,
    "gray": 16,
}

_BUILTIN_STYLE_IDS: dict[str, int] = {
    "normal": -1,
    "內文": -1,
    "正文": -1,
    "heading 1": -2,
    "heading1": -2,
    "標題 1": -2,
    "標題1": -2,
    "heading 2": -3,
    "heading2": -3,
    "標題 2": -3,
    "標題2": -3,
    "heading 3": -4,
    "heading3": -4,
    "標題 3": -4,
    "標題3": -4,
    "heading 4": -5,
    "heading4": -5,
    "title": -63,
    "標題": -63,
    "subtitle": -75,
    "副標題": -75,
    "quote": -181,
    "引文": -181,
    "list paragraph": -180,
    "清單段落": -180,
    "no spacing": -158,
}

_KEY_STYLE_NAMES = [
    "Normal",
    "Heading 1",
    "Heading 2",
    "Heading 3",
    "Title",
    "Subtitle",
    "Quote",
    "List Paragraph",
]


def _get_word_and_doc(doc_name: str | None = None) -> tuple[Any, Any]:
    app = get_active_app("Word.Application")
    if app is None:
        raise RuntimeError("Word is not running. Open a document in Word or call word_open_or_new first.")
    if app.Documents.Count == 0:
        raise RuntimeError("Word is running but no document is open. Call word_open_or_new first.")
    if doc_name:
        target = doc_name.strip().lower()
        for i in range(1, app.Documents.Count + 1):
            d = app.Documents(i)
            if d.Name.lower() == target or str(getattr(d, "FullName", "")).lower() == target:
                return app, d
        raise FileNotFoundError(f"Word document not open: {doc_name}")
    return app, app.ActiveDocument


def _clean_word_text(text: str) -> str:
    return (text or "").replace("\r\x07", "").replace("\x07", "").rstrip("\r\n")


def _safe_font_size(size_val: Any) -> float | None:
    try:
        v = float(size_val)
        return None if v >= 999999 or v <= 0 else round(v, 2)
    except (TypeError, ValueError):
        return None


def _safe_color_hex(color_val: Any) -> str | None:
    try:
        v = int(color_val)
        if v < 0 or v >= 9999999:
            return None
        return bgr_to_hex(v)
    except (TypeError, ValueError):
        return None


def _apply_font(
    font_obj: Any,
    font_zh: str | None = None,
    font_en: str | None = None,
    font_size: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color: str | None = None,
) -> None:
    if font_zh:
        font_obj.NameFarEast = font_zh
    if font_en:
        font_obj.NameAscii = font_en
        font_obj.NameOther = font_en
    if font_size is not None:
        font_obj.Size = float(font_size)
    if bold is not None:
        font_obj.Bold = bool(bold)
    if italic is not None:
        font_obj.Italic = bool(italic)
    if color:
        font_obj.Color = hex_to_bgr(color)


def _apply_para_format(
    fmt_obj: Any,
    alignment: str | None = None,
    space_before: float | None = None,
    space_after: float | None = None,
    line_spacing: float | None = None,
    first_line_indent: float | None = None,
) -> None:
    if alignment is not None:
        key = alignment.strip().lower()
        if key not in WD_ALIGN:
            raise ValueError(f"Unsupported alignment: {alignment}. Use left/center/right/justify.")
        fmt_obj.Alignment = WD_ALIGN[key]
    if space_before is not None:
        fmt_obj.SpaceBefore = float(space_before)
    if space_after is not None:
        fmt_obj.SpaceAfter = float(space_after)
    if line_spacing is not None:
        fmt_obj.LineSpacing = float(line_spacing)
    if first_line_indent is not None:
        fmt_obj.FirstLineIndent = float(first_line_indent)


def _style_summary(style: Any) -> dict[str, Any]:
    info: dict[str, Any] = {
        "name": str(style.NameLocal),
        "type": int(getattr(style, "Type", 0)),
        "built_in": bool(getattr(style, "BuiltIn", False)),
        "in_use": bool(getattr(style, "InUse", False)),
    }
    try:
        f = style.Font
        info["font_zh"] = str(getattr(f, "NameFarEast", "") or "")
        info["font_en"] = str(getattr(f, "NameAscii", "") or "")
        info["font_size"] = _safe_font_size(getattr(f, "Size", None))
        info["bold"] = bool(f.Bold) if int(f.Bold) in (0, -1, 1) else None
        info["color"] = _safe_color_hex(getattr(f, "Color", None))
    except Exception:
        pass
    try:
        pf = style.ParagraphFormat
        info["alignment"] = WD_ALIGN_NAMES.get(int(pf.Alignment), str(pf.Alignment))
        info["space_before"] = round(float(pf.SpaceBefore), 2)
        info["space_after"] = round(float(pf.SpaceAfter), 2)
    except Exception:
        pass
    return info


def _begin_undo(app: Any, name: str) -> Any | None:
    try:
        undo = app.UndoRecord
        if not undo.IsRecordingCustomRecord:
            undo.StartCustomRecord(name)
            return undo
    except Exception:
        pass
    return None


def _end_undo(undo: Any | None) -> None:
    if undo is not None:
        try:
            undo.EndCustomRecord()
        except Exception:
            pass


def _find_style(doc: Any, name: str) -> Any | None:
    key = name.strip().lower()
    if key in _BUILTIN_STYLE_IDS:
        try:
            return doc.Styles(_BUILTIN_STYLE_IDS[key])
        except Exception:
            pass
    try:
        return doc.Styles(name)
    except Exception:
        for i in range(1, doc.Styles.Count + 1):
            try:
                s = doc.Styles(i)
                if str(s.NameLocal).lower() == key:
                    return s
            except Exception:
                continue
        return None


def _unused(app: Any) -> Any:
    """The active document if it is new and still empty, so that asking twice does not pile up blank files."""
    if not app.Documents.Count:
        return None
    doc = app.ActiveDocument
    empty = not doc.Path and doc.Content.End <= 1 and not doc.Shapes.Count and doc.Saved
    return doc if empty else None


def _word_open_or_new_sync(path: str | None = None) -> dict[str, Any]:
    app, launched = get_or_launch_app("Word.Application")
    if path:
        abs_path = os.path.abspath(str(safe_resolve_path(path, must_exist=True)))
        doc = app.Documents.Open(abs_path)
    else:
        doc = _unused(app) or app.Documents.Add()
    app.Visible = True
    try:
        app.Activate()
    except Exception:
        pass
    return {
        "name": doc.Name,
        "path": str(getattr(doc, "FullName", "")),
        "launched_new_app": launched,
        "paragraph_count": int(doc.Paragraphs.Count),
    }


def _word_get_info_sync(doc_name: str | None = None) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    styles_summary: dict[str, Any] = {}
    for sname in _KEY_STYLE_NAMES:
        st = _find_style(doc, sname)
        if st is not None:
            styles_summary[str(st.NameLocal)] = _style_summary(st)

    try:
        page_count = int(doc.ComputeStatistics(WD_STATISTIC_PAGES))
    except Exception:
        page_count = None

    selection_info: dict[str, Any] = {"has_selection": False}
    try:
        sel = doc.ActiveWindow.Selection
        txt = _clean_word_text(str(sel.Text or ""))
        if txt and sel.End > sel.Start:  # a cursor also has Text: the character after it
            selection_info = {
                "has_selection": True,
                "text": txt[:500],
            }
            try:
                selection_info["style"] = str(sel.Paragraphs(1).Style.NameLocal)
            except Exception:
                pass
    except Exception:
        pass

    return {
        "name": doc.Name,
        "path": str(getattr(doc, "FullName", "")),
        "word_version": str(getattr(app, "Version", "")),
        "page_count": page_count,
        "paragraph_count": int(doc.Paragraphs.Count),
        "table_count": int(doc.Tables.Count),
        "section_count": int(doc.Sections.Count),
        "comment_count": int(doc.Comments.Count),
        "track_changes": bool(doc.TrackRevisions),
        "key_styles": styles_summary,
        "selection": selection_info,
    }


def _word_get_document_text_sync(
    start_paragraph: int = 0,
    end_paragraph: int | None = None,
    doc_name: str | None = None,
) -> dict[str, Any]:
    _, doc = _get_word_and_doc(doc_name)
    total = int(doc.Paragraphs.Count)
    start = max(0, int(start_paragraph))
    end = total - 1 if end_paragraph is None else min(total - 1, int(end_paragraph))
    if start >= total or total == 0:
        return {"total_paragraphs": total, "paragraphs": []}

    items: list[dict[str, Any]] = []
    for idx in range(start, end + 1):
        p = doc.Paragraphs(idx + 1)
        rng = p.Range
        entry: dict[str, Any] = {
            "index": idx,
            "text": _clean_word_text(str(rng.Text or "")),
            "style": str(p.Style.NameLocal),
            "alignment": WD_ALIGN_NAMES.get(int(p.Alignment), str(p.Alignment)),
            "outline_level": int(p.OutlineLevel),
        }
        try:
            list_str = str(rng.ListFormat.ListString or "")
            if list_str:
                entry["list"] = list_str
        except Exception:
            pass
        try:
            f = rng.Font
            entry["font_zh"] = str(getattr(f, "NameFarEast", "") or "")
            entry["font_en"] = str(getattr(f, "NameAscii", "") or "")
            entry["font_size"] = _safe_font_size(getattr(f, "Size", None))
        except Exception:
            pass
        items.append(entry)

    return {
        "name": doc.Name,
        "total_paragraphs": total,
        "range": [start, end],
        "paragraphs": items,
    }


def _word_get_document_structure_sync(doc_name: str | None = None) -> dict[str, Any]:
    _, doc = _get_word_and_doc(doc_name)
    total = int(doc.Paragraphs.Count)
    headings: list[dict[str, Any]] = []
    for idx in range(total):
        p = doc.Paragraphs(idx + 1)
        lvl = int(p.OutlineLevel)
        if 1 <= lvl <= 9:
            headings.append(
                {
                    "index": idx,
                    "level": lvl,
                    "style": str(p.Style.NameLocal),
                    "text": _clean_word_text(str(p.Range.Text or ""))[:160],
                }
            )

    tables: list[dict[str, Any]] = []
    for ti in range(1, doc.Tables.Count + 1):
        tbl = doc.Tables(ti)
        nrows = int(tbl.Rows.Count)
        has_merged = False
        try:
            ncols = int(tbl.Columns.Count)
        except Exception:
            has_merged = True
            try:
                ncols = int(tbl.Rows(1).Cells.Count)
            except Exception:
                ncols = 0
        headers: list[str] = []
        if nrows > 0:
            try:
                row_cells = int(tbl.Rows(1).Cells.Count)
            except Exception:
                row_cells = ncols
            for ci in range(1, min(row_cells, 10) + 1):
                try:
                    headers.append(_clean_word_text(str(tbl.Cell(1, ci).Range.Text or ""))[:40])
                except Exception:
                    headers.append("")
        tables.append(
            {
                "index": ti - 1,
                "rows": nrows,
                "cols": ncols,
                "has_merged_cells": has_merged,
                "header_preview": headers,
            }
        )

    sections: list[dict[str, Any]] = []
    for si in range(1, doc.Sections.Count + 1):
        ps = doc.Sections(si).PageSetup
        sections.append(
            {
                "index": si - 1,
                "orientation": "landscape" if int(ps.Orientation) == 1 else "portrait",
                "page_width": round(float(ps.PageWidth), 1),
                "page_height": round(float(ps.PageHeight), 1),
                "margins": {
                    "top": round(float(ps.TopMargin), 1),
                    "bottom": round(float(ps.BottomMargin), 1),
                    "left": round(float(ps.LeftMargin), 1),
                    "right": round(float(ps.RightMargin), 1),
                },
            }
        )

    content_controls = 0
    try:
        content_controls = int(doc.ContentControls.Count)
    except Exception:
        pass

    return {
        "name": doc.Name,
        "paragraph_count": total,
        "headings": headings,
        "tables": tables,
        "sections": sections,
        "content_control_count": content_controls,
        "comment_count": int(doc.Comments.Count),
    }


def _word_manage_styles_sync(
    action: str,
    style_name: str | None = None,
    font_zh: str | None = None,
    font_en: str | None = None,
    font_size: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color: str | None = None,
    alignment: str | None = None,
    space_before: float | None = None,
    space_after: float | None = None,
    line_spacing: float | None = None,
    first_line_indent: float | None = None,
    in_use_only: bool = False,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    act = action.strip().lower()

    if act == "list":
        styles: list[dict[str, Any]] = []
        for i in range(1, doc.Styles.Count + 1):
            try:
                s = doc.Styles(i)
                if in_use_only and not s.InUse:
                    continue
                if int(s.Type) != WD_STYLE_TYPE_PARAGRAPH and in_use_only:
                    continue
                styles.append(_style_summary(s))
            except Exception:
                continue
        return {"count": len(styles), "styles": styles[:120]}

    if not style_name:
        raise ValueError("style_name is required for get/create/update")

    if act == "get":
        s = _find_style(doc, style_name)
        if s is None:
            raise ValueError(f"Style not found: {style_name}")
        return _style_summary(s)

    if act not in ("create", "update"):
        raise ValueError(f"Unsupported action: {action}")

    undo = _begin_undo(app, f"Style {act}: {style_name}")
    try:
        if act == "create":
            existing = _find_style(doc, style_name)
            s = existing if existing is not None else doc.Styles.Add(style_name, WD_STYLE_TYPE_PARAGRAPH)
        else:
            s = _find_style(doc, style_name)
            if s is None:
                raise ValueError(f"Style not found: {style_name}")

        _apply_font(
            s.Font,
            font_zh=font_zh,
            font_en=font_en,
            font_size=font_size,
            bold=bold,
            italic=italic,
            color=color,
        )
        _apply_para_format(
            s.ParagraphFormat,
            alignment=alignment,
            space_before=space_before,
            space_after=space_after,
            line_spacing=line_spacing,
            first_line_indent=first_line_indent,
        )
        return {"action": act, "style": _style_summary(s)}
    finally:
        _end_undo(undo)


def _format_paragraph_range(para: Any, op: dict[str, Any], is_insert: bool) -> None:
    rng = para.Range
    style_name = op.get("style")
    if style_name:
        resolved = _find_style(para.Document, str(style_name)) if hasattr(para, "Document") else None
        para.Style = resolved if resolved is not None else style_name

    # Prevent inheriting centered alignment from previous title paragraphs unless opted in.
    alignment = op.get("alignment")
    if alignment is None and is_insert and not style_name and not op.get("inherit_alignment", False):
        alignment = "left"

    _apply_para_format(
        para.Format,
        alignment=alignment,
        space_before=op.get("space_before"),
        space_after=op.get("space_after"),
        line_spacing=op.get("line_spacing"),
        first_line_indent=op.get("first_line_indent"),
    )
    _apply_font(
        rng.Font,
        font_zh=op.get("font_zh"),
        font_en=op.get("font_en"),
        font_size=op.get("font_size"),
        bold=op.get("bold"),
        italic=op.get("italic"),
        color=op.get("color"),
    )


def _word_write_paragraphs_sync(
    operations: list[dict[str, Any]],
    undo_name: str = "AI Edit",
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    if not operations:
        return {"applied": 0, "paragraph_count": int(doc.Paragraphs.Count)}

    undo = _begin_undo(app, undo_name)
    applied: list[dict[str, Any]] = []
    try:
        for i, op in enumerate(operations):
            kind = str(op.get("op") or op.get("action") or "append").strip().lower()
            text = str(op.get("text", ""))
            idx = op.get("index")

            if kind == "append":
                # Reuse trailing empty paragraph on a brand-new empty document so we don't leave a stray blank line.
                if doc.Paragraphs.Count == 1 and _clean_word_text(str(doc.Paragraphs(1).Range.Text or "")) == "":
                    para = doc.Paragraphs(1)
                    para.Range.Text = text
                    _format_paragraph_range(para, op, is_insert=True)
                    applied.append({"step": i, "op": kind, "index": 0})
                else:
                    end_rng = doc.Content
                    end_rng.Collapse(WD_COLLAPSE_END)
                    end_rng.InsertParagraphAfter()
                    para = doc.Paragraphs(doc.Paragraphs.Count)
                    if text:
                        r = para.Range
                        r.End = r.End - 1
                        r.Text = text
                    _format_paragraph_range(para, op, is_insert=True)
                    applied.append({"step": i, "op": kind, "index": int(doc.Paragraphs.Count) - 1})

            elif kind == "insert_before":
                if idx is None:
                    raise ValueError("insert_before requires 'index'")
                target = doc.Paragraphs(int(idx) + 1)
                r = target.Range.Duplicate
                r.Collapse(WD_COLLAPSE_START)
                r.InsertBefore(text + "\r")
                para = doc.Paragraphs(int(idx) + 1)
                _format_paragraph_range(para, op, is_insert=True)
                applied.append({"step": i, "op": kind, "index": int(idx)})

            elif kind == "insert_after":
                if idx is None:
                    raise ValueError("insert_after requires 'index'")
                target = doc.Paragraphs(int(idx) + 1)
                r = target.Range.Duplicate
                r.Collapse(WD_COLLAPSE_END)
                r.InsertBefore(text + "\r")
                para = doc.Paragraphs(int(idx) + 2)
                _format_paragraph_range(para, op, is_insert=True)
                applied.append({"step": i, "op": kind, "index": int(idx) + 1})

            elif kind == "replace":
                if idx is None:
                    raise ValueError("replace requires 'index'")
                para = doc.Paragraphs(int(idx) + 1)
                r = para.Range.Duplicate
                r.End = r.End - 1
                r.Text = text
                _format_paragraph_range(para, op, is_insert=False)
                applied.append({"step": i, "op": kind, "index": int(idx)})

            elif kind == "format":
                if idx is None:
                    raise ValueError("format requires 'index'")
                para = doc.Paragraphs(int(idx) + 1)
                _format_paragraph_range(para, op, is_insert=False)
                applied.append({"step": i, "op": kind, "index": int(idx)})

            elif kind == "delete":
                if idx is None:
                    raise ValueError("delete requires 'index'")
                doc.Paragraphs(int(idx) + 1).Range.Delete()
                applied.append({"step": i, "op": kind, "index": int(idx)})

            else:
                raise ValueError(f"Unsupported paragraph op: {kind}")

        return {
            "applied": len(applied),
            "operations": applied,
            "paragraph_count": int(doc.Paragraphs.Count),
        }
    finally:
        _end_undo(undo)


def _word_write_table_sync(
    action: str = "insert",
    rows: int | None = None,
    cols: int | None = None,
    data: list[list[Any]] | None = None,
    table_index: int | None = None,
    after_paragraph: int | None = None,
    header_bold: bool = True,
    header_bg: str | None = "#D9E1F2",
    alignment: str = "left",
    header_alignment: str = "center",
    font_zh: str | None = None,
    font_en: str | None = None,
    font_size: float | None = None,
    borders: bool = True,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    act = action.strip().lower()
    undo = _begin_undo(app, f"Table {act}")
    try:
        if act == "insert":
            if data:
                nrows = rows or len(data)
                ncols = cols or max((len(r) for r in data), default=1)
            else:
                if not rows or not cols:
                    raise ValueError("Provide data or both rows and cols")
                nrows, ncols = int(rows), int(cols)

            if after_paragraph is not None:
                rng = doc.Paragraphs(int(after_paragraph) + 1).Range.Duplicate
                rng.Collapse(WD_COLLAPSE_END)
            else:
                rng = doc.Content.Duplicate
                rng.Collapse(WD_COLLAPSE_END)
                rng.InsertParagraphAfter()
                rng.Collapse(WD_COLLAPSE_END)

            tbl = doc.Tables.Add(rng, nrows, ncols)
            if int(tbl.Range.Paragraphs(1).OutlineLevel) != 10:  # next to a heading: the cells took its style
                tbl.Range.Style = -1  # Normal
            if borders:
                for bid in WD_BORDER_IDS:
                    try:
                        b = tbl.Borders(bid)
                        b.LineStyle = WD_LINE_STYLE_SINGLE
                    except Exception:
                        pass
            try:
                tbl.AutoFitBehavior(WD_AUTO_FIT_WINDOW)
            except Exception:
                pass
            idx_out = int(doc.Range(0, tbl.Range.End).Tables.Count) - 1
        elif act == "update_cells":
            if table_index is None:
                raise ValueError("table_index is required for update_cells")
            tbl = doc.Tables(int(table_index) + 1)
            nrows = int(tbl.Rows.Count)
            ncols = int(tbl.Columns.Count)
            idx_out = int(table_index)
        else:
            raise ValueError(f"Unsupported table action: {action}")

        if data:
            for r_i, row in enumerate(data):
                if r_i >= nrows:
                    break
                for c_i, val in enumerate(row):
                    if c_i >= ncols:
                        break
                    cell = tbl.Cell(r_i + 1, c_i + 1)
                    cell.Range.Text = "" if val is None else str(val)
                    _apply_font(
                        cell.Range.Font,
                        font_zh=font_zh,
                        font_en=font_en,
                        font_size=font_size,
                        bold=(header_bold if r_i == 0 else None),
                    )
                    cell_align = header_alignment if r_i == 0 else alignment
                    if cell_align and cell_align.lower() in WD_ALIGN:
                        cell.Range.ParagraphFormat.Alignment = WD_ALIGN[cell_align.lower()]
                    if r_i == 0 and header_bg:
                        try:
                            cell.Shading.BackgroundPatternColor = hex_to_bgr(header_bg)
                        except Exception:
                            pass

        return {"action": act, "table_index": idx_out, "rows": nrows, "cols": ncols}
    finally:
        _end_undo(undo)


def _word_search_replace_sync(
    find_text: str,
    replace_text: str,
    match_case: bool = False,
    match_whole_word: bool = False,
    replace_all: bool = True,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    undo = _begin_undo(app, "Search & Replace")
    try:
        rng = doc.Content.Duplicate
        find = rng.Find
        find.ClearFormatting()
        find.Replacement.ClearFormatting()
        found = bool(
            find.Execute(
                FindText=find_text,
                MatchCase=bool(match_case),
                MatchWholeWord=bool(match_whole_word),
                MatchWildcards=False,
                MatchSoundsLike=False,
                MatchAllWordForms=False,
                Forward=True,
                Wrap=WD_FIND_CONTINUE,
                Format=False,
                ReplaceWith=replace_text,
                Replace=WD_REPLACE_ALL if replace_all else WD_REPLACE_ONE,
            )
        )
        return {"found_and_replaced": found, "find_text": find_text, "replace_text": replace_text}
    finally:
        _end_undo(undo)


def _word_get_ooxml_sync(
    start_paragraph: int | None = None,
    end_paragraph: int | None = None,
    save_to: str | None = None,
    doc_name: str | None = None,
) -> dict[str, Any]:
    _, doc = _get_word_and_doc(doc_name)
    if start_paragraph is not None or end_paragraph is not None:
        total = int(doc.Paragraphs.Count)
        s = max(0, int(start_paragraph or 0))
        e = total - 1 if end_paragraph is None else min(total - 1, int(end_paragraph))
        rng = doc.Range(doc.Paragraphs(s + 1).Range.Start, doc.Paragraphs(e + 1).Range.End)
    else:
        rng = doc.Content
    xml_str = str(rng.WordOpenXML)
    saved_path = None
    if save_to:
        out = safe_resolve_path(save_to, for_write=True)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(xml_str, encoding="utf-8")
        saved_path = str(out)
    preview_len = 12000
    return {
        "length": len(xml_str),
        "saved_to": saved_path,
        "truncated": len(xml_str) > preview_len,
        "xml": xml_str[:preview_len],
    }


_NAMESPACES = " ".join(
    f'xmlns:{prefix}="{uri}"'
    for prefix, uri in {
        "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
        "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
        "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
        "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
        "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
        "v": "urn:schemas-microsoft-com:vml",
        "o": "urn:schemas-microsoft-com:office:office",
    }.items()
)
_PACKAGE = (
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">'
    '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"'
    ' Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part>'
    '<pkg:part pkg:name="/word/document.xml"'
    ' pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">'
    "<pkg:xmlData>{}</pkg:xmlData></pkg:part></pkg:package>"
)


def wrap_ooxml(xml: str) -> str:
    """Word only accepts a whole package. Models usually send a few paragraphs, so add the rest."""
    xml = re.sub(r"^\s*<\?xml[^>]*\?>", "", xml.strip()).strip()
    if "<pkg:package" in xml or "<w:wordDocument" in xml:
        return xml
    if not xml.startswith("<w:document"):
        if not xml.startswith("<w:body"):
            xml = f"<w:body>{xml}</w:body>"
        xml = f"<w:document {_NAMESPACES}>{xml}</w:document>"
    return _PACKAGE.format(xml)


def _word_insert_ooxml_sync(
    ooxml: str,
    target_paragraph: int | None = None,
    mode: str = "replace",
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    m = mode.strip().lower()
    undo = _begin_undo(app, "Insert OOXML")
    try:
        if target_paragraph is not None:
            rng = doc.Paragraphs(int(target_paragraph) + 1).Range.Duplicate
        else:
            rng = doc.Content.Duplicate
        if m == "before":
            rng.Collapse(WD_COLLAPSE_START)
        elif m == "after":
            if rng.End >= doc.Content.End and _clean_word_text(str(doc.Paragraphs.Last.Range.Text or "")):
                # At the very end Word would join the new text to the last paragraph and restyle it.
                doc.Content.InsertParagraphAfter()
                rng = doc.Content.Duplicate
            rng.Collapse(WD_COLLAPSE_END)
        elif m != "replace":
            raise ValueError("mode must be replace, before, or after")
        rng.InsertXML(wrap_ooxml(ooxml))
        return {"inserted": True, "mode": m, "paragraph_count": int(doc.Paragraphs.Count)}
    finally:
        _end_undo(undo)


def _word_set_track_changes_sync(enabled: bool, doc_name: str | None = None) -> dict[str, Any]:
    _, doc = _get_word_and_doc(doc_name)
    doc.TrackRevisions = bool(enabled)
    return {"name": doc.Name, "track_changes": bool(doc.TrackRevisions)}


def _word_add_comment_sync(
    paragraph_index: int,
    comment_text: str,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    undo = _begin_undo(app, "Add Comment")
    try:
        para = doc.Paragraphs(int(paragraph_index) + 1)
        rng = para.Range.Duplicate
        rng.End = max(rng.Start, rng.End - 1)
        comment = doc.Comments.Add(rng, comment_text)
        return {"comment_index": int(comment.Index), "paragraph_index": int(paragraph_index)}
    finally:
        _end_undo(undo)


def _word_insert_image_sync(
    image_path: str,
    after_paragraph: int | None = None,
    width_pt: float | None = None,
    height_pt: float | None = None,
    alignment: str = "center",
    caption: str | None = None,
    font_zh: str | None = None,
    font_en: str | None = None,
    font_size: float = 10,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    abs_img = os.path.abspath(str(safe_resolve_path(image_path, must_exist=True)))
    undo = _begin_undo(app, "Insert Image")
    try:
        if after_paragraph is not None:
            rng = doc.Paragraphs(int(after_paragraph) + 1).Range.Duplicate
            rng.Collapse(WD_COLLAPSE_END)
            rng.InsertParagraphAfter()
            rng.Collapse(WD_COLLAPSE_END)
        else:
            rng = doc.Content.Duplicate
            rng.Collapse(WD_COLLAPSE_END)
            rng.InsertParagraphAfter()
            rng.Collapse(WD_COLLAPSE_END)

        shape = doc.InlineShapes.AddPicture(
            FileName=abs_img,
            LinkToFile=False,
            SaveWithDocument=True,
            Range=rng,
        )
        if width_pt is not None or height_pt is not None:
            if width_pt is None or height_pt is None:
                shape.LockAspectRatio = -1
            if width_pt is not None:
                shape.Width = float(width_pt)
            if height_pt is not None:
                shape.Height = float(height_pt)

        img_para = shape.Range.Paragraphs(1)
        if alignment and alignment.lower() in WD_ALIGN:
            img_para.Format.Alignment = WD_ALIGN[alignment.lower()]

        if caption:
            cr = img_para.Range.Duplicate
            cr.Collapse(WD_COLLAPSE_END)
            cr.InsertParagraphAfter()
            cr.Collapse(WD_COLLAPSE_END)
            cr.InsertAfter(str(caption))
            cap_para = cr.Paragraphs(1)
            cap_para.Format.Alignment = WD_ALIGN.get(alignment.lower(), 1)
            _apply_font(cap_para.Range.Font, font_zh=font_zh, font_en=font_en, font_size=font_size)

        return {
            "inserted": True,
            "image": Path(abs_img).name,
            "width_pt": round(float(shape.Width), 1),
            "height_pt": round(float(shape.Height), 1),
        }
    finally:
        _end_undo(undo)


def _word_header_footer_sync(
    action: str = "read",
    target: str = "both",
    section_index: int = 0,
    header_text: str | None = None,
    footer_text: str | None = None,
    add_page_number: bool = False,
    alignment: str = "center",
    font_zh: str | None = None,
    font_en: str | None = None,
    font_size: float = 10,
    different_first_page: bool | None = None,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    sec = doc.Sections(int(section_index) + 1)
    hdr = sec.Headers(WD_HEADER_FOOTER_PRIMARY)
    ftr = sec.Footers(WD_HEADER_FOOTER_PRIMARY)
    act = action.strip().lower()
    tgt = target.strip().lower()

    if act == "read":
        return {
            "section_index": int(section_index),
            "different_first_page": bool(sec.PageSetup.DifferentFirstPageHeaderFooter),
            "header": _clean_word_text(str(hdr.Range.Text or "")),
            "footer": _clean_word_text(str(ftr.Range.Text or "")),
        }
    if act != "set":
        raise ValueError("action must be 'read' or 'set'")

    undo = _begin_undo(app, "Header/Footer Edit")
    try:
        if different_first_page is not None:
            sec.PageSetup.DifferentFirstPageHeaderFooter = bool(different_first_page)

        if tgt in ("header", "both") and header_text is not None:
            hdr.Range.Text = str(header_text)
            _apply_font(hdr.Range.Font, font_zh=font_zh, font_en=font_en, font_size=font_size)
            _apply_para_format(hdr.Range.ParagraphFormat, alignment=alignment)

        if tgt in ("footer", "both") and (footer_text is not None or add_page_number):
            if footer_text is not None:
                ftr.Range.Text = str(footer_text)
            if add_page_number:
                fr = ftr.Range.Duplicate
                fr.Collapse(WD_COLLAPSE_END)
                if footer_text:
                    fr.InsertAfter(" ")
                    fr.Collapse(WD_COLLAPSE_END)
                doc.Fields.Add(fr, WD_FIELD_PAGE)
            _apply_font(ftr.Range.Font, font_zh=font_zh, font_en=font_en, font_size=font_size)
            _apply_para_format(ftr.Range.ParagraphFormat, alignment=alignment)

        return {
            "section_index": int(section_index),
            "different_first_page": bool(sec.PageSetup.DifferentFirstPageHeaderFooter),
            "header": _clean_word_text(str(hdr.Range.Text or "")),
            "footer": _clean_word_text(str(ftr.Range.Text or "")),
        }
    finally:
        _end_undo(undo)


def _word_page_setup_sync(
    section_index: int | None = None,
    orientation: str | None = None,
    paper_size: str | None = None,
    page_width_cm: float | None = None,
    page_height_cm: float | None = None,
    margin_top_cm: float | None = None,
    margin_bottom_cm: float | None = None,
    margin_left_cm: float | None = None,
    margin_right_cm: float | None = None,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    targets = (
        [doc.Sections(int(section_index) + 1)]
        if section_index is not None
        else [doc.Sections(i) for i in range(1, doc.Sections.Count + 1)]
    )
    undo = _begin_undo(app, "Page Setup")
    try:
        updated: list[dict[str, Any]] = []
        for idx, sec in enumerate(targets):
            ps = sec.PageSetup
            if paper_size:
                dims = _PAPER_SIZES_PT.get(paper_size.strip().lower())
                if dims is None:
                    raise ValueError(f"Unsupported paper_size: {paper_size}. Use A4/Letter/B5.")
                ps.PageWidth, ps.PageHeight = dims
            if page_width_cm is not None:
                ps.PageWidth = float(page_width_cm) * CM_TO_PT
            if page_height_cm is not None:
                ps.PageHeight = float(page_height_cm) * CM_TO_PT
            if orientation:
                o = orientation.strip().lower()
                if o == "landscape":
                    ps.Orientation = WD_ORIENT_LANDSCAPE
                elif o == "portrait":
                    ps.Orientation = WD_ORIENT_PORTRAIT
                else:
                    raise ValueError("orientation must be portrait or landscape")
            if margin_top_cm is not None:
                ps.TopMargin = float(margin_top_cm) * CM_TO_PT
            if margin_bottom_cm is not None:
                ps.BottomMargin = float(margin_bottom_cm) * CM_TO_PT
            if margin_left_cm is not None:
                ps.LeftMargin = float(margin_left_cm) * CM_TO_PT
            if margin_right_cm is not None:
                ps.RightMargin = float(margin_right_cm) * CM_TO_PT
            updated.append(
                {
                    "section_index": int(section_index) if section_index is not None else idx,
                    "orientation": "landscape" if int(ps.Orientation) == WD_ORIENT_LANDSCAPE else "portrait",
                    "width_cm": round(float(ps.PageWidth) / CM_TO_PT, 2),
                    "height_cm": round(float(ps.PageHeight) / CM_TO_PT, 2),
                    "margins_cm": {
                        "top": round(float(ps.TopMargin) / CM_TO_PT, 2),
                        "bottom": round(float(ps.BottomMargin) / CM_TO_PT, 2),
                        "left": round(float(ps.LeftMargin) / CM_TO_PT, 2),
                        "right": round(float(ps.RightMargin) / CM_TO_PT, 2),
                    },
                }
            )
        return {"sections": updated}
    finally:
        _end_undo(undo)


_PAGE_BORDER_STYLES = {
    "none": 0,
    "single": 1,
    "dotted": 2,
    "dashed": 4,
    "double": 7,
    "triple": 8,
    "thin_thick": 12,
    "thick_thin": 13,
    "thin_thick_thin": 14,
    "wavy": 18,
}
_LINE_WIDTHS = (2, 4, 6, 8, 12, 18, 24, 36, 48)  # eighths of a point


def _word_page_border_sync(
    style: str = "single",
    color: str = "#000000",
    width_pt: float = 1.5,
    distance_pt: float = 24,
    section_index: int | None = None,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    key = style.strip().lower()
    if key not in _PAGE_BORDER_STYLES:
        raise ValueError(f"style must be one of {', '.join(_PAGE_BORDER_STYLES)}")
    line, bgr = _PAGE_BORDER_STYLES[key], hex_to_bgr(color)
    # Each style allows only some widths, so take the closest one Word accepts.
    widths = sorted(_LINE_WIDTHS, key=lambda w: abs(w - float(width_pt) * 8))
    distance = max(0, min(31, round(float(distance_pt))))
    numbers = [int(section_index) + 1] if section_index is not None else range(1, doc.Sections.Count + 1)
    undo = _begin_undo(app, "Page Border")
    try:
        used = 0
        for n in numbers:
            borders = doc.Sections(n).Borders
            for side in WD_BORDER_IDS[:4]:
                border = borders(side)
                border.LineStyle = line
                if not line:
                    continue
                for used in widths:
                    try:
                        border.LineWidth = used
                        break
                    except pywintypes.com_error:
                        continue
                border.Color = bgr
            if line:
                borders.DistanceFrom = 1  # measured from the page edge
                for side in ("Top", "Bottom", "Left", "Right"):
                    setattr(borders, f"DistanceFrom{side}", distance)
        return {
            "style": key,
            "sections": [n - 1 for n in numbers],
            **({"width_pt": used / 8, "color": bgr_to_hex(bgr), "distance_pt": distance} if line else {}),
        }
    finally:
        _end_undo(undo)


def _word_table_merge_sync(
    table_index: int,
    start_row: int,
    start_col: int,
    end_row: int,
    end_col: int,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    undo = _begin_undo(app, "Merge Table Cells")
    try:
        tbl = doc.Tables(int(table_index) + 1)
        c1 = tbl.Cell(int(start_row) + 1, int(start_col) + 1)
        c2 = tbl.Cell(int(end_row) + 1, int(end_col) + 1)
        c1.Merge(c2)
        return {
            "merged": True,
            "table_index": int(table_index),
            "range": [[start_row, start_col], [end_row, end_col]],
        }
    finally:
        _end_undo(undo)


def _word_format_runs_sync(
    paragraph_index: int,
    targets: list[dict[str, Any]],
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    undo = _begin_undo(app, "Format Runs")
    try:
        para = doc.Paragraphs(int(paragraph_index) + 1)
        base_start = int(para.Range.Start)
        para_text = _clean_word_text(str(para.Range.Text or ""))
        spans_formatted = 0

        for t in targets:
            spans: list[tuple[int, int]] = []
            if t.get("substring") is not None:
                sub = str(t["substring"])
                if not sub:
                    continue
                occ = t.get("occurrence")
                pos = 0
                found_idx = 0
                while True:
                    hit = para_text.find(sub, pos)
                    if hit < 0:
                        break
                    if occ is None or found_idx == int(occ):
                        spans.append((hit, hit + len(sub)))
                    found_idx += 1
                    pos = hit + len(sub)
            elif t.get("start_char") is not None and t.get("end_char") is not None:
                s = max(0, int(t["start_char"]))
                e = min(len(para_text), int(t["end_char"]))
                if e > s:
                    spans.append((s, e))

            for s, e in spans:
                sub_rng = doc.Range(base_start + s, base_start + e)
                _apply_font(
                    sub_rng.Font,
                    font_zh=t.get("font_zh"),
                    font_en=t.get("font_en"),
                    font_size=t.get("font_size"),
                    bold=t.get("bold"),
                    italic=t.get("italic"),
                    color=t.get("color"),
                )
                if t.get("underline") is not None:
                    sub_rng.Font.Underline = WD_UNDERLINE_SINGLE if t["underline"] else WD_UNDERLINE_NONE
                if t.get("highlight_color"):
                    hk = str(t["highlight_color"]).strip().lower()
                    if hk in WD_HIGHLIGHT:
                        sub_rng.HighlightColorIndex = WD_HIGHLIGHT[hk]
                spans_formatted += 1

        return {"paragraph_index": int(paragraph_index), "spans_formatted": spans_formatted}
    finally:
        _end_undo(undo)


def _word_update_toc_sync(
    action: str = "update",
    after_paragraph: int | None = None,
    upper_heading_level: int = 1,
    lower_heading_level: int = 3,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    act = action.strip().lower()
    undo = _begin_undo(app, f"TOC {act}")
    try:
        if act == "insert":
            if after_paragraph is not None:
                rng = doc.Paragraphs(int(after_paragraph) + 1).Range.Duplicate
                rng.Collapse(WD_COLLAPSE_END)
                rng.InsertParagraphAfter()
                rng.Collapse(WD_COLLAPSE_END)
            else:
                rng = doc.Range(0, 0)
            doc.TablesOfContents.Add(
                Range=rng,
                UseHeadingStyles=True,
                UpperHeadingLevel=int(upper_heading_level),
                LowerHeadingLevel=int(lower_heading_level),
            )
            return {"action": "insert", "toc_count": int(doc.TablesOfContents.Count)}
        if act == "update":
            count = int(doc.TablesOfContents.Count)
            for i in range(1, count + 1):
                doc.TablesOfContents(i).Update()
            return {"action": "update", "updated_count": count}
        raise ValueError("action must be 'insert' or 'update'")
    finally:
        _end_undo(undo)


def _word_screenshot_sync(
    pages: str = "1",
    dpi: int = 150,
    doc_name: str | None = None,
) -> dict[str, Any]:
    _, doc = _get_word_and_doc(doc_name)
    with tempfile.TemporaryDirectory() as tmpdir:
        pdf_path = os.path.abspath(str(Path(tmpdir) / "word_export.pdf"))
        doc.ExportAsFixedFormat(pdf_path, WD_EXPORT_FORMAT_PDF)
        rendered = render_pdf_pages_to_pngs(
            pdf_path,
            pages=pages,
            dpi=dpi,
            prefix="word",
            include_base64=True,
        )
    return {"name": doc.Name, **rendered}


# Public COM-thread-safe wrappers
def word_open_or_new(path: str | None = None) -> dict[str, Any]:
    return run_com(_word_open_or_new_sync, path=path)


def word_get_info(doc_name: str | None = None) -> dict[str, Any]:
    return run_com(_word_get_info_sync, doc_name=doc_name)


def word_get_document_text(
    start_paragraph: int = 0,
    end_paragraph: int | None = None,
    doc_name: str | None = None,
) -> dict[str, Any]:
    return run_com(_word_get_document_text_sync, start_paragraph, end_paragraph, doc_name)


def word_get_document_structure(doc_name: str | None = None) -> dict[str, Any]:
    return run_com(_word_get_document_structure_sync, doc_name=doc_name)


def word_manage_styles(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_manage_styles_sync, **kwargs)


def word_write_paragraphs(
    operations: list[dict[str, Any]],
    undo_name: str = "AI Edit",
    doc_name: str | None = None,
) -> dict[str, Any]:
    return run_com(_word_write_paragraphs_sync, operations, undo_name, doc_name)


def word_write_table(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_write_table_sync, **kwargs)


def word_search_replace(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_search_replace_sync, **kwargs)


def word_get_ooxml(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_get_ooxml_sync, **kwargs)


def word_insert_ooxml(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_insert_ooxml_sync, **kwargs)


def word_set_track_changes(enabled: bool, doc_name: str | None = None) -> dict[str, Any]:
    return run_com(_word_set_track_changes_sync, enabled, doc_name)


def word_add_comment(
    paragraph_index: int,
    comment_text: str,
    doc_name: str | None = None,
) -> dict[str, Any]:
    return run_com(_word_add_comment_sync, paragraph_index, comment_text, doc_name)


def word_insert_image(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_insert_image_sync, **kwargs)


def word_header_footer(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_header_footer_sync, **kwargs)


def word_page_setup(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_page_setup_sync, **kwargs)


def word_page_border(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_page_border_sync, **kwargs)


def word_table_merge(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_table_merge_sync, **kwargs)


def word_format_runs(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_format_runs_sync, **kwargs)


def word_update_toc(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_update_toc_sync, **kwargs)


def word_screenshot(
    pages: str = "1",
    dpi: int = 150,
    doc_name: str | None = None,
) -> dict[str, Any]:
    return run_com(_word_screenshot_sync, pages, dpi, doc_name)
