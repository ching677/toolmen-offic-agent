from __future__ import annotations

import csv
import io
import os
import re
import tempfile
from pathlib import Path
from typing import Any

from ..com_worker import run_com
from ..config import safe_resolve_path
from .common import (
    bgr_to_hex,
    get_active_app,
    get_or_launch_app,
    hex_to_bgr,
    render_pdf_pages_to_pngs,
    serialize_com_value,
)

# Excel COM explicit integer constants
XL_TYPE_PDF = 0
XL_SHIFT_DOWN = -4121
XL_SHIFT_TO_RIGHT = -4161
XL_SHIFT_UP = -4162
XL_SHIFT_TO_LEFT = -4159
XL_PASTE_ALL = -4104
XL_PASTE_VALUES = -4163
XL_PASTE_FORMULAS = -4123
XL_PASTE_FORMATS = -4122
XL_CONTINUOUS = 1
XL_THIN = 2
XL_SRC_RANGE = 1
XL_YES = 1
XL_VALUES = -4163
XL_FORMULAS = -4123
XL_PART = 2
XL_BY_ROWS = 1
XL_NEXT = 1
XL_DATABASE = 1
XL_ROW_FIELD = 1
XL_COL_FIELD = 2
XL_DATA_FIELD = 4
XL_SUMMARIZE_MAP = {
    "sum": -4157,
    "count": -4112,
    "average": -4106,
    "avg": -4106,
    "max": -4136,
    "min": -4139,
}
XL_CELL_VALUE = 1
XL_CF_OPS = {
    "between": 1,
    "eq": 3,
    "ne": 4,
    "gt": 5,
    "lt": 6,
    "ge": 7,
    "le": 8,
}
XL_VALIDATE_WHOLE = 1
XL_VALIDATE_DECIMAL = 2
XL_VALIDATE_LIST = 3
XL_ALERT_STOP = 1
XL_BETWEEN = 1

XL_HALIGN = {
    "left": -4131,
    "center": -4108,
    "centered": -4108,
    "right": -4152,
    "justify": -4130,
}

XL_CHART_TYPES = {
    "column": 51,
    "bar": 57,
    "line": 4,
    "pie": 5,
    "area": 1,
    "scatter": -4169,
}

_PASTE_MODES = {
    "all": XL_PASTE_ALL,
    "values": XL_PASTE_VALUES,
    "formulas": XL_PASTE_FORMULAS,
    "formats": XL_PASTE_FORMATS,
}


_CELL_REF_RE = re.compile(r"^\$?([A-Za-z]+)\$?(\d+)$")


def _addr(rng: Any) -> str:
    return str(rng.Address).replace("$", "")


def _col_to_num(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def _num_to_col(n: int) -> str:
    chars: list[str] = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(65 + rem))
    return "".join(reversed(chars))


def _span_range(ws: Any, start_cell: str, nrows: int, ncols: int) -> Any:
    m = _CELL_REF_RE.match(start_cell.strip())
    if not m:
        raise ValueError(f"Invalid start cell reference: {start_cell}")
    col_start = _col_to_num(m.group(1))
    row_start = int(m.group(2))
    col_end = _num_to_col(col_start + max(1, ncols) - 1)
    row_end = row_start + max(1, nrows) - 1
    if nrows <= 1 and ncols <= 1:
        return ws.Range(f"{m.group(1).upper()}{row_start}")
    return ws.Range(f"{m.group(1).upper()}{row_start}:{col_end}{row_end}")


def _clip_range_rows(ws: Any, rng: Any, max_rows: int) -> Any:
    top_left = _addr(rng).split(":", 1)[0]
    return _span_range(ws, top_left, max_rows, int(rng.Columns.Count))


def _get_excel_and_wb(workbook_name: str | None = None) -> tuple[Any, Any]:
    app = get_active_app("Excel.Application")
    if app is None:
        raise RuntimeError("Excel is not running. Open a workbook or call excel_open_or_new first.")
    if app.Workbooks.Count == 0:
        raise RuntimeError("Excel is running but no workbook is open.")
    if workbook_name:
        target = workbook_name.strip().lower()
        for i in range(1, app.Workbooks.Count + 1):
            wb = app.Workbooks(i)
            if wb.Name.lower() == target or str(getattr(wb, "FullName", "")).lower() == target:
                return app, wb
        raise FileNotFoundError(f"Excel workbook not open: {workbook_name}")
    return app, app.ActiveWorkbook


def _get_sheet(wb: Any, sheet: str | int | None) -> Any:
    if sheet is None or sheet == "":
        return wb.ActiveSheet
    if isinstance(sheet, int):
        return wb.Worksheets(sheet + 1)
    s = str(sheet).strip()
    if s.isdigit() and s not in [str(ws.Name) for ws in wb.Worksheets]:  # a sheet may be named "2024"
        return wb.Worksheets(int(s) + 1)
    return wb.Worksheets(s)


def _normalize_2d(val: Any) -> list[list[Any]]:
    if val is None:
        return [[None]]
    if isinstance(val, tuple):
        if not val:
            return []
        if isinstance(val[0], tuple):
            return [[serialize_com_value(c) for c in row] for row in val]
        return [[serialize_com_value(c) for c in val]]
    return [[serialize_com_value(val)]]


def _coerce_csv_value(raw: str) -> Any:
    s = raw.strip()
    if s == "":
        return ""
    if s.startswith("="):
        return s
    try:
        if "." not in s and "e" not in s.lower():
            return int(s)
        return float(s)
    except ValueError:
        return raw


def _unused(app: Any) -> Any:
    """The active workbook if it is new and still empty, so that asking twice does not pile up blank files."""
    wb = app.ActiveWorkbook
    if wb is None or wb.Path or not wb.Saved or wb.Sheets.Count != wb.Worksheets.Count:
        return None
    empty = all(not app.WorksheetFunction.CountA(ws.Cells) and not ws.Shapes.Count for ws in wb.Worksheets)
    return wb if empty else None


def _excel_open_or_new_sync(path: str | None = None) -> dict[str, Any]:
    app, launched = get_or_launch_app("Excel.Application")
    if path:
        abs_path = os.path.abspath(str(safe_resolve_path(path, must_exist=True)))
        wb = app.Workbooks.Open(abs_path)
    else:
        wb = _unused(app) or app.Workbooks.Add()
    app.Visible = True
    return {
        "name": wb.Name,
        "path": str(getattr(wb, "FullName", "")),
        "launched_new_app": launched,
        "active_sheet": wb.ActiveSheet.Name,
        "sheet_count": int(wb.Worksheets.Count),
    }


def _excel_get_info_sync(workbook_name: str | None = None) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    sheets: list[dict[str, Any]] = []
    for i in range(1, wb.Worksheets.Count + 1):
        ws = wb.Worksheets(i)
        ur = ws.UsedRange
        sheets.append(
            {
                "index": i - 1,
                "name": str(ws.Name),
                "used_range": _addr(ur),
                "row_count": int(ur.Rows.Count),
                "col_count": int(ur.Columns.Count),
            }
        )

    sel_info: dict[str, Any] = {}
    try:
        sel = wb.Windows(1).RangeSelection
        sel_info["address"] = _addr(sel)
        vals = _normalize_2d(sel.Value)
        sel_info["preview"] = vals[:5]
    except Exception:
        pass

    return {
        "name": wb.Name,
        "path": str(getattr(wb, "FullName", "")),
        "excel_version": str(getattr(app, "Version", "")),
        "active_sheet": str(wb.ActiveSheet.Name),
        "sheets": sheets,
        "selection": sel_info,
    }


def _excel_get_cell_ranges_sync(
    sheet: str | int,
    ranges: list[str],
    include_formulas: bool = True,
    include_styles: bool = False,
    max_rows: int = 200,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    _, wb = _get_excel_and_wb(workbook_name)
    ws = _get_sheet(wb, sheet)
    out: dict[str, Any] = {}
    for addr in ranges:
        rng = ws.Range(addr)
        nrows = int(rng.Rows.Count)
        ncols = int(rng.Columns.Count)
        truncated = nrows > max_rows
        if truncated:
            rng = _clip_range_rows(ws, rng, max_rows)
        entry: dict[str, Any] = {
            "address": _addr(rng),
            "rows": int(rng.Rows.Count),
            "cols": ncols,
            "truncated": truncated,
            "values": _normalize_2d(rng.Value),
        }
        if include_formulas:
            entry["formulas"] = _normalize_2d(rng.Formula)
        if include_styles:
            sample = rng.Cells(1, 1)
            entry["sample_style"] = {
                "font_name": str(sample.Font.Name),
                "font_size": float(sample.Font.Size),
                "bold": bool(sample.Font.Bold),
                "number_format": str(sample.NumberFormat),
                "color": bgr_to_hex(int(sample.Font.Color)),
            }
        out[addr] = entry
    return {"sheet": str(ws.Name), "ranges": out}


def _excel_get_range_as_csv_sync(
    sheet: str | int,
    range_addr: str | None = None,
    save_to: str | None = None,
    max_rows: int = 5000,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    _, wb = _get_excel_and_wb(workbook_name)
    ws = _get_sheet(wb, sheet)
    rng = ws.Range(range_addr) if range_addr else ws.UsedRange
    total_rows = int(rng.Rows.Count)
    ncols = int(rng.Columns.Count)
    truncated = total_rows > max_rows
    if truncated:
        rng = _clip_range_rows(ws, rng, max_rows)
    rows = _normalize_2d(rng.Value)

    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\n")
    for row in rows:
        writer.writerow(["" if v is None else v for v in row])
    csv_text = buf.getvalue()

    saved_path = None
    if save_to:
        out_path = safe_resolve_path(save_to, for_write=True)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(csv_text, encoding="utf-8-sig")
        saved_path = str(out_path)

    return {
        "sheet": str(ws.Name),
        "address": _addr(rng),
        "row_count": len(rows),
        "col_count": ncols,
        "truncated": truncated,
        "saved_to": saved_path,
        "csv": csv_text[:20000],
    }


def _excel_search_data_sync(
    query: str,
    sheet: str | int | None = None,
    match_case: bool = False,
    max_results: int = 50,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    _, wb = _get_excel_and_wb(workbook_name)
    targets = [_get_sheet(wb, sheet)] if sheet is not None else [
        wb.Worksheets(i) for i in range(1, wb.Worksheets.Count + 1)
    ]
    matches: list[dict[str, Any]] = []
    for ws in targets:
        if len(matches) >= max_results:
            break
        ur = ws.UsedRange
        last = ur.Cells(int(ur.Rows.Count), int(ur.Columns.Count))  # searching after it starts at the first cell
        seen: set[str] = set()
        # Values finds what a formula shows but skips hidden rows; Formulas finds typed text there too.
        for look_in in (XL_VALUES, XL_FORMULAS):
            # By position: pywin32 shifts named arguments when an earlier one (After) is left out.
            cell = ur.Find(query, last, look_in, XL_PART, XL_BY_ROWS, XL_NEXT, bool(match_case))
            first_addr = _addr(cell) if cell is not None else ""
            while cell is not None and len(matches) < max_results:
                addr = _addr(cell)
                if addr not in seen:
                    seen.add(addr)
                    matches.append({"sheet": str(ws.Name), "cell": addr, "value": serialize_com_value(cell.Value)})
                cell = ur.FindNext(cell)
                if cell is None or _addr(cell) == first_addr:
                    break
    return {"query": query, "count": len(matches), "matches": matches}


def _excel_set_cell_range_sync(
    sheet: str | int,
    start_cell: str,
    values: list[list[Any]] | None = None,
    cells: list[list[dict[str, Any]]] | None = None,
    allow_overwrite: bool = False,
    number_format: str | None = None,
    font_name: str | None = None,
    font_size: float | None = None,
    bold: bool | None = None,
    color: str | None = None,
    fill_color: str | None = None,
    alignment: str | None = None,
    borders: bool = False,
    wrap_text: bool | None = None,
    auto_fit: bool = True,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    if cells is not None:
        if not cells:
            raise ValueError("cells must be a non-empty 2D array")
        derived: list[list[Any]] = []
        for row in cells:
            drow: list[Any] = []
            for cell_obj in row:
                if isinstance(cell_obj, dict):
                    if cell_obj.get("formula") is not None:
                        drow.append(cell_obj["formula"])
                    else:
                        drow.append(cell_obj.get("value"))
                else:
                    drow.append(cell_obj)
            derived.append(drow)
        raw_grid = derived
    elif values:
        raw_grid = values
    else:
        raise ValueError("Provide values or cells (non-empty 2D array)")

    ws = _get_sheet(wb, sheet)
    nrows = len(raw_grid)
    ncols = max(len(r) for r in raw_grid)
    padded = [list(r) + [None] * (ncols - len(r)) for r in raw_grid]

    rng = _span_range(ws, start_cell, nrows, ncols)
    if not allow_overwrite:
        existing = _normalize_2d(rng.Value)
        non_empty = [
            (r_i, c_i, existing[r_i][c_i])
            for r_i in range(len(existing))
            for c_i in range(len(existing[r_i]))
            if existing[r_i][c_i] not in (None, "")
        ]
        if non_empty:
            return {
                "blocked": True,
                "reason": (
                    f"Target range {_addr(rng)} already contains "
                    f"{len(non_empty)} non-empty cell(s). Ask user before passing allow_overwrite=true."
                ),
                "sample_existing": [x[2] for x in non_empty[:5]],
            }

    has_formula = any(isinstance(c, str) and c.startswith("=") for row in padded for c in row)
    prev_updating = app.ScreenUpdating
    try:
        app.ScreenUpdating = False
        payload = tuple(tuple(row) for row in padded)
        if has_formula:
            rng.Formula = payload
        else:
            rng.Value = payload

        if number_format:
            rng.NumberFormat = number_format
        if font_name:
            rng.Font.Name = font_name
        if font_size is not None:
            rng.Font.Size = float(font_size)
        if bold is not None:
            rng.Font.Bold = bool(bold)
        if color:
            rng.Font.Color = hex_to_bgr(color)
        if fill_color:
            rng.Interior.Color = hex_to_bgr(fill_color)
        if alignment and alignment.strip().lower() in XL_HALIGN:
            rng.HorizontalAlignment = XL_HALIGN[alignment.strip().lower()]
        if wrap_text is not None:
            rng.WrapText = bool(wrap_text)
        if borders:
            for bid in (7, 8, 9, 10, 11, 12):  # edge left/top/bottom/right, inner V/H
                try:
                    b = rng.Borders(bid)
                    b.LineStyle = XL_CONTINUOUS
                    b.Weight = XL_THIN
                except Exception:
                    pass
        if cells is not None:
            for r_i, row in enumerate(cells):
                for c_i, spec in enumerate(row):
                    if not isinstance(spec, dict):
                        continue
                    c_rng = rng.Cells(r_i + 1, c_i + 1)
                    st = spec.get("style") or {}
                    if st.get("number_format"):
                        c_rng.NumberFormat = st["number_format"]
                    if st.get("font_name"):
                        c_rng.Font.Name = st["font_name"]
                    if st.get("font_size") is not None:
                        c_rng.Font.Size = float(st["font_size"])
                    if st.get("bold") is not None:
                        c_rng.Font.Bold = bool(st["bold"])
                    if st.get("italic") is not None:
                        c_rng.Font.Italic = bool(st["italic"])
                    if st.get("underline") is not None:
                        c_rng.Font.Underline = 2 if st["underline"] else -4142
                    if st.get("color"):
                        c_rng.Font.Color = hex_to_bgr(st["color"])
                    if st.get("fill_color"):
                        c_rng.Interior.Color = hex_to_bgr(st["fill_color"])
                    if st.get("alignment") and str(st["alignment"]).lower() in XL_HALIGN:
                        c_rng.HorizontalAlignment = XL_HALIGN[str(st["alignment"]).lower()]
                    if st.get("wrap_text") is not None:
                        c_rng.WrapText = bool(st["wrap_text"])
                    if st.get("borders"):
                        for bid in (7, 8, 9, 10):
                            try:
                                b = c_rng.Borders(bid)
                                b.LineStyle = XL_CONTINUOUS
                                b.Weight = XL_THIN
                            except Exception:
                                pass
                    if spec.get("note") is not None:
                        try:
                            if c_rng.Comment is not None:
                                c_rng.Comment.Delete()
                        except Exception:
                            pass
                        if str(spec["note"]).strip():
                            c_rng.AddComment(str(spec["note"]))
        if auto_fit:
            rng.Columns.AutoFit()
    finally:
        app.ScreenUpdating = prev_updating

    return {
        "blocked": False,
        "sheet": str(ws.Name),
        "address": _addr(rng),
        "cells_written": nrows * ncols,
        "used_formula_mode": has_formula,
    }


def _excel_clear_range_sync(
    sheet: str | int,
    range_addr: str,
    mode: str = "contents",
    workbook_name: str | None = None,
) -> dict[str, Any]:
    _, wb = _get_excel_and_wb(workbook_name)
    ws = _get_sheet(wb, sheet)
    rng = ws.Range(range_addr)
    m = mode.strip().lower()
    if m == "contents":
        rng.ClearContents()
    elif m == "formats":
        rng.ClearFormats()
    elif m == "all":
        rng.Clear()
    else:
        raise ValueError("mode must be contents, formats, or all")
    return {"sheet": str(ws.Name), "address": range_addr, "mode": m}


def _excel_copy_to_sync(
    source_sheet: str | int,
    source_range: str,
    dest_sheet: str | int,
    dest_cell: str,
    paste_mode: str = "all",
    workbook_name: str | None = None,
) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    src_ws = _get_sheet(wb, source_sheet)
    dst_ws = _get_sheet(wb, dest_sheet)
    pm = _PASTE_MODES.get(paste_mode.strip().lower())
    if pm is None:
        raise ValueError("paste_mode must be all, values, formulas, or formats")
    src_ws.Range(source_range).Copy()
    try:
        dst_ws.Range(dest_cell).PasteSpecial(Paste=pm)
    finally:
        try:
            app.CutCopyMode = False
        except Exception:
            pass
    return {
        "source": f"{src_ws.Name}!{source_range}",
        "dest": f"{dst_ws.Name}!{dest_cell}",
        "paste_mode": paste_mode,
    }


def _excel_modify_sheet_structure_sync(
    sheet: str | int,
    action: str,
    target: str | int | None = None,
    count: int = 1,
    size: float | None = None,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    ws = _get_sheet(wb, sheet)
    act = action.strip().lower()
    cnt = max(1, int(count))

    if act == "insert_rows":
        start = int(target)
        ws.Rows(f"{start}:{start + cnt - 1}").Insert(Shift=XL_SHIFT_DOWN)
    elif act == "delete_rows":
        start = int(target)
        ws.Rows(f"{start}:{start + cnt - 1}").Delete(Shift=XL_SHIFT_UP)
    elif act == "insert_cols":
        col = str(target).upper()
        c_end = _num_to_col(_col_to_num(col) + cnt - 1)
        ws.Columns(f"{col}:{c_end}").Insert(Shift=XL_SHIFT_TO_RIGHT)
    elif act == "delete_cols":
        col = str(target).upper()
        c_end = _num_to_col(_col_to_num(col) + cnt - 1)
        ws.Columns(f"{col}:{c_end}").Delete(Shift=XL_SHIFT_TO_LEFT)
    elif act == "set_col_width":
        ws.Columns(str(target)).ColumnWidth = float(size)
    elif act == "set_row_height":
        ws.Rows(int(target)).RowHeight = float(size)
    elif act == "autofit":
        rng = ws.Range(str(target)) if target else ws.UsedRange
        rng.Columns.AutoFit()
        rng.Rows.AutoFit()
    elif act == "freeze_panes":
        ws.Activate()
        win = app.ActiveWindow
        win.FreezePanes = False
        if target:
            ws.Range(str(target)).Select()
            win.FreezePanes = True
    else:
        raise ValueError(f"Unsupported sheet structure action: {action}")

    return {"sheet": str(ws.Name), "action": act, "target": target}


def _excel_modify_workbook_structure_sync(
    action: str,
    sheet_name: str | None = None,
    new_name: str | None = None,
    after_sheet: str | int | None = None,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    act = action.strip().lower()

    if act == "add":
        if after_sheet is not None:
            ref = _get_sheet(wb, after_sheet)
            ws = wb.Worksheets.Add(None, ref)  # by position: pywin32 takes After= as Before
        else:
            ws = wb.Worksheets.Add(None, wb.Worksheets(wb.Worksheets.Count))
        if new_name:
            ws.Name = new_name
        return {"action": act, "sheet": str(ws.Name), "sheet_count": int(wb.Worksheets.Count)}

    ws = _get_sheet(wb, sheet_name)
    if act == "rename":
        if not new_name:
            raise ValueError("new_name is required for rename")
        ws.Name = new_name
        return {"action": act, "sheet": str(ws.Name)}
    if act == "delete":
        prev_alerts = app.DisplayAlerts
        try:
            app.DisplayAlerts = False
            ws.Delete()
        finally:
            app.DisplayAlerts = prev_alerts
        return {"action": act, "sheet_count": int(wb.Worksheets.Count)}
    if act == "copy":
        ws.Copy(None, ws)
        copied = wb.ActiveSheet
        if new_name:
            copied.Name = new_name
        return {"action": act, "sheet": str(copied.Name), "sheet_count": int(wb.Worksheets.Count)}
    if act == "activate":
        ws.Activate()
        return {"action": act, "active_sheet": str(ws.Name)}

    raise ValueError(f"Unsupported workbook structure action: {action}")


def _excel_manage_objects_sync(
    sheet: str | int,
    action: str = "list",
    chart_type: str = "column",
    data_range: str | None = None,
    dest_cell: str | None = None,
    rows: list[str] | None = None,
    columns: list[str] | None = None,
    values: list[dict[str, Any]] | None = None,
    title: str | None = None,
    left: float | None = None,
    top: float | None = None,
    width: float = 420,
    height: float = 260,
    name: str | None = None,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    _, wb = _get_excel_and_wb(workbook_name)
    ws = _get_sheet(wb, sheet)
    act = action.strip().lower()

    if act == "list":
        co_col = ws.ChartObjects()
        charts = [
            {"index": i - 1, "name": str(co_col(i).Name)}
            for i in range(1, int(co_col.Count) + 1)
        ]
        tables = [
            {"index": i - 1, "name": str(ws.ListObjects(i).Name), "range": _addr(ws.ListObjects(i).Range)}
            for i in range(1, int(ws.ListObjects.Count) + 1)
        ]
        pt_col = ws.PivotTables()
        pivots = [
            {"index": i - 1, "name": str(pt_col(i).Name)}
            for i in range(1, int(pt_col.Count) + 1)
        ]
        return {"sheet": str(ws.Name), "charts": charts, "tables": tables, "pivot_tables": pivots}

    if act == "add_chart":
        if not data_range:
            raise ValueError("data_range is required for add_chart")
        src = ws.Range(data_range)
        lx = float(left) if left is not None else float(src.Left + src.Width + 20)
        ty = float(top) if top is not None else float(src.Top)
        co = ws.ChartObjects().Add(lx, ty, float(width), float(height))
        if name:
            co.Name = name
        chart = co.Chart
        chart.ChartType = XL_CHART_TYPES.get(chart_type.strip().lower(), 51)
        chart.SetSourceData(src)
        if title:
            chart.HasTitle = True
            chart.ChartTitle.Text = title
        return {"action": act, "name": str(co.Name), "sheet": str(ws.Name)}

    if act == "delete_chart":
        if not name:
            raise ValueError("name is required for delete_chart")
        ws.ChartObjects(name).Delete()
        return {"action": act, "deleted": name}

    if act == "add_table":
        if not data_range:
            raise ValueError("data_range is required for add_table")
        lo = ws.ListObjects.Add(XL_SRC_RANGE, ws.Range(data_range), None, XL_YES)
        if name:
            lo.Name = name
        return {"action": act, "name": str(lo.Name), "range": data_range}

    if act == "add_pivot":
        if not data_range:
            raise ValueError("data_range is required for add_pivot")
        if "!" in data_range:
            src_sheet_name, src_addr = data_range.split("!", 1)
            src_ws = _get_sheet(wb, src_sheet_name.strip("'\""))
            src_rng = src_ws.Range(src_addr)
        else:
            src_rng = ws.Range(data_range)
        dst = ws.Range(dest_cell or "F1")
        pt_name = name or f"PivotTable{int(ws.PivotTables().Count) + 1}"
        cache = wb.PivotCaches().Create(SourceType=XL_DATABASE, SourceData=src_rng)
        pt = cache.CreatePivotTable(TableDestination=dst, TableName=pt_name)
        for field_name in rows or []:
            pf = pt.PivotFields(field_name)
            pf.Orientation = XL_ROW_FIELD
        for field_name in columns or []:
            pf = pt.PivotFields(field_name)
            pf.Orientation = XL_COL_FIELD
        for v in values or []:
            field_name = v.get("field")
            if not field_name:
                continue
            summ = XL_SUMMARIZE_MAP.get(str(v.get("summarize_by", "sum")).lower(), -4157)
            df = pt.AddDataField(pt.PivotFields(field_name))
            df.Function = summ
        return {"action": act, "name": str(pt.Name), "sheet": str(ws.Name), "dest_cell": _addr(dst)}

    if act == "delete_pivot":
        if not name:
            raise ValueError("name is required for delete_pivot")
        ws.PivotTables(name).TableRange2.Clear()
        return {"action": act, "deleted": name}

    raise ValueError(f"Unsupported object action: {action}")


def _excel_manage_cells_sync(
    sheet: str | int,
    range_addr: str,
    action: str,
    operator: str | None = None,
    formula1: str | int | float | None = None,
    formula2: str | int | float | None = None,
    fill_color: str | None = None,
    color: str | None = None,
    bold: bool | None = None,
    options: list[str] | None = None,
    min_val: float | None = None,
    max_val: float | None = None,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    ws = _get_sheet(wb, sheet)
    rng = ws.Range(range_addr)
    act = action.strip().lower()

    if act == "merge":
        prev_alerts = app.DisplayAlerts
        try:
            app.DisplayAlerts = False
            rng.Merge()
        finally:
            app.DisplayAlerts = prev_alerts
        return {"sheet": str(ws.Name), "address": _addr(rng), "action": "merge"}

    if act == "unmerge":
        rng.UnMerge()
        return {"sheet": str(ws.Name), "address": _addr(rng), "action": "unmerge"}

    if act == "clear_conditional_formats":
        rng.FormatConditions.Delete()
        return {"sheet": str(ws.Name), "address": _addr(rng), "action": act}

    if act == "conditional_format":
        op_key = (operator or "gt").strip().lower()
        op_code = XL_CF_OPS.get(op_key)
        if op_code is None:
            raise ValueError(f"Unsupported operator: {operator}. Use between/eq/ne/gt/lt/ge/le.")
        if formula1 is None:
            raise ValueError("formula1 is required for conditional_format")
        if op_key == "between":
            fc = rng.FormatConditions.Add(XL_CELL_VALUE, op_code, str(formula1), str(formula2 or formula1))
        else:
            fc = rng.FormatConditions.Add(XL_CELL_VALUE, op_code, str(formula1))
        if fill_color:
            fc.Interior.Color = hex_to_bgr(fill_color)
        if color:
            fc.Font.Color = hex_to_bgr(color)
        if bold is not None:
            fc.Font.Bold = bool(bold)
        return {"sheet": str(ws.Name), "address": _addr(rng), "action": act, "operator": op_key}

    if act == "data_validation":
        rng.Validation.Delete()
        if options:
            rng.Validation.Add(
                Type=XL_VALIDATE_LIST,
                AlertStyle=XL_ALERT_STOP,
                Operator=XL_BETWEEN,
                Formula1=",".join(str(x) for x in options),
            )
            return {"sheet": str(ws.Name), "address": _addr(rng), "action": act, "type": "list"}
        if min_val is not None and max_val is not None:
            rng.Validation.Add(
                Type=XL_VALIDATE_DECIMAL,
                AlertStyle=XL_ALERT_STOP,
                Operator=XL_BETWEEN,
                Formula1=str(min_val),
                Formula2=str(max_val),
            )
            return {"sheet": str(ws.Name), "address": _addr(rng), "action": act, "type": "decimal"}
        raise ValueError("Provide options (for dropdown list) or min_val/max_val (for numeric range)")

    raise ValueError(f"Unsupported cell action: {action}")


def _excel_import_csv_sync(
    csv_path: str,
    sheet: str | int,
    start_cell: str = "A1",
    allow_overwrite: bool = False,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    path = safe_resolve_path(csv_path, must_exist=True)
    raw = path.read_text(encoding="utf-8-sig")
    reader = csv.reader(io.StringIO(raw))
    rows = [[_coerce_csv_value(c) for c in row] for row in reader]
    if not rows:
        raise ValueError("CSV file is empty")
    return _excel_set_cell_range_sync(
        sheet=sheet,
        start_cell=start_cell,
        values=rows,
        allow_overwrite=allow_overwrite,
        workbook_name=workbook_name,
    )


def _excel_screenshot_sync(
    sheet: str | int | None = None,
    range_addr: str | None = None,
    pages: str = "1",
    fit_to_one_page: bool | None = None,
    include_headers: bool = True,
    dpi: int = 150,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    _, wb = _get_excel_and_wb(workbook_name)
    ws = _get_sheet(wb, sheet)
    prev_print_area = None
    prev_fit_wide = None
    prev_fit_tall = None
    prev_zoom = None
    prev_headings = None
    fit_one = (
        bool(fit_to_one_page)
        if fit_to_one_page is not None
        else (bool(range_addr) or str(pages).strip() == "1")
    )
    pages_spec = None if str(pages).strip().lower() == "all" else str(pages)
    try:
        ps = ws.PageSetup
        if range_addr:
            prev_print_area = ps.PrintArea
            ps.PrintArea = ws.Range(range_addr).Address
        prev_headings = ps.PrintHeadings
        ps.PrintHeadings = bool(include_headers)
        prev_zoom = ps.Zoom
        prev_fit_wide = ps.FitToPagesWide
        prev_fit_tall = ps.FitToPagesTall
        if fit_one:
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = 1

        with tempfile.TemporaryDirectory() as tmpdir:
            pdf_path = os.path.abspath(str(Path(tmpdir) / "excel_export.pdf"))
            ws.ExportAsFixedFormat(XL_TYPE_PDF, pdf_path)
            rendered = render_pdf_pages_to_pngs(
                pdf_path,
                pages=pages_spec,
                dpi=dpi,
                prefix="excel",
                include_base64=True,
            )
    finally:
        try:
            ps = ws.PageSetup
            if prev_print_area is not None:
                ps.PrintArea = prev_print_area
            if prev_headings is not None:
                ps.PrintHeadings = prev_headings
            if prev_zoom is not None:
                ps.Zoom = prev_zoom
            if prev_fit_wide is not None:
                ps.FitToPagesWide = prev_fit_wide
            if prev_fit_tall is not None:
                ps.FitToPagesTall = prev_fit_tall
        except Exception:
            pass
    return {"workbook": wb.Name, "sheet": str(ws.Name), **rendered}


# Public COM-thread-safe wrappers
def excel_open_or_new(path: str | None = None) -> dict[str, Any]:
    return run_com(_excel_open_or_new_sync, path=path)


def excel_get_info(workbook_name: str | None = None) -> dict[str, Any]:
    return run_com(_excel_get_info_sync, workbook_name=workbook_name)


def excel_get_cell_ranges(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_get_cell_ranges_sync, **kwargs)


def excel_get_range_as_csv(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_get_range_as_csv_sync, **kwargs)


def excel_search_data(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_search_data_sync, **kwargs)


def excel_set_cell_range(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_set_cell_range_sync, **kwargs)


def excel_clear_range(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_clear_range_sync, **kwargs)


def excel_copy_to(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_copy_to_sync, **kwargs)


def excel_modify_sheet_structure(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_modify_sheet_structure_sync, **kwargs)


def excel_modify_workbook_structure(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_modify_workbook_structure_sync, **kwargs)


def excel_manage_objects(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_manage_objects_sync, **kwargs)


def excel_manage_cells(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_manage_cells_sync, **kwargs)


def excel_import_csv(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_import_csv_sync, **kwargs)


def excel_screenshot(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_screenshot_sync, **kwargs)
