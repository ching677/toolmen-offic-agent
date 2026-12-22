"""Excel sorting, filtering and duplicate removal."""

from __future__ import annotations

import datetime as dt
import re
from typing import Any, Callable

from ..com_worker import run_com
from .common import pywintypes, serialize_com_value
from .excel import _addr, _col_to_num, _get_excel_and_wb, _get_sheet, _num_to_col
from .schema import tool

XL_VISIBLE = 12
_GENERAL = ("General", "G/通用格式")  # Chinese Excel may give the local name
XL_PASTE_VALUES_AND_FORMATS = 12
XL_AND, XL_OR, XL_FILTER_VALUES = 1, 2, 7
_RANKED = {"top": 3, "bottom": 4, "top_percent": 5, "bottom_percent": 6}
_COMPARE = {"gt": ">", "ge": ">=", "lt": "<", "le": "<="}
_TEXT_OPS = {"contains": "=*{}*", "not_contains": "<>*{}*", "begins_with": "={}*", "ends_with": "=*{}"}
_FILTER_OPS = ["in", "eq", "ne", *_COMPARE, "between", *_TEXT_OPS, *_RANKED, "blank", "not_blank"]
_OP_NAMES = {0: None, XL_AND: "and", XL_OR: "or", 7: "in", 8: "cell_color", 9: "font_color", 10: "icon", 11: "dynamic",
             **{v: k for k, v in _RANKED.items()}}


def _sheet(wb: Any, sheet: Any) -> Any:
    """Like _get_sheet, but a sheet really named "2024" wins over reading that as an index."""
    if isinstance(sheet, str) and sheet.strip():
        for i in range(1, wb.Worksheets.Count + 1):
            if str(wb.Worksheets(i).Name).lower() == sheet.strip().lower():
                return wb.Worksheets(i)
    try:
        ws = _get_sheet(wb, sheet)
        ws.UsedRange  # a chart sheet has no cells
        return ws
    except Exception as exc:
        names = [str(wb.Worksheets(i).Name) for i in range(1, wb.Worksheets.Count + 1)]
        raise ValueError(f"Worksheet not found: {sheet!r}. Worksheets: {names}") from exc


def _tables(ws: Any) -> list[Any]:
    return [ws.ListObjects(i) for i in range(1, int(ws.ListObjects.Count) + 1)]


def _grid(val: Any) -> list[list[Any]]:
    """Raw 2D values, with dates and errors left as Excel gave them."""
    return [list(row) for row in val] if isinstance(val, tuple) else [[val]]


def _find_table(wb: Any, table: str, sheet: Any = None) -> Any:
    sheets = [_sheet(wb, sheet)] if sheet not in (None, "") else [wb.Worksheets(i) for i in range(1, wb.Worksheets.Count + 1)]
    names = []
    for ws in sheets:
        for lo in _tables(ws):
            if str(lo.Name).lower() == table.strip().lower():
                return lo
            names.append(str(lo.Name))
    raise ValueError(f"Excel table not found: {table!r}. Tables: {names}")


def _target(app: Any, wb: Any, sheet: Any, range_addr: str | None, table: str | None) -> tuple[Any, Any, Any]:
    """(worksheet, full range including any header but no totals row, table or None)."""
    if table:
        if range_addr:
            raise ValueError("Give either table or range_addr, not both")
        lo = _find_table(wb, table, sheet)
    else:
        ws = _sheet(wb, sheet)
        if not range_addr:
            raise ValueError(f"Give range_addr or table. Tables on '{ws.Name}': {[str(t.Name) for t in _tables(ws)]}")
        try:
            rng = ws.Range(range_addr)
        except Exception as exc:
            raise ValueError(f"Invalid range: {range_addr}") from exc
        if int(rng.Areas.Count) > 1:
            raise ValueError("range_addr must be one block of cells")
        lo = None
        if int(rng.CountLarge) == 1:
            lo = rng.ListObject
            rng = rng.CurrentRegion
        else:
            rng = app.Intersect(rng, ws.UsedRange)
            if rng is None:
                raise ValueError(f"{range_addr} on '{ws.Name}' is empty")
        if lo is None:
            for cand in _tables(ws):
                if app.Intersect(rng, cand.Range) is None:
                    continue
                if _addr(rng) not in (_addr(cand.Range), _addr(_table_range(cand))):
                    raise ValueError(f"{_addr(rng)} overlaps table '{cand.Name}' ({_addr(cand.Range)}); pass table='{cand.Name}' instead")
                lo = cand
    if lo is not None:
        if lo.DataBodyRange is None:
            raise ValueError(f"Table '{lo.Name}' has no data rows")
        return lo.Parent, _table_range(lo), lo
    return ws, rng, None


def _rows(rng: Any, skip: int, count: int) -> Any:
    """count rows of rng after skipping some. Offset/Resize take no arguments over late-bound COM."""
    ws, top, left = rng.Parent, int(rng.Row) + skip, int(rng.Column)
    return ws.Range(ws.Cells(top, left), ws.Cells(top + count - 1, left + int(rng.Columns.Count) - 1))


def _table_range(lo: Any) -> Any:
    rng = lo.Range
    return _rows(rng, 0, int(rng.Rows.Count) - 1) if lo.ShowTotals else rng


def _body(rng: Any, has_header: bool) -> Any:
    rows = int(rng.Rows.Count)
    if rows - int(has_header) < 1:
        raise ValueError(f"{_addr(rng)} has no data rows")
    return _rows(rng, 1, rows - 1) if has_header else rng


def _label(v: Any) -> str:
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return "" if v is None else str(v).strip()


def _headers(rng: Any) -> list[str]:
    return [_label(v) for v in _grid(rng.Rows(1).Value)[0]]


def _column(rng: Any, headers: list[str] | None, col: Any) -> int:
    """1-based position inside rng of a header name (tried first) or a sheet column letter."""
    want = _label(col)
    hits = [i for i, h in enumerate(headers or [], 1) if h and h.casefold() == want.casefold()]
    if len(hits) > 1:
        first = int(rng.Column)
        raise ValueError(f"Header {want!r} appears in columns {[_num_to_col(first + i - 1) for i in hits]}; use the column letter")
    if hits:
        return hits[0]
    if re.fullmatch(r"\$?[A-Za-z]{1,3}", want):
        pos = _col_to_num(want.lstrip("$")) - int(rng.Column) + 1
        if 1 <= pos <= int(rng.Columns.Count):
            return pos
    raise ValueError(f"Column {want!r} is not a header or a column letter in {_addr(rng)}. Headers: {headers or 'none (has_header is false)'}")


def _visible(rng: Any) -> Any:
    """Visible cells of one visible column of rng."""
    for i in range(1, int(rng.Columns.Count) + 1):
        if not rng.Columns(i).Hidden:
            return rng.Columns(i).SpecialCells(XL_VISIBLE)
    raise ValueError(f"Every column of {_addr(rng)} is hidden")


def _visible_count(rng: Any) -> int:
    if int(rng.Rows.Count) == 1:  # SpecialCells on one cell looks at the whole sheet
        return 0 if rng.EntireRow.Hidden else 1
    try:
        return int(_visible(rng).Count)
    except pywintypes.com_error:  # no visible cells
        return 0


def _check_editable(ws: Any, rng: Any, lo: Any, allow_split_rows: bool) -> None:
    if ws.ProtectContents:
        raise ValueError(f"Sheet '{ws.Name}' is protected")
    if rng.MergeCells is not False:
        raise ValueError(f"{_addr(rng)} contains merged cells; unmerge them first")
    if rng.HasArray is not False:
        raise ValueError(f"{_addr(rng)} contains array formulas, which cannot be moved")
    if _visible_count(rng) != int(rng.Rows.Count):  # EntireRow.Hidden says False for a mix
        raise ValueError(f"{_addr(rng)} has hidden or filtered-out rows; clear the filter (excel_filter clear) or unhide them first")
    if lo is not None or allow_split_rows:
        return
    first, last = int(rng.Column), int(rng.Column) + int(rng.Columns.Count) - 1
    top, bottom = int(rng.Row), int(rng.Row) + int(rng.Rows.Count) - 1

    def used(col: int) -> bool:
        return bool(ws.Application.WorksheetFunction.CountA(ws.Range(ws.Cells(top, col), ws.Cells(bottom, col))))

    if first > 1 and used(first - 1):
        beside = _num_to_col(first - 1)
    elif last < 16384 and used(last + 1):
        beside = _num_to_col(last + 1)
    else:
        return
    raise ValueError(
        f"Column {beside} next to {_addr(rng)} also has data in these rows, so its cells would no longer match. "
        "Include it in range_addr, or set allow_split_rows=true if it is unrelated."
    )


def _formula_warnings(body: Any) -> list[str]:
    if body.HasFormula is False:
        return []
    formulas = [f for row in _grid(body.FormulaR1C1) for f in row if isinstance(f, str) and f.startswith("=")]
    # RC and RC[n] stay on the row; anything with another row, a whole column or another sheet may change meaning.
    moving = [f for f in formulas if re.search(r"R\[-?\d+\]|(?<![A-Za-z])R\d+|(?<![A-Za-z\]\d])C(?:\d|\[)|!", re.sub(r'"(?:[^"]|"")*"', "", f))]
    if not moving:
        return [f"{len(formulas)} formula cells move with their rows; they only use their own row, so they stay correct."]
    return [f"{len(moving)} of {len(formulas)} formula cells refer to other rows or sheets (e.g. {moving[0]} in R1C1 form); check their results."]


def _need_header_flag(has_header: bool | None, lo: Any) -> bool:
    if lo is not None:
        return True
    if has_header is None:
        raise ValueError("has_header is required for a plain range: true if its first row holds column names")
    return bool(has_header)


# --- sort -------------------------------------------------------------------------------------------

def _excel_sort_sync(
    keys: list[dict[str, Any]],
    sheet: str | int | None = None,
    range_addr: str | None = None,
    table: str | None = None,
    has_header: bool | None = None,
    match_case: bool = False,
    allow_split_rows: bool = False,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    ws, rng, lo = _target(app, wb, sheet, range_addr, table)
    header = _need_header_flag(has_header, lo)
    body = _body(rng, header)
    headers = _headers(rng) if header else None
    if not keys:
        raise ValueError("keys must name at least one column")
    if len(keys) > 64:
        raise ValueError("Excel sorts by at most 64 keys")
    order: list[tuple[int, bool]] = []
    for k in keys:
        k = k if isinstance(k, dict) else {"column": k}
        how = str(k.get("order", "asc")).lower()
        if how not in ("asc", "ascending", "desc", "descending"):
            raise ValueError(f"order must be asc or desc, not {how!r}")
        pos = _column(rng, headers, k.get("column"))
        if pos in [p for p, _ in order]:
            raise ValueError(f"Column {k.get('column')!r} is used twice in keys")
        order.append((pos, how.startswith("desc")))
    _check_editable(ws, rng, lo, allow_split_rows)

    warnings = _formula_warnings(body)
    for pos, _ in order:
        col = [r[0] for r in _grid(body.Columns(pos).Value2)]
        text_numbers = sum(isinstance(v, str) and bool(re.fullmatch(r"\s*-?[\d,]+(\.\d+)?\s*", v)) for v in col)
        if text_numbers and any(isinstance(v, float) for v in col):
            warnings.append(f"Column {_num_to_col(int(rng.Column) + pos - 1)} has {text_numbers} numbers stored as text; Excel puts them after real numbers.")

    sorter = lo.Sort if lo is not None else ws.Sort
    sorter.SortFields.Clear()
    for pos, desc in order:
        sorter.SortFields.Add(Key=body.Columns(pos), SortOn=0, Order=2 if desc else 1, DataOption=0)
    if lo is None:
        sorter.SetRange(rng)
    sorter.Header = 1 if header else 2
    sorter.MatchCase = bool(match_case)
    sorter.Orientation = 1
    sorter.Apply()
    result: dict[str, Any] = {
        "sheet": str(ws.Name),
        "range": _addr(rng),
        "rows_sorted": int(body.Rows.Count),
        "keys": [{"column": _num_to_col(int(rng.Column) + p - 1), "header": headers[p - 1] if headers else None, "order": "desc" if d else "asc"} for p, d in order],
    }
    if lo is not None:
        result["table"] = str(lo.Name)
    if warnings:
        result["warnings"] = warnings
    return result


# --- filter -----------------------------------------------------------------------------------------

def _escape(s: str) -> str:
    return re.sub(r"([~*?])", r"~\1", s)


def _as_date(v: Any) -> dt.datetime | None:
    if isinstance(v, str):
        m = re.fullmatch(r"\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T ](\d{1,2}):(\d{2})(?::(\d{2}))?)?\s*", v)
        if m:
            try:
                return dt.datetime(*(int(g or 0) for g in m.groups()))
            except ValueError:
                return None
    return None


def _as_number(v: Any) -> float | None:
    if isinstance(v, bool) or v is None:
        return None
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        return None


def _num_text(n: float) -> str:
    return f"{n:.15g}"


def _bound(wb: Any, v: Any) -> tuple[float, bool]:
    """(number, is a date without time) for a comparison value; dates become Excel serial numbers."""
    d = _as_date(v)
    if d is not None:
        serial = (d - dt.datetime(1899, 12, 30)).total_seconds() / 86400 - (1462 if wb.Date1904 else 0)
        return serial, d.time() == dt.time() and ":" not in str(v)
    n = _as_number(v)
    if n is None:
        raise ValueError(f"{v!r} is not a number or a date (YYYY-MM-DD)")
    return n, False


def _compare(wb: Any, op: str, v: Any) -> str:
    n, whole_day = _bound(wb, v)
    if whole_day and op in ("gt", "le"):  # after / up to the end of that day
        return (">=" if op == "gt" else "<") + _num_text(n + 1)
    return _COMPARE[op] + _num_text(n)


def _same(cell: Any, want: Any) -> bool:
    if want is None or want == "":
        return cell is None or cell == ""
    if isinstance(cell, bool) or isinstance(want, bool):
        return str(cell).lower() == str(want).lower()
    if isinstance(cell, dt.datetime):
        d = _as_date(want)
        if d is None:
            return False
        c = dt.datetime(cell.year, cell.month, cell.day, cell.hour, cell.minute, cell.second)
        return c == d if ":" in str(want) else c.date() == d.date()
    if isinstance(cell, str):
        return cell.strip().casefold() == _label(want).casefold()
    if cell is None:
        return False
    n = _as_number(want)
    return n is not None and float(cell) == n


def _match_values(wb: Any, col: Any, wants: list[Any]) -> tuple[tuple[Any, ...], list[Any], set[int]]:
    """AutoFilter arguments that keep the wanted values, values not present, and the matching positions.

    Excel's value list compares the text a cell shows, so "1000" would miss a cell showing "1,000".
    """
    cells = [r[0] for r in _grid(col.Value)]
    rows: set[int] = set()
    missing: list[Any] = []
    for w in wants:
        hit = {i for i, c in enumerate(cells) if _same(c, w)}
        if not hit:
            missing.append(w)
        rows |= hit
    numbers = {float(cells[i]) if not isinstance(cells[i], dt.datetime) else None for i in rows if cells[i] not in (None, "") and not isinstance(cells[i], (str, bool))}
    plain = all(cells[i] not in (None, "") and not isinstance(cells[i], (str, bool, dt.datetime)) for i in rows)
    if len(numbers) == 1 and plain and None not in numbers:
        n = _num_text(numbers.pop())
        return (f">={n}", XL_AND, f"<={n}"), missing, rows
    shown: dict[str, None] = {}
    seen: set[Any] = set()
    uniform = col.NumberFormat is not None
    for i in sorted(rows):
        c = cells[i]
        if c is None or c == "":
            shown["="] = None
            continue
        if isinstance(c, str):
            shown[_escape(c)] = None
            continue
        if uniform and c in seen:
            continue
        seen.add(c)
        cell = col.Cells(i + 1, 1)
        text = str(cell.Text)
        # A narrow column shows ### or fewer digits, but the list still compares the full text.
        if set(text) == {"#"} or (str(cell.NumberFormat) in _GENERAL and not isinstance(c, (bool, dt.datetime))):
            text = str(wb.Application.WorksheetFunction.Text(cell.Value2, cell.NumberFormatLocal))
        shown[text] = None
    return (list(shown) or [_escape(_label(w)) for w in wants], XL_FILTER_VALUES), missing, rows


def _criteria(wb: Any, col: Any, item: dict[str, Any]) -> tuple[tuple[Any, ...], dict[str, Any]]:
    op = str(item.get("op") or ("in" if isinstance(item.get("value"), list) else "eq")).lower()
    v = item.get("value")
    if op not in _FILTER_OPS:
        raise ValueError(f"Unsupported op {op!r}. Use one of {_FILTER_OPS}")
    if op == "blank":
        return ("=",), {}
    if op == "not_blank":
        return ("<>",), {}
    if v is None or v == [] or (v == "" and op not in ("eq", "ne", "in")):
        raise ValueError(f"op {op!r} needs a value")
    if op == "in" or op == "eq":
        wants = v if isinstance(v, list) else [v]
        args, missing, rows = _match_values(wb, col, wants)
        return args, {"not_found": missing, "rows": rows}
    if op == "between":
        if not isinstance(v, list) or len(v) != 2:
            raise ValueError("op 'between' needs value: [low, high]")
        if _bound(wb, v[0])[0] > _bound(wb, v[1])[0]:
            raise ValueError("between: low is larger than high")
        return (_compare(wb, "ge", v[0]), XL_AND, _compare(wb, "le", v[1])), {}
    if isinstance(v, list):
        raise ValueError(f"op {op!r} takes one value")
    if op == "ne":
        if v == "":
            return ("<>",), {}
        n, whole_day = _bound(wb, v) if _as_date(v) or _as_number(v) is not None else (None, False)
        if whole_day:
            return (f"<{_num_text(n)}", XL_OR, f">={_num_text(n + 1)}"), {}
        return ("<>" + (_num_text(n) if n is not None else _escape(str(v))),), {}
    if op in _COMPARE:
        return (_compare(wb, op, v),), {}
    if op in _RANKED:
        n = _as_number(v)
        if n is None or not n.is_integer() or not 1 <= n <= (100 if op.endswith("percent") else 500):
            raise ValueError(f"op {op!r} needs a whole number from 1 to {100 if op.endswith('percent') else 500}")
        return (str(int(n)), _RANKED[op]), {}
    extra: dict[str, Any] = {}
    if any(isinstance(r[0], float) for r in _grid(col.Value2)):
        extra["note"] = f"{op} only looks at text cells; numbers and dates in this column never contain text"
    return (_TEXT_OPS[op].format(_escape(str(v))),), extra


def _filter_state(ws: Any, af: Any, lo: Any) -> dict[str, Any]:
    rng = _table_range(lo) if lo is not None else af.Range
    total = int(rng.Rows.Count) - 1
    out: dict[str, Any] = {"sheet": str(ws.Name), "range": _addr(rng)}
    if lo is not None:
        out["table"] = str(lo.Name)
    out["total_rows"] = total
    out["visible_rows"] = max(0, _visible_count(rng) - 1)
    conditions = []
    if af is not None:
        headers = _headers(rng)
        for i in range(1, int(af.Filters.Count) + 1):
            f = af.Filters(i)
            if not f.On:
                continue
            code = int(f.Operator or 0)
            entry: dict[str, Any] = {"column": _num_to_col(int(rng.Column) + i - 1), "header": headers[i - 1]}
            if _OP_NAMES.get(code, code):
                entry["op"] = _OP_NAMES.get(code, code)
            values = []
            for attr in ("Criteria1", "Criteria2") if code < 8 else ():
                try:
                    c = getattr(f, attr)
                except Exception:
                    continue  # Criteria2 is absent, or a date tree Excel does not expose
                values += list(c) if isinstance(c, tuple) else [c]
            values = [serialize_com_value(v) for v in values if v is not None]
            entry["criteria"] = values[:50]
            if len(values) > 50:
                entry["criteria_total"] = len(values)
            conditions.append(entry)
    out["conditions"] = conditions
    return out


def _sheet_filters(ws: Any) -> list[tuple[Any, Any]]:
    found = [(ws.AutoFilter, None)] if ws.AutoFilterMode else []
    return found + [(lo.AutoFilter, lo) for lo in _tables(ws) if lo.ShowAutoFilter and lo.DataBodyRange is not None]


def _excel_filter_sync(
    action: str = "read",
    sheet: str | int | None = None,
    range_addr: str | None = None,
    table: str | None = None,
    filters: list[dict[str, Any]] | None = None,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    act = action.strip().lower()
    if act not in ("read", "apply", "clear"):
        raise ValueError(f"Unsupported filter action: {action}. Use read, apply or clear.")

    if act in ("read", "clear"):
        if table:
            lo = _find_table(wb, table, sheet)
            ws, found = lo.Parent, [(lo.AutoFilter, lo)] if lo.ShowAutoFilter else []
        else:
            ws = _sheet(wb, sheet)
            found = _sheet_filters(ws)
            if range_addr:
                area = ws.Range(range_addr)
                found = [(af, lo) for af, lo in found if app.Intersect(area, af.Range) is not None]
        if act == "clear":
            if ws.ProtectContents:
                raise ValueError(f"Sheet '{ws.Name}' is protected")
            for af, _ in found:
                if af.FilterMode:
                    af.ShowAllData()
            if not table and not range_addr and ws.FilterMode:
                ws.ShowAllData()  # an advanced filter leaves no AutoFilter object
        return {"action": act, "sheet": str(ws.Name), "filters": [_filter_state(ws, af, lo) for af, lo in found]}

    if not filters:
        raise ValueError("filters is required for apply")
    if not table and not range_addr:
        ws = _sheet(wb, sheet)
        found = _sheet_filters(ws)
        if len(found) == 1:
            range_addr = _addr(_table_range(found[0][1]) if found[0][1] is not None else found[0][0].Range)
            sheet = str(ws.Name)
    ws, rng, lo = _target(app, wb, sheet, range_addr, table)
    if ws.ProtectContents:
        raise ValueError(f"Sheet '{ws.Name}' is protected")
    body = _body(rng, True)
    headers = _headers(rng)
    warnings: list[str] = []
    if body.MergeCells is not False:
        warnings.append("The range has merged cells; only their first row is filtered by value.")
    plan: list[tuple[int, tuple[Any, ...], set[int] | None]] = []
    for item in filters:
        pos = _column(rng, headers, item.get("column"))
        name = headers[pos - 1] or _num_to_col(int(rng.Column) + pos - 1)
        if pos in [p for p, _, _ in plan]:
            raise ValueError(f"Column {name!r} appears twice in filters; use between or in for two conditions")
        try:
            args, extra = _criteria(wb, body.Columns(pos), item)
        except ValueError as exc:
            raise ValueError(f"Filter on {name!r}: {exc}") from None
        if extra.get("not_found"):
            warnings.append(f"Not found in {name!r}: {extra['not_found'][:20]}")
        if extra.get("note"):
            warnings.append(f"{name!r}: {extra['note']}")
        plan.append((pos, args, extra.get("rows")))

    if lo is not None:
        lo.ShowAutoFilter = True
        if lo.AutoFilter.FilterMode:
            lo.AutoFilter.ShowAllData()
    elif ws.AutoFilterMode:
        old = _addr(ws.AutoFilter.Range)
        if old != _addr(rng):
            warnings.append(f"Replaced the filter that was on {old}.")
        ws.AutoFilterMode = False
    for pos, args, _ in plan:
        (lo.Range if lo is not None else rng).AutoFilter(pos, *args)

    result = {"action": act, **_filter_state(ws, lo.AutoFilter if lo is not None else ws.AutoFilter, lo)}
    expected = [rows for _, _, rows in plan if rows is not None]
    if expected:
        shown = _visible(rng)
        if int(shown.Areas.Count) <= 2000:
            first = int(body.Row)
            visible = {int(a.Row) + i - first for a in (shown.Areas(k) for k in range(1, int(shown.Areas.Count) + 1)) for i in range(int(a.Rows.Count))} - {-1}
            allowed = set.intersection(*expected)
            if visible - allowed or (len(expected) == len(plan) and visible != allowed):
                warnings.append("Excel's value list matched other rows than the requested values; check the visible rows.")
    if warnings:
        result["warnings"] = warnings
    return result


# --- remove duplicates ------------------------------------------------------------------------------

def _kept_positions(app: Any, body: Any, positions: list[int]) -> list[int]:
    """0-based rows Excel would keep, found by running RemoveDuplicates on a scratch copy of the key columns.

    Excel's own rule (letter case, number formats, text against numbers) is not worth imitating.
    """
    window = app.ActiveWindow
    updating, alerts = app.ScreenUpdating, app.DisplayAlerts
    rows, scratch = int(body.Rows.Count), None
    app.ScreenUpdating = False
    try:
        scratch = app.Workbooks.Add()
        ws = scratch.Worksheets(1)
        for i, pos in enumerate(positions, 1):
            src = body.Columns(pos)
            if src.HasFormula is False:
                src.Copy(ws.Cells(1, i))
            else:
                src.Copy()
                ws.Cells(1, i).PasteSpecial(XL_PASTE_VALUES_AND_FORMATS)
                app.CutCopyMode = False
        n = len(positions)
        index = ws.Range(ws.Cells(1, n + 1), ws.Cells(rows, n + 1))
        index.Value = tuple((float(i),) for i in range(rows))
        ws.Range(ws.Cells(1, 1), ws.Cells(rows, n + 1)).RemoveDuplicates(list(range(1, n + 1)), 2)
        return [int(r[0]) for r in _grid(index.Value) if r[0] is not None]
    finally:
        app.DisplayAlerts = False
        if scratch is not None:
            scratch.Close(False)
        app.DisplayAlerts = alerts
        if window is not None:
            window.Activate()
        app.ScreenUpdating = updating


def _row_key(row: list[Any]) -> tuple[str, ...]:
    return tuple(str(v).casefold() for v in row)


def _excel_remove_duplicates_sync(
    sheet: str | int | None = None,
    range_addr: str | None = None,
    table: str | None = None,
    columns: list[str] | None = None,
    has_header: bool | None = None,
    dry_run: bool = False,
    allow_split_rows: bool = False,
    max_results: int = 50,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    ws, rng, lo = _target(app, wb, sheet, range_addr, table)
    header = _need_header_flag(has_header, lo)
    body = _body(rng, header)
    headers = _headers(rng) if header else None
    positions = [_column(rng, headers, c) for c in columns] if columns else list(range(1, int(rng.Columns.Count) + 1))
    positions = list(dict.fromkeys(positions))
    _check_editable(ws, rng, lo, allow_split_rows)

    total, first = int(body.Rows.Count), int(body.Row)
    kept = _kept_positions(app, body, positions)
    gone = sorted(set(range(total)) - set(kept))
    values = _grid(body.Value)
    keys = [[r[p - 1] for p in positions] for r in values]
    origin: dict[tuple[str, ...], int] = {}
    for i in kept:
        origin.setdefault(_row_key(keys[i]), i)
    listed = []
    for i in gone[:max(0, max_results)]:
        entry: dict[str, Any] = {"row": first + i, "key": [serialize_com_value(v) for v in keys[i]]}
        if _row_key(keys[i]) in origin:
            entry["same_as_row"] = first + origin[_row_key(keys[i])]
        listed.append(entry)
    result: dict[str, Any] = {
        "sheet": str(ws.Name),
        "range": _addr(rng),
        "columns": [headers[p - 1] if headers and headers[p - 1] else _num_to_col(int(rng.Column) + p - 1) for p in positions],
        "dry_run": bool(dry_run),
    }
    if lo is not None:
        result["table"] = str(lo.Name)
    warnings = _formula_warnings(body) if gone else []
    if not dry_run and gone:
        body.RemoveDuplicates(positions, 2)
        after = _body(_table_range(lo), True) if lo is not None else _rows(body, 0, len(kept))
        if lo is not None and int(after.Rows.Count) != len(kept):
            warnings.append(f"Expected {len(kept)} rows to remain but the table now has {int(after.Rows.Count)}.")
        elif [_row_key(r) for r in _grid(after.Columns(positions[0]).Value)] != [_row_key([keys[i][0]]) for i in kept]:
            warnings.append("The remaining rows differ from the preview; check the data.")
        result["range_after"] = _addr(_table_range(lo)) if lo is not None else _addr(_rows(rng, 0, len(kept) + int(header)))
    result["would_remove" if dry_run else "removed"] = len(gone)
    result["would_remain" if dry_run else "remaining"] = len(kept)
    result["duplicates"] = listed
    if len(gone) > len(listed):
        result["truncated"] = f"{len(listed)} of {len(gone)} duplicate rows listed"
    if warnings:
        result["warnings"] = warnings
    return result


# --- registration -----------------------------------------------------------------------------------

def excel_sort(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_sort_sync, **kwargs)


def excel_filter(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_filter_sync, **kwargs)


def excel_remove_duplicates(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_remove_duplicates_sync, **kwargs)


_WHERE: dict[str, Any] = {
    "sheet": {},
    "range_addr": {"type": "string"},
    "table": {"type": "string", "description": "Excel table name, instead of range_addr"},
}
_HAS_HEADER = {"type": "boolean", "description": "First row holds column names; required for a plain range"}
_SPLIT = {"type": "boolean", "default": False, "description": "Allow data in adjoining columns to stay behind"}

SCHEMAS: list[dict[str, Any]] = [
    tool(
        "excel_sort",
        "Sort a range or table by one or more columns, keeping rows intact.",
        {
            **_WHERE,
            "keys": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "column": {"type": "string", "description": "Header name or column letter"},
                        "order": {"type": "string", "enum": ["asc", "desc"], "default": "asc"},
                    },
                    "required": ["column"],
                },
            },
            "has_header": _HAS_HEADER,
            "match_case": {"type": "boolean", "default": False},
            "allow_split_rows": _SPLIT,
            "workbook_name": {"type": "string"},
        },
        ["keys"],
    ),
    tool(
        "excel_filter",
        "Read, apply or clear AutoFilter on a range (first row = headers) or table. Apply replaces the conditions already there.",
        {
            "action": {"type": "string", "enum": ["read", "apply", "clear"], "default": "read"},
            **_WHERE,
            "filters": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "column": {"type": "string", "description": "Header name or column letter"},
                        "op": {"type": "string", "enum": _FILTER_OPS},
                        "value": {"description": "List for in; [low, high] for between; count for top/bottom; dates as YYYY-MM-DD"},
                    },
                    "required": ["column", "op"],
                },
            },
            "workbook_name": {"type": "string"},
        },
    ),
    tool(
        "excel_remove_duplicates",
        "Delete rows that repeat in the chosen columns (default all), keeping the first. dry_run lists them without changing anything.",
        {
            **_WHERE,
            "columns": {"type": "array", "items": {"type": "string"}, "description": "Header names or column letters"},
            "has_header": _HAS_HEADER,
            "dry_run": {"type": "boolean", "default": False},
            "allow_split_rows": _SPLIT,
            "max_results": {"type": "integer", "default": 50},
            "workbook_name": {"type": "string"},
        },
    ),
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {
    "excel_sort": excel_sort,
    "excel_filter": excel_filter,
    "excel_remove_duplicates": excel_remove_duplicates,
}
READ_ONLY: set[str] = set()
