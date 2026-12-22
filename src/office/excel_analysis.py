"""Excel formula tracing, error diagnosis, and editing of existing charts and PivotTables."""

from __future__ import annotations

import inspect
import re
import time
from collections import defaultdict
from contextlib import contextmanager
from typing import Any, Callable, Iterator, NamedTuple

from ..com_worker import run_com
from .common import bgr_to_hex, hex_to_bgr, pywintypes
from .excel import _addr, _col_to_num, _get_excel_and_wb, _num_to_col
from .excel_data import _bound, _find_table, _grid, _label, _sheet, _tables
from .schema import tool

MAX_ROW, MAX_COL = 1048576, 16384
MAX_CELLS = 400_000  # cells read per call, over all sheets
MAX_FORMULAS = 300_000  # formulas parsed when looking for dependents
MAX_ERRORS = 3_000  # error cells followed to their root
TIME_LIMIT = 45.0  # seconds; the COM worker gives up on a call at 120

ERRORS = {
    -2146826288: ("#NULL!", "ranges that do not intersect"),
    -2146826281: ("#DIV/0!", "division by zero or an empty cell"),
    -2146826273: ("#VALUE!", "wrong type of value"),
    -2146826265: ("#REF!", "invalid reference"),
    -2146826259: ("#NAME?", "unknown name or function"),
    -2146826252: ("#NUM!", "invalid or too large number"),
    -2146826246: ("#N/A", "value not available"),
    -2146826245: ("#GETTING_DATA", "still loading"),
    -2146826243: ("#SPILL!", "no room for the array result"),
    -2146826242: ("#CONNECT!", "service connection failed"),
    -2146826241: ("#BLOCKED!", "blocked resource"),
    -2146826240: ("#UNKNOWN!", "unsupported data type"),
    -2146826239: ("#FIELD!", "missing data type field"),
    -2146826238: ("#CALC!", "calculation not supported, e.g. an empty array"),
}
DIV0, VALUE, REF, NAME, NUM, NA, NULL = -2146826281, -2146826273, -2146826265, -2146826259, -2146826252, -2146826246, -2146826288


def _is_error(v: Any) -> bool:
    return isinstance(v, int) and not isinstance(v, bool) and v in ERRORS  # real numbers arrive as float


def _show(v: Any) -> Any:
    if _is_error(v):
        return ERRORS[v][0]
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return int(v)
    return v[:200] if isinstance(v, str) else v


def _quoted(sheet: str) -> str:
    return sheet if re.fullmatch(r"[^\W\d]\w*", sheet) and not re.fullmatch(r"[A-Za-z]{1,3}\d+|[RrCc]", sheet) else "'" + sheet.replace("'", "''") + "'"


class Ref(NamedTuple):
    sheet: str
    r1: int
    c1: int
    r2: int
    c2: int

    @property
    def single(self) -> bool:
        return self.r1 == self.r2 and self.c1 == self.c2

    @property
    def local(self) -> str:
        a, b = _num_to_col(self.c1), _num_to_col(self.c2)
        if self.r1 == 1 and self.r2 == MAX_ROW:
            return f"{a}:{b}"
        if self.c1 == 1 and self.c2 == MAX_COL:
            return f"{self.r1}:{self.r2}"
        return f"{a}{self.r1}" if self.single else f"{a}{self.r1}:{b}{self.r2}"

    def __str__(self) -> str:
        return f"{_quoted(self.sheet)}!{self.local}"

    def has(self, r: int, c: int) -> bool:
        return self.r1 <= r <= self.r2 and self.c1 <= c <= self.c2


class Item(NamedTuple):
    """One thing a formula mentions. kind: ref, func, name (undefined), external or error."""

    kind: str
    text: str
    start: int
    end: int
    refs: tuple[Ref, ...] = ()
    structured: bool = False


class _Table(NamedTuple):
    ref: Ref
    headers: bool
    totals: bool
    columns: tuple[str, ...]


_CELL = r"\$?[A-Za-z]{1,3}\$?\d{1,7}"
_TOKEN = re.compile(
    rf"""
    (?P<str>"(?:[^"]|"")*")
  | (?P<err>\#(?:REF!(?:{_CELL}(?::{_CELL})?)?|DIV/0!|N/A|VALUE!|NAME\?|NUM!|NULL!|SPILL!|CALC!|FIELD!|GETTING_DATA))
  | (?P<sheet>'(?:[^']|'')+'!|(?:\[[^\[\]]+\])?[^\W\d][\w.]*(?::[^\W\d][\w.]*)?!)?
    (?:(?P<area>{_CELL}:{_CELL})(?![\w.(])
      |(?P<cols>\$?[A-Za-z]{{1,3}}:\$?[A-Za-z]{{1,3}})(?![\w.(])
      |(?P<rows>\$?\d{{1,7}}:\$?\d{{1,7}})(?![\w.])
      |(?P<cell>{_CELL})(?![\w.(!])
      |(?P<gone>\#REF!)
      |(?P<name>[^\W\d][\w.\\?]*|\\[\w.]+))
  | (?P<num>(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?)
  | (?P<this>\[)
    """,
    re.X,
)


def _bracket_end(s: str, i: int) -> int:
    """Index just past the bracket group opening at s[i]; ' escapes the next character."""
    depth = 0
    while i < len(s):
        if s[i] == "'":
            i += 1
        elif s[i] == "[":
            depth += 1
        elif s[i] == "]":
            depth -= 1
            if depth == 0:
                return i + 1
        i += 1
    return len(s)


class _Book:
    """Cached cells, names and tables of one workbook for the length of one call."""

    def __init__(self, app: Any, wb: Any) -> None:
        self.app, self.wb = app, wb
        self.sheets = [str(wb.Worksheets(i).Name) for i in range(1, int(wb.Worksheets.Count) + 1)]
        self._by_lower = {s.lower(): s for s in self.sheets}
        self._data: dict[str, tuple[int, int, list[list[Any]], list[list[Any]], int]] = {}
        self._r1c1: dict[str, list[list[Any]]] = {}
        self._errors: dict[str, dict[tuple[int, int], int]] = {}
        self._names: dict[str, str] | None = None
        self._table_map: dict[str, _Table] | None = None
        self._budget = MAX_CELLS
        self.capped: list[str] = []
        self.deadline = time.monotonic() + TIME_LIMIT

    def late(self) -> bool:
        return time.monotonic() > self.deadline

    def ws(self, sheet: str) -> Any:
        return self.wb.Worksheets(sheet)

    def data(self, sheet: str) -> tuple[int, int, list[list[Any]], list[list[Any]], int]:
        """(first row, first column, formulas, values, last used row), clipped to what the budget allows."""
        if sheet not in self._data:
            ws = self.ws(sheet)
            ur = ws.UsedRange
            r0, c0, rows, cols = int(ur.Row), int(ur.Column), int(ur.Rows.Count), int(ur.Columns.Count)
            last = r0 + rows - 1
            keep = min(rows, max(1, self._budget // cols))
            if keep < rows:
                self.capped.append(f"{sheet}: only rows {r0}-{r0 + keep - 1} of {last} were read")
                ur = ws.Range(ws.Cells(r0, c0), ws.Cells(r0 + keep - 1, c0 + cols - 1))
            self._budget -= keep * cols
            self._data[sheet] = (r0, c0, _grid(ur.Formula), _grid(ur.Value2), last)
        return self._data[sheet]

    def r1c1(self, sheet: str) -> list[list[Any]]:
        if sheet not in self._r1c1:
            r0, c0, f, _, _ = self.data(sheet)
            ws = self.ws(sheet)
            self._r1c1[sheet] = _grid(ws.Range(ws.Cells(r0, c0), ws.Cells(r0 + len(f) - 1, c0 + len(f[0]) - 1)).FormulaR1C1)
        return self._r1c1[sheet]

    def cell(self, sheet: str, r: int, c: int) -> tuple[str | None, Any]:
        """(formula or None, value)"""
        r0, c0, formulas, values, last = self.data(sheet)
        i, j = r - r0, c - c0
        if 0 <= i < len(formulas) and 0 <= j < len(formulas[0]):
            f, v = formulas[i][j], values[i][j]
        elif len(formulas) <= i and r <= last:  # past the part that was read
            cell = self.ws(sheet).Cells(r, c)
            f, v = cell.Formula, cell.Value2
        else:
            return None, None
        return (f if isinstance(f, str) and f.startswith("=") else None), v

    def pattern(self, sheet: str, r: int, c: int) -> Any:
        r0, c0, _, _, _ = self.data(sheet)
        grid = self.r1c1(sheet)
        return grid[r - r0][c - c0] if 0 <= r - r0 < len(grid) and 0 <= c - c0 < len(grid[0]) else None

    def cells(self, ref: Ref) -> Iterator[tuple[int, int, Any, Any]]:
        """Read cells of ref that hold something: row, column, raw formula, value."""
        r0, c0, formulas, values, _ = self.data(ref.sheet)
        for r in range(max(ref.r1, r0), min(ref.r2, r0 + len(formulas) - 1) + 1):
            f_row, v_row = formulas[r - r0], values[r - r0]
            for c in range(max(ref.c1, c0), min(ref.c2, c0 + len(f_row) - 1) + 1):
                if f_row[c - c0] not in ("", None):
                    yield r, c, f_row[c - c0], v_row[c - c0]

    def errors(self, sheet: str) -> dict[tuple[int, int], int]:
        if sheet not in self._errors:
            r0, c0, _, values, _ = self.data(sheet)
            self._errors[sheet] = {(r0 + i, c0 + j): v for i, row in enumerate(values) for j, v in enumerate(row) if _is_error(v)}
        return self._errors[sheet]

    def tables(self) -> dict[str, _Table]:
        if self._table_map is None:
            self._table_map = {}
            for s in self.sheets:
                for lo in _tables(self.ws(s)):
                    rng = lo.Range
                    r, c = int(rng.Row), int(rng.Column)
                    cols = int(lo.ListColumns.Count)
                    self._table_map[str(lo.Name).lower()] = _Table(
                        Ref(s, r, c, r + int(rng.Rows.Count) - 1, c + cols - 1), bool(lo.ShowHeaders), bool(lo.ShowTotals),
                        tuple(str(lo.ListColumns(i).Name).lower() for i in range(1, cols + 1)),
                    )
        return self._table_map

    def names(self) -> dict[str, str]:
        if self._names is None:
            self._names = {}
            total = int(self.wb.Names.Count)
            if total > 2000:
                self.capped.append(f"only 2000 of {total} defined names were read")
            for i in range(1, min(total, 2000) + 1):
                n = self.wb.Names(i)
                self._names[str(n.Name).replace("'", "").lower()] = str(n.RefersTo)
        return self._names

    # -- formula parsing --

    def _sheets_of(self, prefix: str | None, here: str) -> list[str] | None:
        """Sheets a prefix like 'Jan:Mar'! stands for; None when it is another workbook or missing."""
        if not prefix:
            return [here]
        name = prefix[:-1]
        if name.startswith("'"):
            name = name[1:-1].replace("''", "'")
        if "[" in name:
            return None
        first, _, last = name.partition(":")
        a, b = self._by_lower.get(first.lower()), self._by_lower.get((last or first).lower())
        if a is None or b is None:
            return None
        i, j = sorted((self.sheets.index(a), self.sheets.index(b)))
        return self.sheets[i : j + 1]

    def parse(self, formula: str, sheet: str, row: int = 0, col: int = 0, _nested: int = 0) -> list[Item]:
        items: list[Item] = []
        pos = 1 if formula.startswith("=") else 0
        while pos < len(formula):
            m = _TOKEN.match(formula, pos)
            if m is None:
                pos += 1
                continue
            start, pos = pos, max(m.end(), pos + 1)
            kind, text = m.lastgroup, m.group()
            if kind in ("str", "num"):
                continue
            if kind == "err" or kind == "gone":
                items.append(Item("error", text, start, pos))
                continue
            if kind == "this" or (kind == "name" and formula[pos : pos + 1] == "["):
                open_at = start if kind == "this" else pos
                pos = _bracket_end(formula, open_at)
                ref = self._structured(m.group("name") or "", formula[open_at + 1 : pos - 1], sheet, row, col)
                full = formula[start:pos]
                items.append(Item("ref", full, start, pos, (ref,), True) if ref else Item("name", full, start, pos))
                continue
            if kind == "name" and formula[pos : pos + 1] == "(":
                items.append(Item("func", text, start, pos))
                continue
            where = self._sheets_of(m.group("sheet"), sheet)
            box = _box(m)
            if kind == "name" or box is None:
                items.append(self._named(m, where, sheet, start, pos, _nested))
            elif where is None:
                items.append(Item("external", text, start, pos))
            else:
                items.append(Item("ref", text, start, pos, tuple(Ref(s, *box) for s in where)))
        return items

    def _named(self, m: re.Match[str], where: list[str] | None, sheet: str, start: int, end: int, nested: int) -> Item:
        text, name = m.group(), (m.group("name") or m.group()).lower()
        if name in ("true", "false"):
            return Item("const", text, start, end)
        prefix = (m.group("sheet") or "").strip("'!").lower()
        if where is None and prefix != str(self.wb.Name).lower():
            return Item("external", text, start, end)
        scope = (where or [sheet])[0].lower().replace("'", "")
        names = self.names()
        target = names.get(f"{scope}!{name}", names.get(name))
        if target is None:
            table = self.tables().get(name)
            if table:
                ref = self._structured(name, "", sheet, 0, 0)
                return Item("ref", text, start, end, (ref,) if ref else (), True)
            return Item("name", text, start, end)
        refs: tuple[Ref, ...] = ()
        if nested < 5:
            refs = tuple(r for i in self.parse(target, sheet, 0, 0, nested + 1) for r in i.refs)
        return Item("ref" if refs else "const", text, start, end, refs)

    def _structured(self, name: str, spec: str, sheet: str, row: int, col: int) -> Ref | None:
        table = self.tables().get(name.lower())
        if table is None and not name:
            table = next((t for t in self.tables().values() if t.ref.sheet == sheet and t.ref.has(row, col)), None)
        if table is None:
            return None
        area = table.ref
        spec = spec.strip()
        this_row = spec.startswith("@")
        spec = spec[1:].strip() if this_row else spec
        parts = [(m.group(1), m.start()) for m in re.finditer(r"\[((?:'.|[^\[\]'])*)\]", spec)] if spec.startswith("[") else ([(spec, 0)] if spec else [])
        special = {p.lower() for p, _ in parts if p.startswith("#")}
        cols = [re.sub(r"'(.)", r"\1", p).strip().lower() for p, _ in parts if not p.startswith("#")]
        try:
            idx = [table.columns.index(c) for c in cols]
        except ValueError:
            return None
        c1, c2 = (area.c1 + min(idx), area.c1 + max(idx)) if idx else (area.c1, area.c2)
        top, bottom = area.r1 + int(table.headers), area.r2 - int(table.totals)
        if this_row or "#this row" in special:
            return Ref(area.sheet, row, c1, row, c2) if row else None
        r1, r2 = top, bottom
        if "#all" in special:
            r1, r2 = area.r1, area.r2
        elif special:
            r1 = area.r1 if "#headers" in special else top if "#data" in special else area.r2
            r2 = area.r2 if "#totals" in special else bottom if "#data" in special else area.r1
        return Ref(area.sheet, r1, c1, r2, c2)

    def describe(self, ref: Ref) -> dict[str, Any]:
        if ref.single:
            f, v = self.cell(ref.sheet, ref.r1, ref.c1)
            out: dict[str, Any] = {"formula": f} if f else {}
            out["value"] = _show(v)
            if isinstance(v, float):
                text = str(self.ws(ref.sheet).Cells(ref.r1, ref.c1).Text)
                if text.strip() != str(out["value"]) and set(text) != {"#"}:
                    out["text"] = text
            return out
        filled = formulas = 0
        sample: list[Any] = []
        errors: list[str] = []
        for r, c, f, v in self.cells(ref):
            filled += 1
            formulas += isinstance(f, str) and f.startswith("=")
            if len(sample) < 3:
                sample.append(_show(v))
            if _is_error(v) and len(errors) < 5:
                errors.append(f"{_num_to_col(c)}{r} {_show(v)}")
        out = {"cells": (ref.r2 - ref.r1 + 1) * (ref.c2 - ref.c1 + 1), "non_empty": filled, "formula_cells": formulas, "sample": sample}
        if errors:
            out["errors"] = errors
        return out


def _box(m: re.Match[str]) -> tuple[int, int, int, int] | None:
    """(row, column, row, column) of a matched address, or None if it is outside the grid."""
    def col(s: str) -> int:
        return _col_to_num(s)

    if m.group("cols"):
        a, b = sorted(col(x) for x in m.group("cols").replace("$", "").split(":"))
        box = (1, a, MAX_ROW, b)
    elif m.group("rows"):
        a, b = sorted(int(x) for x in m.group("rows").replace("$", "").split(":"))
        box = (a, 1, b, MAX_COL)
    elif m.group("area") or m.group("cell"):
        ends = [re.fullmatch(r"([A-Za-z]+)(\d+)", x) for x in (m.group("area") or m.group("cell")).replace("$", "").split(":")]
        rows, cols = sorted(int(e.group(2)) for e in ends if e), sorted(col(e.group(1)) for e in ends if e)
        box = (rows[0], cols[0], rows[-1], cols[-1])
    else:
        return None
    return box if box[0] >= 1 and box[2] <= MAX_ROW and box[3] <= MAX_COL else None


Cell = tuple[str, int, int]


def _group(cells: dict[Cell, Any]) -> list[tuple[Ref, Any]]:
    """Merge neighbouring cells with an equal key into blocks: down each column, then across."""
    runs: list[tuple[Ref, Any]] = []
    for (s, r, c), key in sorted(cells.items(), key=lambda kv: (kv[0][0], kv[0][2], kv[0][1])):
        if runs:
            last, k = runs[-1]
            if k == key and last.sheet == s and last.c1 == c and last.r2 == r - 1:
                runs[-1] = (last._replace(r2=r), k)
                continue
        runs.append((Ref(s, r, c, r, c), key))
    blocks: list[tuple[Ref, Any]] = []
    open_at: dict[Any, int] = {}
    for ref, key in runs:
        at = open_at.get((ref.sheet, ref.r1, ref.r2, ref.c1 - 1, key))
        if at is not None:
            blocks[at] = (blocks[at][0]._replace(c2=ref.c2), key)
        else:
            at = len(blocks)
            blocks.append((ref, key))
        open_at[(ref.sheet, ref.r1, ref.r2, ref.c2, key)] = at
    return blocks


def _addresses(cells: Any, limit: int = 20) -> list[str]:
    refs = [str(ref) for ref, _ in _group(dict.fromkeys(cells, 0))]
    return refs[:limit] + ([f"... {len(refs) - limit} more blocks"] if len(refs) > limit else [])


# --- trace ------------------------------------------------------------------------------------------

def _trace_up(book: _Book, start: Cell, depth: int, limit: int) -> dict[str, Any]:
    nodes: dict[Any, dict[str, Any]] = {}
    notes: list[str] = []
    queue: list[tuple[Cell, int]] = [(start, 1)]
    visited = {start}
    cut = deeper = 0
    for (s, r, c), level in queue:  # the list grows while it is walked
        f, _ = book.cell(s, r, c)
        if not f:
            continue
        if level > depth:
            deeper += 1
            continue
        here = str(Ref(s, r, c, r, c))
        for item in book.parse(f, s, r, c):
            if item.kind == "func" and item.text.upper() in ("INDIRECT", "OFFSET"):
                notes.append(f"{here} uses {item.text}(); cells it reaches at run time are not listed")
            if item.kind in ("name", "external", "error"):
                targets: list[Any] = [item.text]
            else:
                targets = list(item.refs)
            for ref in targets:
                node = nodes.get(ref)
                if node is not None:
                    if here not in node["used_by"] and len(node["used_by"]) < 10:
                        node["used_by"].append(here)
                    continue
                if len(nodes) >= limit:
                    cut += 1
                    continue
                node = nodes[ref] = {"depth": level, "ref": str(ref), "used_by": [here]}
                if not isinstance(ref, Ref):
                    node["kind"] = {"name": "undefined name", "external": "another workbook or missing sheet", "error": "broken reference"}[item.kind]
                    continue
                if item.structured or not re.search(r"\d|:", item.text):
                    node["via"] = item.text  # table column or named range
                node.update(book.describe(ref))
                if ref.single:
                    follow = [(ref.sheet, ref.r1, ref.c1)]
                else:  # one cell for each different formula stands for the whole block
                    seen: dict[Any, Cell] = {}
                    for rr, cc, ff, _ in book.cells(ref):
                        if isinstance(ff, str) and ff.startswith("="):
                            seen.setdefault(book.pattern(ref.sheet, rr, cc), (ref.sheet, rr, cc))
                            if len(seen) == 3:
                                break
                    follow = list(seen.values())
                    if follow:
                        node["followed"] = [f"{_num_to_col(x[2])}{x[1]}" for x in follow]
                for cell in follow:
                    if cell not in visited:
                        visited.add(cell)
                        queue.append((cell, level + 1))
    out: dict[str, Any] = {"precedents": list(nodes.values())}
    if deeper:
        out["precedents_deeper"] = f"{deeper} more formula cells lie below depth {depth}"
    if cut:
        out["precedents_truncated"] = f"stopped at max_results={limit}; {cut} references left out"
    if notes:
        out["notes"] = list(dict.fromkeys(notes))[:10]
    return out


def _trace_down(book: _Book, start: Cell, depth: int, limit: int) -> dict[str, Any]:
    singles: dict[Cell, list[Cell]] = defaultdict(list)
    areas: dict[str, list[tuple[Ref, Cell]]] = defaultdict(list)
    parsed, stopped = 0, ""
    order = [start[0]] + [s for s in book.sheets if s != start[0]]
    for n, s in enumerate(order):
        r0, c0, formulas, _, _ = book.data(s)
        for i, row in enumerate(formulas):
            for j, f in enumerate(row):
                if not (isinstance(f, str) and f.startswith("=")):
                    continue
                if parsed >= MAX_FORMULAS or (parsed % 500 == 0 and book.late()):
                    stopped = f"scan stopped after {parsed} formulas; not searched: the rest of '{s}'" + "".join(f", '{x}'" for x in order[n + 1:])
                    break
                parsed += 1
                cell = (s, r0 + i, c0 + j)
                for item in book.parse(f, *cell):
                    for ref in item.refs:
                        if ref.single:
                            singles[(ref.sheet, ref.r1, ref.c1)].append(cell)
                        else:
                            areas[ref.sheet].append((ref, cell))
            if stopped:
                break
        if stopped:
            break

    out_nodes: list[dict[str, Any]] = []
    visited, frontier = {start}, [start]
    cut = 0
    level = 0
    while frontier and level < depth:
        level += 1
        found: dict[Cell, Cell] = {}
        for src in frontier:
            for dep in singles.get(src, ()):
                if dep not in visited:
                    found.setdefault(dep, src)
        by_sheet: dict[str, list[Cell]] = defaultdict(list)
        for src in frontier:
            by_sheet[src[0]].append(src)
        for s, sources in by_sheet.items():
            for ref, dep in areas.get(s, ()):
                if dep in visited or dep in found:
                    continue
                hit = next((x for x in sources if ref.has(x[1], x[2])), None)
                if hit:
                    found[dep] = hit
        visited |= set(found)
        for ref, _ in _group({cell: book.pattern(*cell) for cell in found}):
            if len(out_nodes) >= limit:
                cut += 1
                continue
            first = (ref.sheet, ref.r1, ref.c1)
            src = found[first]
            node = {"depth": level, "ref": str(ref), "depends_on": str(Ref(src[0], src[1], src[2], src[1], src[2]))}
            if ref.single:
                node.update(book.describe(ref))
            else:
                node["cells"] = (ref.r2 - ref.r1 + 1) * (ref.c2 - ref.c1 + 1)
                node["first_formula"], v = book.cell(*first)
                node["first_value"] = _show(v)
            out_nodes.append(node)
        frontier = list(found)
    out: dict[str, Any] = {"dependents": out_nodes, "formulas_scanned": parsed}
    if frontier and any(singles.get(x) for x in frontier):
        out["dependents_deeper"] = f"more cells depend on these beyond depth {depth}"
    if cut:
        out["dependents_truncated"] = f"stopped at max_results={limit}; {cut} blocks left out"
    if stopped:
        out["capped"] = [stopped]
    return out


def _excel_trace_formula_sync(
    cell: str,
    sheet: str | int | None = None,
    direction: str = "precedents",
    depth: int = 2,
    max_results: int = 60,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    way = direction.strip().lower()
    if way not in ("precedents", "dependents", "both"):
        raise ValueError(f"direction must be precedents, dependents or both, not {direction!r}")
    if not 1 <= int(depth) <= 20:
        raise ValueError("depth must be from 1 to 20")
    book = _Book(app, wb)
    if "!" in cell:
        prefix, cell = cell.rsplit("!", 1)
        sheet = prefix.strip("'").replace("''", "'")
    m = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?(\d{1,7})", cell.strip())
    if not m:
        raise ValueError(f"cell must be one cell such as B5, not {cell!r}")
    start = (str(_sheet(wb, sheet).Name), int(m.group(2)), _col_to_num(m.group(1)))
    ref = Ref(start[0], start[1], start[2], start[1], start[2])
    result: dict[str, Any] = {"cell": str(ref), **book.describe(ref)}
    limit = max(1, int(max_results))
    if way != "dependents":
        result.update(_trace_up(book, start, int(depth), limit))
    if way != "precedents":
        result.update(_trace_down(book, start, int(depth), limit))
    if book.capped:
        result["capped"] = result.get("capped", []) + book.capped
    return result


# --- errors -----------------------------------------------------------------------------------------

_LOOKUPS = {"VLOOKUP", "HLOOKUP", "MATCH", "LOOKUP", "XLOOKUP", "XMATCH"}
_SCAN = re.compile(r"\"(?:[^\"]|\"\")*\"|'(?:[^']|'')+'!|([^\W\d][\w.]*)\(|[(){},\[]|.", re.S)


def _calls(formula: str) -> list[tuple[str, list[str]]]:
    """Every function call in a formula with its argument texts, inner calls first."""
    calls: list[tuple[str, list[str]]] = []
    stack: list[tuple[str, list[str], int]] = []
    pos = 0
    while pos < len(formula):
        m = _SCAN.match(formula, pos)
        assert m is not None
        text, at, pos = m.group(), pos, m.end()
        if m.group(1):
            stack.append((m.group(1).upper().replace("_XLFN.", ""), [], pos))
        elif text in "({":
            stack.append(("", [], pos))
        elif text == "[":
            pos = _bracket_end(formula, at)
        elif text == "," and stack:
            name, args, since = stack[-1]
            args.append(formula[since:at].strip())
            stack[-1] = (name, args, pos)
        elif text in ")}" and stack:
            name, args, since = stack.pop()
            args.append(formula[since:at].strip())
            if name:
                calls.append((name, args))
    return calls


def _divisors(formula: str) -> list[str]:
    """Text of what follows each / in a formula."""
    found = []
    pos = 0
    while pos < len(formula):
        m = _SCAN.match(formula, pos)
        assert m is not None
        text, at, pos = m.group(), pos, m.end()
        if text == "[":
            pos = _bracket_end(formula, at)
        if text != "/":
            continue
        start = pos
        while start < len(formula) and formula[start] in " +-":
            start += 1
        tok = _TOKEN.match(formula, start)
        end = tok.end() if tok else start
        if formula[end : end + 1] == "[" or formula[start : start + 1] == "[":
            end = _bracket_end(formula, start if formula[start] == "[" else end)
        elif formula[end : end + 1] == "(":
            depth = 0
            while end < len(formula):
                m = _SCAN.match(formula, end)
                assert m is not None
                depth += m.group().endswith("(") - (m.group() == ")")
                end = m.end()
                if depth == 0:
                    break
        if end > start:
            found.append(formula[start:end])
    return found


class _Doctor:
    """Says why a formula produced its own error."""

    def __init__(self, book: _Book) -> None:
        self.book = book

    def value(self, expr: str, cell: Cell) -> Any:
        """Value of part of a formula, computed by Excel without writing anything. ... when it cannot be computed."""
        items = self.book.parse(expr, *cell)
        for item in reversed(items):
            if item.structured and item.refs:
                expr = expr[: item.start] + str(item.refs[0]) + expr[item.end :]
        if len(expr) > 250:
            return ...
        try:
            v = self.book.ws(cell[0]).Evaluate(expr)
            if hasattr(v, "_oleobj_"):
                v = v.Value2
        except (pywintypes.com_error, AttributeError):
            return ...
        return ... if isinstance(v, tuple) else v

    def lookup_miss(self, formula: str, cell: Cell) -> str | None:
        for name, args in _calls(formula):
            if name not in _LOOKUPS or len(args) < 2:
                continue
            want, where = args[0], args[1]
            v = self.value(want, cell)
            if v is ... or _is_error(v):
                continue
            keys = {"VLOOKUP": f"INDEX({where},0,1)", "HLOOKUP": f"INDEX({where},1,0)"}.get(name, where)
            shown = want if re.fullmatch(r'".*"|[\d.]+', want) else f"{want} (empty)" if v is None else f"{want} = {_show(v)!r}"

            def found(expr: str) -> bool:
                return isinstance(self.value(f"MATCH({expr},{keys},0)", cell), float)

            if v is None:
                return f"{name}: the lookup value {shown} is empty"
            if found(want):
                continue
            hint = ""
            if isinstance(v, float) and found(f'{want}&""'):
                hint = "; it is there as text, not as a number"
            elif isinstance(v, str) and re.fullmatch(r"\s*-?[\d.]+\s*", v) and found(f"VALUE({want})"):
                hint = "; it is there as a number, not as text"
            elif isinstance(v, str) and v.strip() and (found(f"TRIM({want})") or found(f'"*"&TRIM({want})&"*"')):
                hint = "; a longer entry or one with other spaces contains it"
            return f"{name}: lookup value {shown} is not in {where if keys == where else 'the first ' + ('column' if name == 'VLOOKUP' else 'row') + ' of ' + where}{hint}"
        return None

    def reason(self, formula: str, code: int, cell: Cell) -> str:
        found = {DIV0: self._div0, NA: self._na, VALUE: self._value, REF: self._ref, NAME: self._name, NUM: self._num, NULL: self._null}.get(code)
        text = found(formula, cell) if found else None
        if text:
            return text
        inputs = []
        for item in self.book.parse(formula, *cell):
            if item.refs and item.refs[0].single and len(inputs) < 4:
                ref = item.refs[0]
                inputs.append(f"{item.text} = {_show(self.book.cell(ref.sheet, ref.r1, ref.c1)[1])!r}")
        return f"{ERRORS[code][1]}; cause not pinned down" + (f". Inputs: {', '.join(inputs)}" if inputs else "")

    def _zero(self, expr: str, cell: Cell) -> str | None:
        v = self.value(expr, cell)
        if v is None:
            return f"divisor {expr} is empty"
        if v == "" or (not isinstance(v, (str, bool)) and v is not ... and v == 0):
            return f"divisor {expr} is {'an empty text' if v == '' else 0}"
        return None

    def _div0(self, formula: str, cell: Cell) -> str | None:
        for expr in _divisors(formula):
            if text := self._zero(expr, cell):
                return text
        for name, args in _calls(formula):
            if name in ("MOD", "QUOTIENT") and len(args) == 2 and (text := self._zero(args[1], cell)):
                return f"{name}: {text}"
            if re.match(r"AVERAGE|STDEV|VAR|CORREL|SLOPE", name) and self.value(f"{name}({','.join(args)})", cell) == DIV0:
                what = "no rows match the conditions" if name.endswith(("IF", "IFS")) else "too few numbers"
                return f"{name}: {what} in {args[0]}"
        return None

    def _na(self, formula: str, cell: Cell) -> str | None:
        if text := self.lookup_miss(formula, cell):
            return text
        names = {n for n, _ in _calls(formula)}
        if "NA" in names:
            return "NA() is written in the formula"
        if names & _LOOKUPS:
            return "the lookup value exists, but an approximate match needs a list sorted in the right order"
        return None

    def _value(self, formula: str, cell: Cell) -> str | None:
        in_math, other = [], []
        for item in self.book.parse(formula, *cell):
            if not item.refs:
                continue
            ref = item.refs[0]
            around = formula[: item.start].rstrip()[-1:] + formula[item.end :].lstrip()[:1]
            math = any(ch in "+-*/^%" for ch in around)
            if ref.single:
                v = self.book.cell(ref.sheet, ref.r1, ref.c1)[1]
                if isinstance(v, str) and not re.fullmatch(r"\s*-?[\d,]*\.?\d+%?\s*", v):
                    what = "is an empty text, not a blank cell" if v == "" else "holds only spaces" if not v.strip() else f"holds text {_show(v)!r}"
                    (in_math if math else other).append(f"{item.text} {what}")
            elif math:
                bad = next(((r, c, v) for r, c, _, v in self.book.cells(ref) if isinstance(v, str)), None)
                if bad:
                    in_math.append(f"{item.text} contains text {_show(bad[2])!r} in {_num_to_col(bad[1])}{bad[0]}")
                elif ref.r1 != ref.r2 and ref.c1 != ref.c2 or not ref.has(cell[1], ref.c1) and not ref.has(ref.r1, cell[2]):
                    in_math.append(f"{item.text} is a range where one value is expected")
        if in_math:
            return "; ".join(in_math[:4]) + " where a number is expected"
        for name, args in _calls(formula):
            if name in ("FIND", "SEARCH") and len(args) >= 2 and self.value(f"{name}({','.join(args)})", cell) == VALUE:
                return f"{name}: {args[0]} does not occur in {args[1]}"
            if name in ("VALUE", "DATEVALUE", "TIMEVALUE") and self.value(f"{name}({args[0]})", cell) == VALUE:
                return f"{name}: {args[0]} = {_show(self.value(args[0], cell))!r} cannot be converted"
        return "; ".join(other[:4]) + "; an argument probably needs a number" if other else None

    def _ref(self, formula: str, cell: Cell) -> str | None:
        if "#REF!" in formula:
            return "the formula lost a reference (#REF! in its text): the cells, column or sheet it used were deleted"
        for name, args in _calls(formula):
            if name in ("VLOOKUP", "HLOOKUP") and len(args) >= 3:
                size = self.value(f"{'COLUMNS' if name == 'VLOOKUP' else 'ROWS'}({args[1]})", cell)
                n = self.value(args[2], cell)
                if isinstance(size, float) and isinstance(n, float) and n > size:
                    return f"{name}: asks for {'column' if name == 'VLOOKUP' else 'row'} {int(n)} but {args[1]} has only {int(size)}"
            if name == "INDEX" and len(args) >= 2 and self.value(f"INDEX({','.join(args)})", cell) == REF:
                return f"INDEX: position {', '.join(str(_show(self.value(a, cell))) for a in args[1:] if a)} is outside {args[0]}"
            if name == "INDIRECT":
                return f"INDIRECT: {_show(self.value(args[0], cell))!r} is not an existing address"
            if name == "OFFSET":
                return "OFFSET points outside the sheet"
        return None

    def _name(self, formula: str, cell: Cell) -> str | None:
        reasons = []
        for item in self.book.parse(formula, *cell):
            if item.kind == "name":
                reasons.append(f"{item.text} is not a defined name (or it is text without quotes)")
            elif item.kind == "func":
                fn = re.sub(r"^_xlfn\.(_xlws\.)?", "", item.text, flags=re.I)
                if fn != item.text or self.value(f"{fn}()", cell) == NAME:
                    reasons.append(f"function {fn} is not known to this Excel (misspelled, needs a newer version, or an add-in or macro is off)")
        return "; ".join(dict.fromkeys(reasons)) or None

    def _num(self, formula: str, cell: Cell) -> str | None:
        for name, args in _calls(formula):
            if name in ("SQRT", "LN", "LOG", "LOG10"):
                v = self.value(args[0], cell)
                if isinstance(v, float) and (v < 0 or (v == 0 and name != "SQRT")):
                    return f"{name}: {args[0]} = {_show(v)} must be {'zero or more' if name == 'SQRT' else 'above zero'}"
            if name in ("IRR", "XIRR", "RATE"):
                return f"{name} found no solution; it needs both negative and positive cash flows, or a closer guess"
            if name in ("LARGE", "SMALL", "PERCENTILE", "QUARTILE") and len(args) == 2:
                return f"{name}: position {_show(self.value(args[1], cell))} is outside {args[0]}, or it has no numbers"
            if name == "DATEDIF":
                return "DATEDIF: the start date is after the end date"
        return None

    def _null(self, formula: str, cell: Cell) -> str | None:
        refs = [i for i in self.book.parse(formula, *cell) if i.refs]
        for a, b in zip(refs, refs[1:]):
            between = formula[a.end : b.start]
            if between and not between.strip():
                return f"{a.text} and {b.text} do not overlap; a space means intersection, so a comma is probably missing"
        return None


def _root_causes(book: _Book, scope: list[str], limit: int) -> dict[str, Any]:
    doctor = _Doctor(book)
    in_scope = [(s, r, c) for s in scope for (r, c) in book.errors(s)]
    queue = in_scope[:MAX_ERRORS]
    capped = [f"followed {MAX_ERRORS} of {len(in_scope)} error cells"] if len(in_scope) > MAX_ERRORS else []
    seen = set(queue)
    came_from: dict[Cell, list[Cell]] = defaultdict(list)  # error cell -> cells that inherit it
    roots: list[Cell] = []
    in_area: dict[tuple[Ref, int], list[Cell]] = {}
    for cell in queue:  # grows when an error comes from a sheet outside the scope
        if book.late():
            capped.append(f"time limit reached after {len(seen)} error cells")
            break
        f, code = book.cell(*cell)
        sources: list[Cell] = []
        if f:
            items = book.parse(f, *cell)
            for ref in (r for i in items for r in i.refs):
                if ref.single:
                    if book.cell(ref.sheet, ref.r1, ref.c1)[1] == code and _is_error(code):
                        sources.append((ref.sheet, ref.r1, ref.c1))
                    continue
                if (ref, code) not in in_area:
                    in_area[ref, code] = [(ref.sheet, r, c) for (r, c), v in book.errors(ref.sheet).items() if v == code and ref.has(r, c)][:20]
                sources += in_area[ref, code]
            own = any(i.kind == "error" for i in items) and code == REF or any(i.kind == "name" for i in items) and code == NAME
            if own or (sources and code == NA and doctor.lookup_miss(f, cell)):
                sources = []
        sources = [x for x in dict.fromkeys(sources) if x != cell]
        if not sources:
            roots.append(cell)
        for src in sources:
            came_from[src].append(cell)
            if src not in seen:
                seen.add(src)
                queue.append(src)

    groups: dict[Any, dict[str, Any]] = {}
    for root in roots:
        f, code = book.cell(*root)
        key = (root[0], code, book.pattern(*root) if f else None)
        g = groups.setdefault(key, {"code": code, "formula": f, "roots": [], "reasons": {}})
        g["roots"].append(root)
        if len(g["roots"]) <= 20 and not book.late():
            text = doctor.reason(f, code, root) if f else "the cell holds a typed or pasted error value, not a formula"
            g["reasons"].setdefault(text, root)
    reached: set[Cell] = set()
    out = []
    for g in groups.values():
        hit = set(g["roots"])
        stack = list(g["roots"])
        while stack:
            for nxt in came_from.get(stack.pop(), ()):
                if nxt not in hit:
                    hit.add(nxt)
                    stack.append(nxt)
        reached |= hit
        affected = hit - set(g["roots"])
        name, meaning = ERRORS[g["code"]]
        entry: dict[str, Any] = {"error": name, "meaning": meaning, "root": _addresses(g["roots"])}
        if g["formula"]:
            entry["formula"] = g["formula"]
        several = len(g["roots"]) > 1
        entry["reasons"] = [f"{Ref(c[0], c[1], c[2], c[1], c[2]).local}: {t}" if several else t for t, c in list(g["reasons"].items())[:5]]
        entry["root_count"] = len(g["roots"])
        entry["affected_count"] = len(affected)
        entry["affected"] = _addresses(affected)
        out.append(entry)
    out.sort(key=lambda e: -(e["affected_count"] + e["root_count"]))
    result: dict[str, Any] = {"error_cells": len(in_scope), "root_causes": out[:limit]}
    if len(out) > limit:
        result["truncated"] = f"{limit} of {len(out)} root causes listed"
    loose = seen - reached
    if loose and not capped:
        result["circular"] = _addresses(loose)
    if capped:
        result["capped"] = capped
    return result


_TEXT_NUMBER = re.compile(r"\s*[-+]?(?:[$¥€£]|NT\$)?\s*(?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)(?:\.[0-9]+)?%?\s*")


def _numbers_as_text(book: _Book, scope: list[str], limit: int) -> dict[str, Any] | None:
    cells: dict[Cell, Any] = {}
    for s in scope:
        r0, c0, formulas, values, _ = book.data(s)
        for i, row in enumerate(values):
            for j, v in enumerate(row):
                if not isinstance(v, str) or not _TEXT_NUMBER.fullmatch(v) or str(formulas[i][j]).startswith("="):
                    continue
                digits = v.strip()
                if re.match(r"0[0-9]", digits) or len(re.sub(r"\D", "", digits)) > 15:
                    continue  # codes and long IDs have to stay text
                cells[(s, r0 + i, c0 + j)] = 0
    if not cells:
        return None
    blocks = _group(cells)
    return {"cells": len(cells), "blocks": [{"range": str(r), "sample": book.cell(r.sheet, r.r1, r.c1)[1]} for r, _ in blocks[:limit]],
            **({"truncated": f"{limit} of {len(blocks)} blocks listed"} if len(blocks) > limit else {})}


def _inconsistent(book: _Book, scope: list[str], limit: int) -> dict[str, Any] | None:
    found = []
    for s in scope:
        r0, c0, formulas, values, _ = book.data(s)
        grid = book.r1c1(s)
        rows, cols = len(grid), len(grid[0])

        def at(i: int, j: int) -> Any:
            f = grid[i][j] if 0 <= i < rows and 0 <= j < cols else None
            return f if isinstance(f, str) and f.startswith("=") else None

        for i in range(rows):
            for j in range(cols):
                me = at(i, j)
                if me is None and not isinstance(values[i][j], float):
                    continue
                up, down, left, right = at(i - 1, j), at(i + 1, j), at(i, j - 1), at(i, j + 1)
                if up and up == down != me and not (me and me in (left, right)):
                    near = (i - 1, j)
                elif left and left == right != me and not (me and me in (up, down)):
                    near = (i, j - 1)
                else:
                    continue
                found.append({
                    "cell": str(Ref(s, r0 + i, c0 + j, r0 + i, c0 + j)),
                    **({"formula": formulas[i][j]} if me else {"typed_value": _show(values[i][j])}),
                    "neighbour": f"{_num_to_col(c0 + near[1])}{r0 + near[0]}: {formulas[near[0]][near[1]]}",
                })
    if not found:
        return None
    return {"cells": len(found), "list": found[:limit], **({"truncated": f"{limit} of {len(found)} listed"} if len(found) > limit else {})}


def _excel_find_errors_sync(
    sheet: str | int | None = None,
    max_results: int = 30,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    book = _Book(app, wb)
    scope = book.sheets if sheet in (None, "") else [str(_sheet(wb, sheet).Name)]
    limit = max(1, int(max_results))
    result: dict[str, Any] = {"scope": "workbook" if sheet in (None, "") else scope[0], **_root_causes(book, scope, limit)}
    warnings = {"numbers_stored_as_text": _numbers_as_text(book, scope, limit), "inconsistent_formulas": _inconsistent(book, scope, limit)}
    result["warnings"] = {k: v for k, v in warnings.items() if v}
    if book.capped:
        result["capped"] = result.get("capped", []) + book.capped
    if int(app.Calculation) != -4105:
        result["note"] = "Calculation is not automatic; values may be out of date until recalculated."
    return result


# --- shared by chart and pivot editing --------------------------------------------------------------

@contextmanager
def _quiet(app: Any) -> Iterator[None]:
    """No prompts, events or repainting; the user's window is active again afterwards."""
    window = app.ActiveWindow
    before = app.ScreenUpdating, app.DisplayAlerts, app.EnableEvents
    app.ScreenUpdating = app.DisplayAlerts = app.EnableEvents = False
    try:
        yield
    finally:
        if window is not None:
            window.Activate()
        app.ScreenUpdating, app.DisplayAlerts, app.EnableEvents = before


def _find_object(wb: Any, sheet: Any, wanted: Any, kind: str, listing: Callable[[Any], list[Any]]) -> tuple[Any, Any]:
    """(worksheet, object) by name, or by 0-based index on its sheet."""
    sheets = [_sheet(wb, sheet)] if sheet not in (None, "") else [wb.Worksheets(i) for i in range(1, int(wb.Worksheets.Count) + 1)]
    found = [(ws, i, o) for ws in sheets for i, o in enumerate(listing(ws))]
    if wanted in (None, ""):
        hits = found
    else:
        hits = [(ws, i, o) for ws, i, o in found if str(o.Name).lower() == str(wanted).strip().lower()]
        if not hits and re.fullmatch(r"\d+", _label(wanted)):
            hits = [x for x in found if x[1] == int(_label(wanted))]
    if len(hits) == 1:
        return hits[0][0], hits[0][2]
    names = [f"{_quoted(str(ws.Name))}: {o.Name}" for ws, _, o in (hits or found)]
    if len(hits) > 1:
        raise ValueError(f"Several {kind}s fit; give {kind} and sheet. Found: {names}")
    raise ValueError(f"{kind} not found: {wanted!r}. Found: {names}")


def _source_range(wb: Any, ws: Any, source: str) -> tuple[Any, str]:
    """(range, table name or '') for Sheet!A1:D9, A1:D9 on ws, or a table name."""
    text = source.strip().lstrip("=")
    if "!" in text:
        prefix, addr = text.rsplit("!", 1)
        ws = _sheet(wb, prefix.strip("'").replace("''", "'"))
    elif re.fullmatch(r"\$?[A-Za-z]{1,3}\$?\d*(?::\$?[A-Za-z]{1,3}\$?\d*)?(?:,.*)?", text) and re.search(r"\d|:", text):
        addr = text
    else:
        return _find_table(wb, text).Range, text
    try:
        return ws.Range(addr), ""
    except pywintypes.com_error as exc:
        raise ValueError(f"Invalid source range: {source}") from exc


# --- charts -----------------------------------------------------------------------------------------

_CHART_TYPES = {
    "column": 51, "column_stacked": 52, "column_100": 53, "bar": 57, "bar_stacked": 58, "bar_100": 59,
    "line": 4, "line_markers": 65, "pie": 5, "doughnut": -4120, "area": 1, "area_stacked": 76,
    "scatter": -4169, "scatter_lines": 74, "radar": -4151,
}
_CHART_NAMES = {v: k for k, v in _CHART_TYPES.items()}
_ROUND = {5, -4120, 69, 70, 71, 68, -4102, 80}
_STROKED = {4, 63, 64, 65, 66, 67, 72, 73, 74, 75, -4151, 81}
_LEGEND = {"bottom": -4107, "left": -4131, "right": -4152, "top": -4160}
_AXES = {"x": (1, 1), "y": (2, 1), "y2": (2, 2)}


def _charts(ws: Any) -> list[Any]:
    col = ws.ChartObjects()
    return [col(i) for i in range(1, int(col.Count) + 1)]


def _series(ch: Any) -> list[Any]:
    col = ch.SeriesCollection()
    return [col(i) for i in range(1, int(col.Count) + 1)]


def _try(fn: Callable[[], Any], default: Any = None) -> Any:
    try:
        return fn()
    except (pywintypes.com_error, AttributeError, TypeError):
        return default


def _axis(ch: Any, name: str) -> Any | None:
    if _try(lambda: int(ch.ChartType)) in _ROUND:
        return None  # Excel hands out an unusable axis object for these
    ax = _try(lambda: ch.Axes(*_AXES[name]))
    return ax if ax is not None and _try(lambda: ax.HasTitle) is not None else None


def _series_color(s: Any) -> Any:
    fmt = s.Format.Line if int(s.ChartType) in _STROKED else s.Format.Fill
    return bgr_to_hex(int(s.MarkerBackgroundColor if int(s.ChartType) == -4169 else fmt.ForeColor.RGB))


def _chart_info(ws: Any, co: Any, index: int) -> dict[str, Any]:
    ch = co.Chart
    code = _try(lambda: int(ch.ChartType))
    out: dict[str, Any] = {
        "sheet": str(ws.Name), "index": index, "name": str(co.Name), "type": _CHART_NAMES.get(code, code),
        "title": str(ch.ChartTitle.Text) if ch.HasTitle else None,
        "legend": {v: k for k, v in _LEGEND.items()}.get(int(ch.Legend.Position), "other") if ch.HasLegend else "none",
        "cells": f"{_addr(co.TopLeftCell)}:{_addr(co.BottomRightCell)}",
        **{k: round(float(getattr(co, k.capitalize())), 1) for k in ("left", "top", "width", "height")},
    }
    axes = {}
    for name in _AXES:
        ax = _axis(ch, name)
        if ax is None:
            continue
        axes[name] = {"title": str(ax.AxisTitle.Text) if ax.HasTitle else None, "number_format": _try(lambda: str(ax.TickLabels.NumberFormat))}
        for key, attr in (("min", "MinimumScale"), ("max", "MaximumScale")):
            v = _try(lambda: float(getattr(ax, attr)))
            if v is not None:
                axes[name][key] = _show(v)
                axes[name][key + "_auto"] = bool(getattr(ax, attr + "IsAuto"))
    out["axes"] = axes
    rows = []
    for i, s in enumerate(_series(ch)):
        kind = _try(lambda: int(s.ChartType))
        rows.append({
            "index": i, "name": str(s.Name), "formula": _try(lambda: str(s.Formula)),
            **({"type": _CHART_NAMES.get(kind, kind)} if kind != code else {}),
            **({} if code in _ROUND else {"color": _try(lambda: _series_color(s))}),
            "data_labels": bool(_try(lambda: s.HasDataLabels, False)),
        })
    out["series"] = rows[:30]
    if len(rows) > 30:
        out["series_total"] = len(rows)
    return out


def _update_chart(wb: Any, ws: Any, co: Any, p: dict[str, Any]) -> None:
    ch = co.Chart
    if p["source"] is not None:
        if p["series_in"]:
            ch.SetSourceData(p["source"], {"rows": 1, "columns": 2}[p["series_in"]])
        else:
            ch.SetSourceData(p["source"])
    if p["type"] is not None:
        ch.ChartType = p["type"]
    if p["title"] is not None:
        ch.HasTitle = bool(p["title"])
        if p["title"]:
            ch.ChartTitle.Text = p["title"]
    for a in p["axes"]:
        name = a["axis"]
        ax = _axis(ch, name)
        if ax is None:
            raise ValueError(f"This chart has no {name} axis")
        if a.get("title") is not None:
            ax.HasTitle = bool(a["title"])
            if a["title"]:
                ax.AxisTitle.Text = str(a["title"])
        limits = [(attr, a[key]) for key, attr in (("min", "MinimumScale"), ("max", "MaximumScale")) if a.get(key) is not None]
        if limits and _try(lambda: float(ax.MinimumScale)) is None:
            raise ValueError(f"The {name} axis shows text categories, so it has no minimum or maximum")
        for attr, v in limits:
            if str(v).lower() == "auto":
                setattr(ax, attr + "IsAuto", True)
        numbers = {attr: _bound(wb, v)[0] for attr, v in limits if str(v).lower() != "auto"}
        low, high = numbers.get("MinimumScale"), numbers.get("MaximumScale")
        if low is not None and high is None and low >= float(ax.MaximumScale) and not ax.MaximumScaleIsAuto:
            raise ValueError(f"min {low} is not below the {name} axis maximum {ax.MaximumScale}")
        if high is not None and low is None and high <= float(ax.MinimumScale) and not ax.MinimumScaleIsAuto:
            raise ValueError(f"max {high} is not above the {name} axis minimum {ax.MinimumScale}")
        for attr, n in numbers.items():
            setattr(ax, attr, n)
        if a.get("number_format"):
            ax.TickLabels.NumberFormatLinked = False
            ax.TickLabels.NumberFormat = str(a["number_format"])
    if p["legend"] is not None:
        ch.HasLegend = p["legend"] != "none"
        if p["legend"] != "none":
            ch.Legend.Position = _LEGEND[p["legend"]]
    all_series = _series(ch)
    picked = []
    for item in p["series"]:
        want = item["series"]
        hits = [s for s in all_series if str(s.Name).casefold() == _label(want).casefold()]
        if not hits and re.fullmatch(r"\d+", _label(want)) and int(_label(want)) < len(all_series):
            hits = [all_series[int(_label(want))]]
        if len(hits) != 1:
            raise ValueError(f"Series {want!r} {'is not unique; use its index' if hits else 'not found'}. Series: {[str(s.Name) for s in all_series]}")
        picked.append((hits[0], item))
    for s, item in picked:
        if item.get("name"):
            s.Name = str(item["name"])
        color = item.get("color")
        if isinstance(color, list):
            if len(color) > int(s.Points().Count):
                raise ValueError(f"{len(color)} colours for {int(s.Points().Count)} points")
            for i, hex_color in enumerate(color, 1):
                s.Points(i).Format.Fill.ForeColor.RGB = hex_to_bgr(hex_color)
        elif color:
            bgr, kind = hex_to_bgr(color), int(s.ChartType)
            if kind in _STROKED:
                s.Format.Line.ForeColor.RGB = bgr
            elif kind != -4169:
                s.Format.Fill.ForeColor.RGB = bgr
            if kind in (65, 66, 67, -4169, 74, 72, 81):
                s.MarkerBackgroundColor = s.MarkerForegroundColor = bgr
    if p["labels"] is not None:
        for s in all_series:
            s.HasDataLabels = p["labels"] != "none"
            if p["labels"] != "none":
                dl = s.DataLabels()
                dl.ShowValue = p["labels"] == "value"
                dl.ShowPercentage = "percent" in p["labels"]
                dl.ShowCategoryName = p["labels"].startswith("category")
    if p["corner"] is not None:
        co.Left, co.Top = p["corner"].Left, p["corner"].Top
    for attr, v in p["box"].items():
        setattr(co, attr.capitalize(), v)


def _excel_edit_chart_sync(
    action: str = "list",
    sheet: str | int | None = None,
    chart: str | int | None = None,
    chart_type: str | None = None,
    title: str | None = None,
    axes: list[dict[str, Any]] | None = None,
    legend: str | None = None,
    data_labels: str | None = None,
    source_range: str | None = None,
    series_in: str | None = None,
    series: list[dict[str, Any]] | None = None,
    dest_cell: str | None = None,
    left: float | None = None,
    top: float | None = None,
    width: float | None = None,
    height: float | None = None,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    act = action.strip().lower()
    if act == "list":
        sheets = [_sheet(wb, sheet)] if sheet not in (None, "") else [wb.Worksheets(i) for i in range(1, int(wb.Worksheets.Count) + 1)]
        found = [(ws, i, co) for ws in sheets for i, co in enumerate(_charts(ws))]
        out: dict[str, Any] = {"count": len(found), "charts": [_chart_info(ws, co, i) for ws, i, co in found[:20]]}
        if len(found) > 20:
            out["truncated"] = f"20 of {len(found)} charts listed; give sheet"
        return out
    if act != "update":
        raise ValueError(f"Unsupported chart action: {action}. Use list or update.")

    ws, co = _find_object(wb, sheet, chart, "chart", _charts)
    if ws.ProtectDrawingObjects or ws.ProtectContents:
        raise ValueError(f"Sheet '{ws.Name}' is protected")

    def choice(value: str | None, allowed: Any, what: str) -> str | None:
        if value is None:
            return None
        v = str(value).strip().lower()
        if v not in allowed:
            raise ValueError(f"{what} must be one of {list(allowed)}, not {value!r}")
        return v

    kind = choice(chart_type, _CHART_TYPES, "chart_type")
    labels = choice(data_labels, ("none", "value", "percent", "category_percent"), "data_labels")
    final = _CHART_TYPES[kind] if kind else _try(lambda: int(co.Chart.ChartType))
    if labels and "percent" in labels and final not in _ROUND:
        raise ValueError("Percent labels need a pie or doughnut chart")
    if series_in and not source_range:
        raise ValueError("series_in goes with source_range")
    src = None
    if source_range:
        if _try(lambda: co.Chart.PivotLayout) is not None:
            raise ValueError("This is a PivotChart; change its PivotTable with excel_edit_pivot")
        src = _source_range(wb, ws, source_range)[0]
        if not app.WorksheetFunction.CountA(src):
            raise ValueError(f"Source range {source_range} is empty")
    for a in axes or []:
        if choice(a.get("axis"), _AXES, "axis") is None:
            raise ValueError("Every axes item needs axis: x, y or y2")
        bounds = [_bound(wb, a[k])[0] for k in ("min", "max") if a.get(k) is not None and str(a[k]).lower() != "auto"]
        if len(bounds) == 2 and bounds[0] >= bounds[1]:
            raise ValueError(f"{a['axis']} axis: min must be below max")
    for item in series or []:
        if item.get("series") in (None, ""):
            raise ValueError("Every series item needs series: a name or 0-based index")
        color = item.get("color")
        for c in color if isinstance(color, list) else [color] if color else []:
            hex_to_bgr(c)
    box = {k: float(v) for k, v in (("left", left), ("top", top), ("width", width), ("height", height)) if v is not None}
    if any(v < (0 if k in ("left", "top") else 10) for k, v in box.items()):
        raise ValueError("left and top must be 0 or more, width and height at least 10 points")
    plan = {
        "type": _CHART_TYPES[kind] if kind else None, "title": title, "legend": choice(legend, ("none", *_LEGEND), "legend"), "labels": labels,
        "axes": [{**a, "axis": a["axis"].strip().lower()} for a in axes or []], "source": src,
        "series_in": choice(series_in, ("rows", "columns"), "series_in"), "series": series or [],
        "corner": ws.Range(dest_cell) if dest_cell else None, "box": box,
    }
    if not any(v not in (None, [], {}) for v in plan.values()):
        raise ValueError("Nothing to update")
    warnings = []
    if kind and len({_try(lambda: int(s.ChartType)) for s in _series(co.Chart)}) > 1:
        warnings.append("This was a combination chart; every series now has the new type.")

    name = str(co.Name)
    with _quiet(app):
        # A copy goes first, so a change Excel refuses leaves the real chart as it was.
        before = int(ws.ChartObjects().Count)
        co.Duplicate()
        trial = ws.ChartObjects(before + 1)
        try:
            _update_chart(wb, ws, trial, plan)
        finally:
            trial.Delete()
        _update_chart(wb, ws, co, plan)
    index = next(i for i, c in enumerate(_charts(ws)) if str(c.Name) == name)
    result: dict[str, Any] = {"action": act, "chart": _chart_info(ws, co, index)}
    if warnings:
        result["warnings"] = warnings
    return result


# --- PivotTables ------------------------------------------------------------------------------------

_AREAS = {"rows": 1, "columns": 2, "filters": 3, "values": 4, "remove": 0}
_FUNCTIONS = {"sum": -4157, "count": -4112, "average": -4106, "max": -4136, "min": -4139, "product": -4149, "count_numbers": -4113, "stdev": -4155}
_FUNCTION_NAMES = {v: k for k, v in _FUNCTIONS.items()}


def _pivots(ws: Any) -> list[Any]:
    col = ws.PivotTables()
    return [col(i) for i in range(1, int(col.Count) + 1)]


def _collection(x: Any) -> list[Any]:
    """Members of a PivotTable collection, which is a method or a property depending on how COM is bound."""
    x = x() if inspect.ismethod(x) else x
    return [x(i) for i in range(1, int(x.Count) + 1)]


def _data_fields(pt: Any) -> list[Any]:
    return _collection(pt.DataFields)


def _source_fields(pt: Any) -> list[Any]:
    # With several value fields Excel adds a "Values" pseudo field, whose source name is an error.
    return [f for f in _collection(pt.PivotFields()) if isinstance(_try(lambda: f.SourceName, ""), str)]


def _pivot_source(pt: Any) -> str:
    src = _try(lambda: pt.SourceData)
    if not isinstance(src, str):
        return "external data"
    m = re.fullmatch(r"(.*!)R(\d+)C(\d+)(?::R(\d+)C(\d+))?", src)
    if m:
        a = f"{_num_to_col(int(m.group(3)))}{m.group(2)}"
        return m.group(1) + a + (f":{_num_to_col(int(m.group(5)))}{m.group(4)}" if m.group(4) else "")
    m = re.fullmatch(r"(.*!)C(\d+)(?::C(\d+))?", src)
    return f"{m.group(1)}{_num_to_col(int(m.group(2)))}:{_num_to_col(int(m.group(3) or m.group(2)))}" if m else src


def _item_name(v: Any) -> str:
    return _label(v)


def _shown_items(pf: Any) -> Any:
    """'all', one page item, or the visible items."""
    if int(pf.Orientation) == 3 and not pf.EnableMultiplePageItems:
        page = str(pf.CurrentPage.Name)
        names = {str(i.Name) for i in _collection(pf.PivotItems())}
        return [page] if page in names else "all"
    if _try(lambda: pf.AllItemsVisible, True):
        return "all"
    return [str(i.Name) for i in _collection(pf.PivotItems()) if i.Visible][:50]


def _pivot_info(ws: Any, pt: Any, index: int) -> dict[str, Any]:
    placed: dict[int, list[tuple[int, dict[str, Any]]]] = {1: [], 2: [], 3: []}
    unused = []
    data = [
        {"caption": str(f.Name), "field": str(f.SourceName), "function": _FUNCTION_NAMES.get(int(f.Function), int(f.Function)),
         "number_format": str(f.NumberFormat).replace("G/通用格式", "General")}
        for f in _data_fields(pt)
    ]
    for f in _source_fields(pt):
        where = int(f.Orientation)
        if where not in placed:
            if str(f.Name) not in [d["field"] for d in data]:
                unused.append(str(f.Name))
            continue
        entry: dict[str, Any] = {"field": str(_try(lambda: f.SourceName, f.Name))}
        if str(f.Caption) != entry["field"]:
            entry["caption"] = str(f.Caption)
        shown = _try(lambda: _shown_items(f), "unknown")
        if shown != "all" or where == 3:
            entry["items"] = shown
        placed[where].append((int(f.Position), entry))
    order = {k: [e for _, e in sorted(v, key=lambda t: t[0])] for k, v in placed.items()}
    return {
        "sheet": str(ws.Name), "index": index, "name": str(pt.Name), "range": _addr(pt.TableRange2), "source": _pivot_source(pt),
        "rows": order[1], "columns": order[2], "filters": order[3], "values": data, "unused": unused[:60],
        "row_totals": bool(pt.RowGrand), "column_totals": bool(pt.ColumnGrand),
    }


def _set_items(pf: Any, wanted: Any) -> None:
    pf.ClearAllFilters()
    if wanted == "all" or wanted == [] or wanted == ["all"]:
        return
    items = {str(i.Name).casefold(): i for i in _collection(pf.PivotItems())}
    keys = [_item_name(w).casefold() for w in (wanted if isinstance(wanted, list) else [wanted])]
    missing = [k for k in keys if k not in items]
    if missing:
        raise ValueError(f"{pf.Name} has no item {missing}. Items: {[str(i.Name) for i in items.values()][:50]}")
    if int(pf.Orientation) == 3:
        if len(keys) == 1:
            pf.EnableMultiplePageItems = False
            pf.CurrentPage = str(items[keys[0]].Name)
            return
        pf.EnableMultiplePageItems = True
    for key, item in items.items():
        if key not in keys:
            item.Visible = False


def _update_pivot(pt: Any, new_cache: Callable[[], Any] | None, refresh: bool, fields: list[dict[str, Any]], totals: dict[str, bool]) -> None:
    if new_cache is not None:
        pt.ChangePivotCache(new_cache())
    if refresh:
        pt.PivotCache().Refresh()
    for spec in fields:
        name, area = str(spec["field"]).strip(), spec.get("area")
        by_caption = [d for d in _data_fields(pt) if str(d.Name).strip().casefold() == name.casefold()]
        by_source = [d for d in _data_fields(pt) if str(d.SourceName).casefold() == name.casefold()]
        source = next((f for f in _source_fields(pt) if name.casefold() in (str(f.Name).casefold(), str(_try(lambda: f.SourceName, "")).casefold())), None)
        if not by_caption and source is None:
            raise ValueError(f"Field {name!r} not found. Fields: {[str(f.Name) for f in _source_fields(pt)][:60]}")
        fn = _FUNCTIONS[spec["function"]] if spec.get("function") else None
        placed = source is not None and int(source.Orientation) in (1, 2, 3)
        if by_caption:
            if area not in (None, "values", "remove"):
                raise ValueError(f"{name!r} is a value field; use its source field {by_caption[0].SourceName!r} for {area}")
            target, is_data = by_caption[0], True
        elif area == "values":
            twin = next((d for d in by_source if int(d.Function) == (fn or -4157)), None)
            if twin is not None:
                raise ValueError(f"{name!r} is already in values as {twin.Name!r}; leave out area to change it")
            target, is_data = pt.AddDataField(source), True
        elif area in ("rows", "columns", "filters") or (placed and fn is None and not spec.get("number_format")):
            target, is_data = source, False
        elif by_source:
            if len(by_source) > 1:
                raise ValueError(f"{name!r} is in values more than once; use one of {[str(d.Name) for d in by_source]}")
            target, is_data = by_source[0], True
        else:
            raise ValueError(f"{name!r} is not in the {'values' if fn or spec.get('number_format') else 'PivotTable'}; give area to add it")

        if area == "remove":
            target.Orientation = 0
            continue
        if not is_data and area and int(target.Orientation) != _AREAS[area]:
            target.Orientation = _AREAS[area]
        if is_data and fn is not None:
            target.Function = fn
        if is_data and spec.get("number_format"):
            target.NumberFormat = spec["number_format"]
        if spec.get("caption"):
            cap = str(spec["caption"])
            if is_data and any(str(f.Name).casefold() == cap.casefold() for f in _source_fields(pt)):
                raise ValueError(f"Caption {cap!r} is already a field name; add a trailing space or pick another")
            target.Caption = cap
        if spec.get("subtotals") is not None:
            if is_data:
                raise ValueError("subtotals applies to row and column fields")
            target.Subtotals = (bool(spec["subtotals"]),) + (False,) * 11
        if spec.get("items") is not None:
            if is_data:
                raise ValueError(f"items filters row, column and filter fields, not the value field {name!r}")
            _set_items(target, spec["items"])
        if spec.get("position") is not None:
            target.Position = int(spec["position"])
    for attr, v in totals.items():
        setattr(pt, attr, v)


def _excel_edit_pivot_sync(
    action: str = "list",
    sheet: str | int | None = None,
    pivot: str | int | None = None,
    fields: list[dict[str, Any]] | None = None,
    source_range: str | None = None,
    refresh: bool = False,
    row_totals: bool | None = None,
    column_totals: bool | None = None,
    allow_overwrite: bool = False,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    act = action.strip().lower()
    all_sheets = [wb.Worksheets(i) for i in range(1, int(wb.Worksheets.Count) + 1)]
    if act == "list":
        found = [(ws, i, pt) for ws in ([_sheet(wb, sheet)] if sheet not in (None, "") else all_sheets) for i, pt in enumerate(_pivots(ws))]
        out: dict[str, Any] = {"count": len(found), "pivot_tables": [_pivot_info(ws, pt, i) for ws, i, pt in found[:20]]}
        if len(found) > 20:
            out["truncated"] = f"20 of {len(found)} PivotTables listed; give sheet"
        return out
    if act != "update":
        raise ValueError(f"Unsupported pivot action: {action}. Use list or update.")

    ws, pt = _find_object(wb, sheet, pivot, "pivot", _pivots)
    if ws.ProtectContents:
        raise ValueError(f"Sheet '{ws.Name}' is protected")
    if pt.PivotCache().OLAP:
        raise ValueError("PivotTables on the data model or a cube are not supported")
    specs = []
    for spec in fields or []:
        spec = {**spec}
        if spec.get("field") in (None, ""):
            raise ValueError("Every fields item needs field")
        for key, allowed in (("area", _AREAS), ("function", _FUNCTIONS)):
            if spec.get(key) is not None:
                spec[key] = str(spec[key]).strip().lower()
                if spec[key] not in allowed:
                    raise ValueError(f"{key} must be one of {list(allowed)}, not {spec[key]!r}")
        if len(spec) == 1:
            raise ValueError(f"Nothing to change for field {spec['field']!r}")
        specs.append(spec)
    totals = {k: bool(v) for k, v in (("RowGrand", row_totals), ("ColumnGrand", column_totals)) if v is not None}
    if not specs and not totals and not source_range and not refresh:
        raise ValueError("Nothing to update")
    src, src_text = None, ""
    if source_range:
        src, table = _source_range(wb, ws, source_range)
        if int(src.Areas.Count) > 1 or int(src.Rows.Count) < 2:
            raise ValueError("The source must be one block with a header row and data")
        heads = [_label(v) for v in _grid(src.Rows(1).Value)[0]]
        if "" in heads:
            raise ValueError(f"The source has an empty header in column {_num_to_col(int(src.Column) + heads.index(''))}")
        info = _pivot_info(ws, pt, 0)
        going = {str(s["field"]).casefold() for s in specs if s.get("area") == "remove"}
        used = [e["field"] for k in ("rows", "columns", "filters", "values") for e in info[k] if not {e["field"].casefold(), str(e.get("caption", "")).casefold()} & going]
        lost = [u for u in dict.fromkeys(used) if u.casefold() not in {h.casefold() for h in heads}]
        if lost:
            raise ValueError(f"The new source has no column for fields in use: {lost}. Its columns: {heads}")
        r, c = int(src.Row), int(src.Column)
        src_text = table or f"{_quoted(str(src.Parent.Name))}!R{r}C{c}:R{r + int(src.Rows.Count) - 1}C{c + int(src.Columns.Count) - 1}"

    index = [str(p.Name) for p in _pivots(ws)].index(str(pt.Name))
    warnings = []
    if refresh and not source_range:
        cache = int(pt.CacheIndex)
        shared = [f"{_quoted(str(w.Name))}: {p.Name}" for w in all_sheets for p in _pivots(w) if str(w.Name) != str(ws.Name) and int(p.CacheIndex) == cache]
        if shared:
            warnings.append(f"These PivotTables share the data and were refreshed too: {shared}")
    with _quiet(app):
        # Excel silently overwrites cells a growing PivotTable reaches, so try everything on a copy of the sheet first.
        old = [Ref("", *_corners(p.TableRange2)) for p in _pivots(ws)]
        state = int(ws.Visible)
        scratch = None
        try:
            if state != -1:
                ws.Visible = -1
            ws.Copy()
            if str(app.ActiveWorkbook.Name) == str(wb.Name):
                raise RuntimeError("Excel did not copy the sheet for the trial run; nothing was changed")
            scratch = app.ActiveWorkbook
            copy = scratch.Worksheets(1)
            _update_pivot(_pivots(copy)[index], (lambda: scratch.PivotCaches().Create(1, src)) if src is not None else None, refresh, specs, totals)
            new = [Ref("", *_corners(p.TableRange2)) for p in _pivots(copy)]
        finally:
            if scratch is not None:
                scratch.Close(False)
            if state != -1:
                ws.Visible = state
        book = _Book(app, wb)
        hit = [f"{_num_to_col(c)}{r}" for ref in new for r, c, _, _ in book.cells(ref._replace(sheet=str(ws.Name))) if not any(o.has(r, c) for o in old)]
        if hit and not allow_overwrite:
            raise ValueError(f"The PivotTable would grow over {len(hit)} filled cells on '{ws.Name}' ({', '.join(hit[:10])}). Move them, or set allow_overwrite=true. Nothing was changed.")
        _update_pivot(pt, (lambda: wb.PivotCaches().Create(1, src_text)) if src is not None else None, refresh, specs, totals)
    if hit:
        warnings.append(f"Overwrote {len(hit)} cells: {', '.join(hit[:10])}")
    result: dict[str, Any] = {"action": act, "pivot_table": _pivot_info(ws, pt, index)}
    if warnings:
        result["warnings"] = warnings
    return result


def _corners(rng: Any) -> tuple[int, int, int, int]:
    r, c = int(rng.Row), int(rng.Column)
    return r, c, r + int(rng.Rows.Count) - 1, c + int(rng.Columns.Count) - 1


# --- navigation, called by the server ---------------------------------------------------------------

def _goto_sync(sheet: str, range_addr: str, workbook_name: str | None = None) -> dict[str, Any]:
    app, wb = _get_excel_and_wb(workbook_name)
    ws = _sheet(wb, sheet)
    if int(ws.Visible) != -1:
        raise ValueError(f"Sheet '{ws.Name}' is hidden")
    try:
        rng = ws.Range(range_addr)
    except pywintypes.com_error as exc:
        raise ValueError(f"Invalid range: {range_addr}") from exc
    window = wb.Windows(1)
    if int(window.WindowState) == -4140:  # minimised
        window.WindowState = -4143
    window.Activate()
    ws.Activate()
    app.Goto(rng, True)
    try:
        import win32gui

        win32gui.SetForegroundWindow(int(window.Hwnd))
    except Exception:
        pass  # Windows may refuse to let a background process raise a window
    return {"workbook": str(wb.Name), "sheet": str(ws.Name), "range": _addr(rng)}


def goto(sheet: str, range_addr: str, workbook_name: str | None = None) -> dict[str, Any]:
    """Show a range to the user: activate its window and sheet, select it and scroll to it."""
    return run_com(_goto_sync, sheet, range_addr, workbook_name)


# --- registration -----------------------------------------------------------------------------------

def excel_trace_formula(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_trace_formula_sync, **kwargs)


def excel_find_errors(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_find_errors_sync, **kwargs)


def excel_edit_chart(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_edit_chart_sync, **kwargs)


def excel_edit_pivot(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_edit_pivot_sync, **kwargs)


SCHEMAS: list[dict[str, Any]] = [
    tool(
        "excel_trace_formula",
        "Show which cells a cell's formula uses (precedents) or which formulas use it (dependents), across sheets, names and tables.",
        {
            "cell": {"type": "string"},
            "sheet": {},
            "direction": {"type": "string", "enum": ["precedents", "dependents", "both"], "default": "precedents"},
            "depth": {"type": "integer", "default": 2},
            "max_results": {"type": "integer", "default": 60},
            "workbook_name": {"type": "string"},
        },
        ["cell"],
    ),
    tool(
        "excel_find_errors",
        "Find error cells in a sheet (or the whole workbook) grouped by root cause with the reason; also warns about numbers stored as text and inconsistent formulas.",
        {
            "sheet": {"description": "Omit for the whole workbook"},
            "max_results": {"type": "integer", "default": 30},
            "workbook_name": {"type": "string"},
        },
    ),
    tool(
        "excel_edit_chart",
        "List charts with their settings, or update an existing one. Only the given settings change; create charts with excel_manage_objects.",
        {
            "action": {"type": "string", "enum": ["list", "update"], "default": "list"},
            "sheet": {},
            "chart": {"description": "Name or 0-based index"},
            "chart_type": {"type": "string", "enum": list(_CHART_TYPES)},
            "title": {"type": "string", "description": "Empty removes it"},
            "axes": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "axis": {"type": "string", "enum": list(_AXES)},
                        "title": {"type": "string"},
                        "min": {"description": "Number or auto"},
                        "max": {"description": "Number or auto"},
                        "number_format": {"type": "string"},
                    },
                    "required": ["axis"],
                },
            },
            "legend": {"type": "string", "enum": ["none", *_LEGEND]},
            "data_labels": {"type": "string", "enum": ["none", "value", "percent", "category_percent"]},
            "source_range": {"type": "string", "description": "Sheet!A1:D9 or a table name"},
            "series_in": {"type": "string", "enum": ["rows", "columns"]},
            "series": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "series": {"description": "Current name or 0-based index"},
                        "name": {"type": "string"},
                        "color": {"description": "Hex, or a list of hex per point (pie)"},
                    },
                    "required": ["series"],
                },
            },
            "dest_cell": {"type": "string", "description": "Move the top left corner here"},
            "left": {"type": "number"},
            "top": {"type": "number"},
            "width": {"type": "number"},
            "height": {"type": "number"},
            "workbook_name": {"type": "string"},
        },
    ),
    tool(
        "excel_edit_pivot",
        "List PivotTables with source and fields, or update an existing one. Create PivotTables with excel_manage_objects.",
        {
            "action": {"type": "string", "enum": ["list", "update"], "default": "list"},
            "sheet": {},
            "pivot": {"description": "Name or 0-based index"},
            "fields": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "field": {"type": "string", "description": "Source column, or caption of a value field"},
                        "area": {"type": "string", "enum": list(_AREAS), "description": "Adds, moves or removes; omit to change a placed field"},
                        "position": {"type": "integer", "description": "1 = first"},
                        "function": {"type": "string", "enum": list(_FUNCTIONS)},
                        "number_format": {"type": "string"},
                        "caption": {"type": "string"},
                        "items": {"type": "array", "items": {}, "description": "Items to show; [] shows all"},
                        "subtotals": {"type": "boolean"},
                    },
                    "required": ["field"],
                },
            },
            "source_range": {"type": "string", "description": "Sheet!A1:D9 or a table name"},
            "refresh": {"type": "boolean", "default": False},
            "row_totals": {"type": "boolean", "description": "Grand total column"},
            "column_totals": {"type": "boolean", "description": "Grand total row"},
            "allow_overwrite": {"type": "boolean", "default": False},
            "workbook_name": {"type": "string"},
        },
    ),
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {
    "excel_trace_formula": excel_trace_formula,
    "excel_find_errors": excel_find_errors,
    "excel_edit_chart": excel_edit_chart,
    "excel_edit_pivot": excel_edit_pivot,
}
READ_ONLY: set[str] = {"excel_trace_formula", "excel_find_errors"}
