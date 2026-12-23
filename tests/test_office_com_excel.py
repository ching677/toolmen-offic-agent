"""Live tests for excel_data and excel_analysis against real Excel.

Every test works in its own new workbook, addressed by name. Excel is only closed if this file started it.
"""

from __future__ import annotations

import datetime as dt
import gc

import pytest

from src.com_worker import run_com
from src.office import excel_analysis as xa
from src.office import excel_data as xd
from src.office import excel, excel_log, places
from src.office.common import get_active_app, get_or_launch_app


@pytest.fixture(scope="module")
def excel_app():
    ref = {}

    def start():
        ref["app"], ref["launched"] = get_or_launch_app("Excel.Application")

    def stop():
        app, launched = ref.pop("app"), ref.pop("launched")
        if launched and app.Workbooks.Count == 0:
            app.Quit()
        del app
        gc.collect()

    run_com(start)
    yield ref
    run_com(stop)


class Book:
    """A scratch workbook. All access goes through the COM thread and keeps no references outside it."""

    def __init__(self, ref):
        self._ref = ref
        self.name = run_com(lambda: str(ref["app"].Workbooks.Add().Name))
        self.do(lambda wb: [wb.Worksheets(1).Delete() for _ in range(wb.Worksheets.Count - 1)] and None)

    def do(self, fn):
        return run_com(lambda: fn(self._ref["app"].Workbooks(self.name)))

    def sheet(self, name, rows=None, at="A1"):
        def add(wb):
            ws = wb.Worksheets.Add(None, wb.Worksheets(wb.Worksheets.Count))
            ws.Name = name
            if rows:
                first = ws.Range(at)
                last = ws.Cells(first.Row + len(rows) - 1, first.Column + len(rows[0]) - 1)
                ws.Range(first, last).Formula = tuple(tuple("" if c is None else c for c in r) for r in rows)
        self.do(add)

    def set(self, sheet, addr, value):
        self.do(lambda wb: setattr(wb.Worksheets(sheet).Range(addr), "Formula", value))

    def get(self, sheet, addr):
        v = self.do(lambda wb: wb.Worksheets(sheet).Range(addr).Value)
        return [list(r) for r in v] if isinstance(v, tuple) else v

    def col(self, sheet, addr):
        return [r[0] for r in self.get(sheet, addr)]

    def visible(self, sheet, first, last):
        return self.do(lambda wb: [i for i in range(first, last + 1) if not wb.Worksheets(sheet).Rows(i).Hidden])

    def table(self, sheet, addr, name):
        def add(wb):
            ws = wb.Worksheets(sheet)
            ws.ListObjects.Add(1, ws.Range(addr), None, 1).Name = name
        self.do(add)

    def snapshot(self):
        """Formulas, selection and window state, to prove that a reading tool left no trace."""
        def read(wb):
            sheets = {str(ws.Name): (str(ws.UsedRange.Address), ws.UsedRange.Formula, int(ws.Shapes.Count)) for ws in wb.Worksheets}
            return sheets, str(wb.ActiveSheet.Name), str(wb.Windows(1).RangeSelection.Address), int(wb.Application.Workbooks.Count)
        return self.do(read)


@pytest.fixture
def book(excel_app):
    b = Book(excel_app)
    yield b
    b.do(lambda wb: wb.Close(False))


SALES = [
    ["地區", "產品", "日期", "金額"],
    ["北區", "蘋果", "=DATE(2024,1,5)", 1200],
    ["南區", "香蕉", "=DATE(2024,2,1)", 300],
    ["北區", "香蕉", "=DATE(2024,3,9)", 4500],
    ["東區", "A*b", "=DATE(2024,2,1)", 300],
    ["南區", "蘋果", "=DATE(2023,12,31)", 800],
    ["北區", None, "=DATE(2024,1,5)", 50],
]


def _sales(book, sheet="銷售 資料"):
    book.sheet(sheet, SALES)

    def fix(wb):
        ws = wb.Worksheets(sheet)
        ws.Range("C2:C7").Value2 = ws.Range("C2:C7").Value2
        ws.Range("C2:C7").NumberFormat = "yyyy/m/d"
        ws.Range("D2:D7").NumberFormat = "#,##0"
    book.do(fix)
    return {"sheet": sheet, "range_addr": "A1:D7", "workbook_name": book.name}


# --- sort -------------------------------------------------------------------------------------------

def test_sort_range_by_two_keys_keeps_rows(book):
    at = _sales(book)
    before = {tuple(r) for r in book.get(at["sheet"], "A2:D7")}
    r = xd.excel_sort(keys=[{"column": "地區"}, {"column": "D", "order": "desc"}], has_header=True, **at)
    rows = book.get(at["sheet"], "A1:D7")
    assert rows[0] == ["地區", "產品", "日期", "金額"]
    assert {tuple(x) for x in rows[1:]} == before
    assert [x[3] for x in rows[1:] if x[0] == "北區"] == [4500, 1200, 50]
    assert len({x[0] for x in rows[1:4]}) == 1
    assert r["rows_sorted"] == 6 and r["keys"][0] == {"column": "A", "header": "地區", "order": "asc"}


def test_sort_without_header_and_refusals(book):
    book.sheet("S", [[3, "c", 9], [1, "a", 8], [2, "b", 7]])
    w = {"sheet": "S", "workbook_name": book.name}
    with pytest.raises(ValueError, match="has_header"):
        xd.excel_sort(keys=[{"column": "A"}], range_addr="A1:C3", **w)
    with pytest.raises(ValueError, match="Column C next to"):
        xd.excel_sort(keys=[{"column": "A"}], range_addr="A1:B3", has_header=False, **w)
    with pytest.raises(ValueError, match="not a header"):
        xd.excel_sort(keys=[{"column": "Z"}], range_addr="A1:C3", has_header=False, **w)
    assert book.col("S", "A1:A3") == [3, 1, 2]
    xd.excel_sort(keys=[{"column": "A"}], range_addr="A1:B3", has_header=False, allow_split_rows=True, **w)
    assert book.get("S", "A1:C3") == [[1, "a", 9], [2, "b", 8], [3, "c", 7]]
    book.do(lambda wb: setattr(wb.Worksheets("S").Range("E1:E2"), "FormulaArray", "=A1:A2*2"))
    with pytest.raises(ValueError, match="array formulas"):
        xd.excel_sort(keys=[{"column": "A"}], range_addr="A1:E3", has_header=False, **w)
    book.set("S", "A2", "")  # merging cells that both hold data opens a dialog
    book.do(lambda wb: wb.Worksheets("S").Range("A1:A2").Merge())
    with pytest.raises(ValueError, match="merged"):
        xd.excel_sort(keys=[{"column": "B"}], range_addr="A1:C3", has_header=False, **w)


def test_sort_table_with_totals_and_formulas(book):
    book.sheet("表 1", [["品名", "數量", "雙倍", "累計"], ["b", 2, "=B2*2", "=B2"], ["c", 3, "=B3*2", "=D2+B3"], ["a", 1, "=B4*2", "=D3+B4"]])
    book.table("表 1", "A1:D4", "庫存")
    book.do(lambda wb: setattr(wb.Worksheets("表 1").ListObjects("庫存"), "ShowTotals", True))
    r = xd.excel_sort(keys=[{"column": "數量", "order": "desc"}], table="庫存", workbook_name=book.name)
    assert r["table"] == "庫存" and r["range"] == "A1:D4"
    assert book.col("表 1", "A1:A4") == ["品名", "c", "b", "a"]
    assert book.col("表 1", "C2:C4") == [6, 4, 2]
    assert "3 of 6" in r["warnings"][0] or "2 of 6" in r["warnings"][0]
    assert book.do(lambda wb: wb.Worksheets("表 1").ListObjects("庫存").TotalsRowRange.Row) == 5
    with pytest.raises(ValueError, match="overlaps table"):
        xd.excel_sort(keys=[{"column": "數量"}], sheet="表 1", range_addr="A2:B3", has_header=False, workbook_name=book.name)


# --- filter -----------------------------------------------------------------------------------------

@pytest.mark.parametrize(
    "conditions, rows",
    [
        ([{"column": "金額", "op": "eq", "value": 1200}], [2]),
        ([{"column": "金額", "op": "in", "value": [1200, "300"]}], [2, 3, 5]),
        ([{"column": "金額", "op": "between", "value": [300, 1200]}], [2, 3, 5, 6]),
        ([{"column": "D", "op": "ne", "value": 300}], [2, 4, 6, 7]),
        ([{"column": "金額", "op": "top", "value": 2}], [2, 4]),
        ([{"column": "產品", "op": "eq", "value": "A*b"}], [5]),
        ([{"column": "產品", "op": "contains", "value": "蕉"}], [3, 4]),
        ([{"column": "產品", "op": "not_contains", "value": "蕉"}], [2, 5, 6, 7]),
        ([{"column": "產品", "op": "blank"}], [7]),
        ([{"column": "產品", "op": "not_blank"}], [2, 3, 4, 5, 6]),
        ([{"column": "產品", "op": "in", "value": ["蘋果", ""]}], [2, 6, 7]),
        ([{"column": "日期", "op": "in", "value": ["2024-02-01", "2023-12-31"]}], [3, 5, 6]),
        ([{"column": "日期", "op": "eq", "value": "2024-01-05"}], [2, 7]),
        ([{"column": "日期", "op": "gt", "value": "2024-01-05"}], [3, 4, 5]),
        ([{"column": "日期", "op": "between", "value": ["2024-01-01", "2024-02-01"]}], [2, 3, 5, 7]),
        ([{"column": "地區", "op": "in", "value": ["北區"]}, {"column": "金額", "op": "ge", "value": 1000}], [2, 4]),
        ([{"column": "產品", "op": "eq", "value": "鳳梨"}], []),
    ],
)
def test_filter_operators(book, conditions, rows):
    at = _sales(book)
    r = xd.excel_filter(action="apply", filters=conditions, **at)
    assert book.visible(at["sheet"], 2, 7) == rows
    assert r["visible_rows"] == len(rows) and r["total_rows"] == 6
    assert ("Not found" in str(r.get("warnings"))) == (rows == [])
    assert "matched other rows" not in str(r.get("warnings"))


def test_filter_read_replace_clear_and_narrow_columns(book):
    at = _sales(book)
    where = {"sheet": at["sheet"], "workbook_name": book.name}
    book.do(lambda wb: setattr(wb.Worksheets(at["sheet"]).Range("C:D"), "ColumnWidth", 1))
    xd.excel_filter(action="apply", filters=[{"column": "日期", "op": "in", "value": ["2024-02-01", "2023-12-31"]}], **at)
    assert book.visible(at["sheet"], 2, 7) == [3, 5, 6]
    r = xd.excel_filter(action="apply", filters=[{"column": "金額", "op": "in", "value": [1200, 4500]}], **where)
    assert book.visible(at["sheet"], 2, 7) == [2, 4]
    read = xd.excel_filter(**where)
    assert read["filters"][0]["visible_rows"] == 2
    assert [c["header"] for c in read["filters"][0]["conditions"]] == ["金額"]
    with pytest.raises(ValueError, match="hidden"):
        xd.excel_sort(keys=[{"column": "D"}], has_header=True, **at)
    cleared = xd.excel_filter(action="clear", **where)
    assert cleared["filters"][0]["visible_rows"] == 6 and book.visible(at["sheet"], 2, 7) == [2, 3, 4, 5, 6, 7]
    with pytest.raises(ValueError, match="between"):
        xd.excel_filter(action="apply", filters=[{"column": "金額", "op": "between", "value": 5}], **at)


def test_filter_table_with_totals(book):
    at = _sales(book)
    book.table(at["sheet"], "A1:D7", "銷售表")
    book.do(lambda wb: setattr(wb.Worksheets(at["sheet"]).ListObjects("銷售表"), "ShowTotals", True))
    r = xd.excel_filter(action="apply", table="銷售表", filters=[{"column": "地區", "op": "eq", "value": "南區"}], workbook_name=book.name)
    assert (r["visible_rows"], r["total_rows"]) == (2, 6)
    assert book.visible(at["sheet"], 2, 8) == [3, 6, 8]
    r = xd.excel_filter(action="clear", table="銷售表", workbook_name=book.name)
    assert r["filters"][0]["visible_rows"] == 6


def test_filter_decimals_in_general_format(book):
    book.sheet("D", [["x"], [3.14159], [2.5], [0.1], ["=0.1+0.2"], [7]])
    book.do(lambda wb: setattr(wb.Worksheets("D").Range("A:A"), "ColumnWidth", 3))
    r = xd.excel_filter(action="apply", sheet="D", range_addr="A1:A6", filters=[{"column": "x", "op": "in", "value": [3.14159, 0.1, 2.5]}], workbook_name=book.name)
    assert book.visible("D", 2, 6) == [2, 3, 4], r


# --- remove duplicates ------------------------------------------------------------------------------

def test_remove_duplicates_preview_then_apply(book):
    at = _sales(book)
    before = book.snapshot()
    p = xd.excel_remove_duplicates(columns=["地區"], has_header=True, dry_run=True, **at)
    assert book.snapshot() == before
    assert (p["would_remove"], p["would_remain"]) == (3, 3)
    assert [(d["row"], d["same_as_row"]) for d in p["duplicates"]] == [(4, 2), (6, 3), (7, 2)]
    r = xd.excel_remove_duplicates(columns=["地區"], has_header=True, max_results=1, **at)
    assert (r["removed"], r["remaining"], r["range_after"]) == (3, 3, "A1:D4")
    assert "1 of 3" in r["truncated"] and "warnings" not in r
    assert book.col(at["sheet"], "A1:A5") == ["地區", "北區", "南區", "東區", None]
    assert book.col(at["sheet"], "D2:D4") == [1200, 300, 300]
    again = xd.excel_remove_duplicates(sheet=at["sheet"], range_addr="A1:D4", has_header=True, workbook_name=book.name)
    assert again["removed"] == 0


def test_remove_duplicates_in_table_with_formulas(book):
    book.sheet("T", [["鍵", "值", "計算"], ["a", 1, "=B2*2"], ["A", 1, "=B3*2"], ["b", 2, "=B4*2"], ["a", 1, "=B5*2"]])
    book.table("T", "A1:C5", "鍵表")
    p = xd.excel_remove_duplicates(table="鍵表", dry_run=True, workbook_name=book.name)
    assert [d["row"] for d in p["duplicates"]] == [3, 5]
    r = xd.excel_remove_duplicates(table="鍵表", workbook_name=book.name)
    assert (r["removed"], r["remaining"], r["range_after"]) == (2, 2, "A1:C3")
    assert book.get("T", "A2:C3") == [["a", 1, 2], ["b", 2, 4]]


# --- trace ------------------------------------------------------------------------------------------

def _refs(nodes):
    return {n["ref"]: n for n in nodes}


def _model(book):
    book.sheet("輸入 資料", [["項目", "金額", "稅率"], ["甲", 100, 0.05], ["乙", 200, None], ["丙", 300, None]])
    book.sheet("Calc", [["=SUM('輸入 資料'!$B$2:$B$4)", "=A1*稅率", "=SUM(LOG10(100),A1:B1)", '="A9"&"\'輸入 資料\'!B2"']])
    book.do(lambda wb: wb.Names.Add("稅率", "='輸入 資料'!$C$2") and None)
    book.set("Calc", "B1", "=A1*稅率")
    book.sheet("It's", [["=Calc!B1+SUM(Calc!A:A)", "=SUM(Calc!1:1)", "='輸入 資料'!B2*2"]])


def test_trace_precedents_across_sheets_and_names(book):
    _model(book)
    before = book.snapshot()
    r = xa.excel_trace_formula(cell="A1", sheet="It's", depth=3, workbook_name=book.name)
    assert book.snapshot() == before
    n = _refs(r["precedents"])
    assert r["value"] == 630
    assert n["Calc!B1"]["formula"] == "=A1*稅率" and n["Calc!B1"]["value"] == 30
    assert n["Calc!A:A"]["non_empty"] == 1 and n["Calc!A:A"]["followed"] == ["A1"]
    assert n["'輸入 資料'!C2"]["via"] == "稅率" and n["'輸入 資料'!C2"]["depth"] == 2
    assert n["'輸入 資料'!B2:B4"]["sample"] == [100, 200, 300]
    shallow = xa.excel_trace_formula(cell="'It''s'!A1", depth=1, workbook_name=book.name)
    assert set(_refs(shallow["precedents"])) == {"Calc!B1", "Calc!A:A"} and "precedents_deeper" in shallow
    # Function names that look like cells and addresses inside text are not references.
    d1 = xa.excel_trace_formula(cell="D1", sheet="Calc", workbook_name=book.name)
    assert d1["precedents"] == []
    c1 = xa.excel_trace_formula(cell="C1", sheet="Calc", depth=1, workbook_name=book.name)
    assert set(_refs(c1["precedents"])) == {"Calc!A1:B1"}


def test_trace_dependents_across_sheets(book):
    _model(book)
    r = xa.excel_trace_formula(cell="B2", sheet="輸入 資料", direction="dependents", depth=3, workbook_name=book.name)
    n = _refs(r["dependents"])
    assert n["Calc!A1"]["depth"] == 1 and n["'It''s'!C1"]["depth"] == 1
    assert n["Calc!B1"]["depth"] == 2 and n["Calc!C1"]["depth"] == 2
    assert n["'It''s'!A1"]["depth"] == 2 and n["'It''s'!B1"]["depth"] == 2
    r = xa.excel_trace_formula(cell="C2", sheet="輸入 資料", direction="both", depth=1, workbook_name=book.name)
    assert [x["ref"] for x in r["dependents"]] == ["Calc!B1"] and r["precedents"] == []


def test_trace_table_references_and_blocks(book):
    book.sheet("表", [["品名", "單價 [元]", "數量", "小計"], ["a", 2, 3, None], ["b", 4, 5, None], ["c", 6, 7, None]])
    book.table("表", "A1:D4", "明細")
    book.set("表", "D2:D4", "=[@數量]*2")
    book.set("表", "F1", "=SUM(明細[小計])")
    book.set("表", "F2", "=SUM(明細[[#All],[數量]:[小計]])")
    book.set("表", "F3", "=SUM(明細)+SUM(明細[單價 '[元']])")
    book.set("表", "F4", "=COUNTA(明細[#Headers])")
    w = {"sheet": "表", "workbook_name": book.name}
    n = _refs(xa.excel_trace_formula(cell="F1", **w)["precedents"])
    assert n["表!D2:D4"]["via"] == "明細[小計]" and n["表!D2:D4"]["formula_cells"] == 3
    assert n["表!C2"]["depth"] == 2
    assert set(_refs(xa.excel_trace_formula(cell="F2", depth=1, **w)["precedents"])) == {"表!C1:D4"}
    assert set(_refs(xa.excel_trace_formula(cell="F3", depth=1, **w)["precedents"])) == {"表!A2:D4", "表!B2:B4"}
    assert set(_refs(xa.excel_trace_formula(cell="F4", depth=1, **w)["precedents"])) == {"表!A1:D1"}
    down = _refs(xa.excel_trace_formula(cell="C3", direction="dependents", depth=1, **w)["dependents"])
    assert "表!D3" in down and any(k.startswith("表!F2") for k in down)


def test_trace_limits_and_bad_input(book):
    book.sheet("L", [[1, "=$A$1+1"]] + [[i, "=$A$1+1"] for i in range(2, 30)])
    w = {"sheet": "L", "workbook_name": book.name}
    r = xa.excel_trace_formula(cell="A1", direction="dependents", **w)
    assert r["dependents"][0]["ref"] == "L!B1:B29" and r["dependents"][0]["cells"] == 29
    book.set("L", "D1", "=A1+A2+A3+A4+INDIRECT(\"A5\")")
    r = xa.excel_trace_formula(cell="D1", max_results=2, **w)
    assert len(r["precedents"]) == 2 and "2 references" in r["precedents_truncated"] and "INDIRECT" in r["notes"][0]
    with pytest.raises(ValueError, match="one cell"):
        xa.excel_trace_formula(cell="A1:B2", **w)
    with pytest.raises(ValueError, match="Worksheet not found"):
        xa.excel_trace_formula(cell="A1", sheet="沒有", workbook_name=book.name)


# --- errors -----------------------------------------------------------------------------------------

def test_find_errors_follows_chain_across_sheets(book):
    book.sheet("來源 1", [["總額", "人數", "平均"], [100, 0, "=A2/B2"], [100, None, "=A3/B3"]])
    book.sheet("彙總", [["='來源 1'!C2*2", "=A1+1", "=SUM(A1:B1)", "=IFERROR(A1,0)"]])
    book.sheet("報表", [["=彙總!C1"]])
    before = book.snapshot()
    r = xa.excel_find_errors(workbook_name=book.name)
    assert book.snapshot() == before
    assert r["error_cells"] == 6 and len(r["root_causes"]) == 1
    g = r["root_causes"][0]
    assert g["error"] == "#DIV/0!" and g["root"] == ["'來源 1'!C2:C3"]
    assert g["reasons"] == ["C2: divisor B2 is 0", "C3: divisor B3 is empty"]
    assert g["affected_count"] == 4 and set(g["affected"]) == {"彙總!A1:C1", "報表!A1"}
    only = xa.excel_find_errors(sheet="報表", workbook_name=book.name)
    assert only["error_cells"] == 1 and only["root_causes"][0]["root"] == ["'來源 1'!C2"]


def test_find_errors_reasons(book):
    book.sheet("價目", [["A01", 10], ["A02 ", 20], [5, 30], ["x", "=NA()"]])
    cases = {
        "A1": ('=VLOOKUP("A99",價目!A1:B4,2,FALSE)', "#N/A", "is not in"),
        "A3": ("=VLOOKUP(K1,價目!A1:B4,2,FALSE)", "#N/A", "as a number, not as text"),
        "A5": ("=VLOOKUP(K2,價目!A1:B4,9,FALSE)", "#REF!", "has only 2"),
        "A7": ("=K3+1", "#VALUE!", "K3 holds text '三'"),
        "A9": ("=SQRT(K4)", "#NUM!", "K4 = -4"),
        "A11": ("=沒定義*2", "#NAME?", "not a defined name"),
        "A13": ("=NOSUCHFN(K4)", "#NAME?", "NOSUCHFN"),
        "A15": ("=SUM(K1:K2 M1:M2)", "#NULL!", "do not overlap"),
        "A17": ("=AVERAGE(M1:M3)", "#DIV/0!", "too few numbers"),
        "A19": ("=SUM(#REF!)", "#REF!", "deleted"),
        "A21": ('=K4/(1-1)&"a/b"', "#DIV/0!", "divisor (1-1) is 0"),
        "A23": ('=FIND("z",K3)', "#VALUE!", "does not occur"),
        "A25": ("=INDEX(價目!A1:B4,9,1)", "#REF!", "outside"),
        "A27": ("=MATCH(M1,價目!A1:A4,0)", "#N/A", "empty"),
    }
    book.sheet("錯誤", [[None]])
    for addr, (formula, _, _) in cases.items():
        book.set("錯誤", addr, formula)
    book.set("錯誤", "K1", "'5")
    book.set("錯誤", "K2", "A01")
    book.set("錯誤", "K3", "三")
    book.set("錯誤", "K4", -4)
    r = xa.excel_find_errors(sheet="錯誤", workbook_name=book.name)
    got = {g["root"][0].split("!")[-1]: g for g in r["root_causes"]}
    problems = {a: (got.get(a) or {}).get("reasons") for a, (_, err, why) in cases.items() if a not in got or got[a]["error"] != err or why not in got[a]["reasons"][0]}
    assert problems == {}


def test_find_errors_long_chain_mixed_roots_and_circular(book):
    book.sheet("長", [["=NA()", None, "=1/0", "=A1+C1"]] + [[f"=A{i}+1", None, None, None] for i in range(1, 3000)])
    r = xa.excel_find_errors(sheet="長", workbook_name=book.name)
    assert r["error_cells"] == 3002 and "followed 3000 of 3002" in r["capped"][0]
    first = r["root_causes"][0]
    assert first["root"] == ["長!A1"] and first["reasons"] == ["NA() is written in the formula"] and first["affected_count"] >= 2990
    book.sheet("貼上", [["#N/A", "=A1*2"]])
    g = xa.excel_find_errors(sheet="貼上", workbook_name=book.name)["root_causes"][0]
    assert "typed or pasted" in g["reasons"][0] and g["affected"] == ["貼上!B1"]


def test_find_errors_warnings_and_clean_sheet(book):
    book.sheet("W", [["量", "倍", "碼"], [1, "=A2*2", "'0012"], [2, "=A3*2", "'0013"], [3, "=A4*3", "x"], [4, "=A5*2", "x"], [5, 99, "x"], [6, "=A7*2", "x"], ["'7", "=A8*2", "x"], ["'1,200", "=A9*2", "x"]])
    r = xa.excel_find_errors(sheet="W", workbook_name=book.name)
    assert r["error_cells"] == 0 and r["root_causes"] == []
    assert r["warnings"]["numbers_stored_as_text"]["blocks"] == [{"range": "W!A8:A9", "sample": "7"}]
    odd = r["warnings"]["inconsistent_formulas"]["list"]
    assert [(o["cell"], o.get("formula"), o.get("typed_value")) for o in odd] == [("W!B4", "=A4*3", None), ("W!B6", None, 99)]
    book.sheet("空白")
    assert xa.excel_find_errors(sheet="空白", workbook_name=book.name) == {"scope": "空白", "error_cells": 0, "root_causes": [], "warnings": {}}


# --- charts -----------------------------------------------------------------------------------------

def _chart(book, sheet="圖 表", kind=51):
    book.sheet(sheet, [["月份", "營收", "成本"], ["一月", 10, 5], ["二月", 20, 8], ["三月", 15, 9], ["四月", 30, 11]])

    def add(wb):
        ws = wb.Worksheets(sheet)
        co = ws.ChartObjects().Add(300, 10, 300, 200)
        co.Name = "圖A"
        co.Chart.ChartType = kind
        co.Chart.SetSourceData(ws.Range("A1:C4"))
    book.do(add)


def test_edit_chart_settings(book):
    _chart(book)
    listed = xa.excel_edit_chart(workbook_name=book.name)["charts"]
    assert [s["name"] for s in listed[0]["series"]] == ["營收", "成本"] and listed[0]["type"] == "column"
    r = xa.excel_edit_chart(
        action="update", chart="圖A", title="季報", legend="bottom", data_labels="value",
        axes=[{"axis": "x", "title": "月"}, {"axis": "y", "title": "萬元", "min": 0, "max": 50, "number_format": "#,##0"}],
        series=[{"series": "成本", "name": "支出", "color": "#FF0000"}], dest_cell="E10", width=400, height=250, workbook_name=book.name,
    )["chart"]

    def state(wb):
        co = wb.Worksheets("圖 表").ChartObjects(1)
        ch = co.Chart
        y = ch.Axes(2)
        return (wb.Worksheets("圖 表").ChartObjects().Count, ch.ChartTitle.Text, ch.Legend.Position, ch.Axes(1).AxisTitle.Text, y.AxisTitle.Text, y.MinimumScale, y.MaximumScale,
                y.TickLabels.NumberFormat, ch.SeriesCollection(2).Name, int(ch.SeriesCollection(2).Format.Fill.ForeColor.RGB), ch.SeriesCollection(1).HasDataLabels, co.TopLeftCell.Address, round(co.Width), round(co.Height))
    assert book.do(state) == (1, "季報", -4107, "月", "萬元", 0, 50, "#,##0", "支出", 255, True, "$E$10", 400, 250)
    assert r["series"][1]["color"] == "#FF0000" and r["name"] == "圖A" and r["axes"]["y"]["max"] == 50
    r = xa.excel_edit_chart(action="update", chart=0, sheet="圖 表", title="", legend="none", data_labels="none", axes=[{"axis": "y", "max": "auto", "title": ""}], workbook_name=book.name)["chart"]
    assert r["title"] is None and r["legend"] == "none" and r["axes"]["y"]["max_auto"] and r["axes"]["y"]["title"] is None


def test_edit_chart_type_source_and_refusals(book):
    _chart(book)
    w = {"action": "update", "chart": "圖A", "workbook_name": book.name}
    r = xa.excel_edit_chart(source_range="'圖 表'!A1:B5", chart_type="pie", data_labels="category_percent", series=[{"series": 0, "color": ["#FF0000", "#00FF00"]}], **w)["chart"]
    assert r["type"] == "pie" and len(r["series"]) == 1 and "$B$5" in r["series"][0]["formula"] and r["axes"] == {}
    assert book.do(lambda wb: [int(wb.Worksheets("圖 表").ChartObjects(1).Chart.SeriesCollection(1).Points(i).Format.Fill.ForeColor.RGB) for i in (1, 2)]) == [255, 65280]
    with pytest.raises(ValueError, match="no y axis"):
        xa.excel_edit_chart(title="不會套用", axes=[{"axis": "y", "min": 1}], **w)
    r = xa.excel_edit_chart(chart_type="line_markers", source_range="A1:C5", series_in="columns", series=[{"series": "成本", "color": "#0000FF"}], **w)["chart"]
    assert r["title"] != "不會套用" and r["type"] == "line_markers" and r["series"][1]["color"] == "#0000FF"
    with pytest.raises(ValueError, match="text categories"):
        xa.excel_edit_chart(axes=[{"axis": "x", "min": 1}], **w)
    with pytest.raises(ValueError, match="Series '沒有' not found"):
        xa.excel_edit_chart(title="不會套用", series=[{"series": "沒有", "color": "#000000"}], **w)
    with pytest.raises(ValueError, match="chart not found"):
        xa.excel_edit_chart(action="update", chart="B", title="x", workbook_name=book.name)
    with pytest.raises(ValueError, match="min must be below"):
        xa.excel_edit_chart(axes=[{"axis": "y", "min": 5, "max": 1}], **w)
    after = xa.excel_edit_chart(workbook_name=book.name)
    assert after["count"] == 1 and after["charts"][0]["title"] != "不會套用"


# --- PivotTables ------------------------------------------------------------------------------------

def _pivot(book):
    book.sheet("明細 表", [["地區", "產品", "年", "金額"], ["北", "A", 2023, 10], ["南", "A", 2024, 20], ["北", "B", 2024, 30], ["南", "B", 2023, 40], ["東", "A", 2024, 5], ["北", "A", 2024, 1]])
    book.sheet("樞紐")

    def add(wb):
        cache = wb.PivotCaches().Create(1, "'明細 表'!R1C1:R7C4")
        pt = cache.CreatePivotTable(wb.Worksheets("樞紐").Range("A3"), "樞紐1")
        pt.PivotFields("地區").Orientation = 1
        pt.AddDataField(pt.PivotFields("金額"))
    book.do(add)
    return {"action": "update", "pivot": "樞紐1", "workbook_name": book.name}


def test_edit_pivot_fields(book):
    w = _pivot(book)
    where = book.snapshot()[1:]
    p = xa.excel_edit_pivot(workbook_name=book.name)["pivot_tables"][0]
    assert p["source"] == "'明細 表'!A1:D7" and p["rows"] == [{"field": "地區"}] and p["unused"] == ["產品", "年"]
    assert p["values"][0]["function"] == "sum" and p["range"] == "A3:B7"
    p = xa.excel_edit_pivot(fields=[
        {"field": "產品", "area": "columns"}, {"field": "年", "area": "filters", "items": [2024]},
        {"field": "金額", "function": "average", "number_format": "#,##0.0", "caption": "平均金額"},
        {"field": "金額", "area": "values", "function": "count", "caption": "筆數"},
    ], **w)["pivot_table"]
    assert p["columns"] == [{"field": "產品"}] and p["filters"] == [{"field": "年", "items": ["2024"]}]
    assert [(v["caption"], v["function"]) for v in p["values"]] == [("平均金額", "average"), ("筆數", "count")]
    assert p["values"][0]["number_format"] == "#,##0.0"
    assert book.snapshot()[1:] == where  # same sheet, selection and open workbooks as before
    assert book.do(lambda wb: wb.Worksheets("樞紐").PivotTables(1).GetPivotData("筆數").Value) == 4
    p = xa.excel_edit_pivot(fields=[
        {"field": "筆數", "area": "remove"}, {"field": "產品", "area": "rows", "position": 1, "subtotals": False}, {"field": "地區", "items": ["北", "南"]},
        {"field": "年", "items": [2023, 2024]},
    ], row_totals=False, column_totals=False, **w)["pivot_table"]
    assert [f["field"] for f in p["rows"]] == ["產品", "地區"] and p["columns"] == [] and len(p["values"]) == 1
    assert p["rows"][1]["items"] == ["北", "南"] and not p["row_totals"] and not p["column_totals"]
    cells = [x for x in book.col("樞紐", "A1:A20") if x]
    assert "東" not in cells and "總計" not in cells
    p = xa.excel_edit_pivot(fields=[{"field": "地區", "items": []}, {"field": "年", "area": "remove"}], column_totals=True, **w)["pivot_table"]
    assert "items" not in p["rows"][1] and p["filters"] == [] and "東" in book.col("樞紐", "A1:A20")


def test_edit_pivot_on_hidden_sheet(book):
    w = _pivot(book)
    book.do(lambda wb: setattr(wb.Worksheets("樞紐"), "Visible", 0))
    p = xa.excel_edit_pivot(fields=[{"field": "產品", "area": "rows", "position": 1}], **w)["pivot_table"]
    assert [f["field"] for f in p["rows"]] == ["產品", "地區"]
    assert book.do(lambda wb: wb.Worksheets("樞紐").Visible) == 0


def test_edit_pivot_source_and_refresh(book):
    w = _pivot(book)
    book.set("明細 表", "D2", 1000)
    xa.excel_edit_pivot(refresh=True, **w)
    total = lambda: book.do(lambda wb: wb.Worksheets("樞紐").PivotTables(1).GetPivotData("金額").Value)
    assert total() == 1096
    p = xa.excel_edit_pivot(source_range="'明細 表'!A1:D3", **w)["pivot_table"]
    assert p["source"] == "'明細 表'!A1:D3" and total() == 1020
    book.table("明細 表", "A1:D7", "交易")
    p = xa.excel_edit_pivot(source_range="交易", refresh=True, **w)["pivot_table"]
    assert p["source"] == "交易" and total() == 1096
    book.set("明細 表", "D2", 0)
    xa.excel_edit_pivot(refresh=True, **w)
    assert total() == 96
    with pytest.raises(ValueError, match="no column for fields in use"):
        xa.excel_edit_pivot(source_range="'明細 表'!A1:C7", **w)


def test_edit_pivot_refuses_without_changes(book):
    w = _pivot(book)
    book.set("樞紐", "A9", "使用者備註")
    before = xa.excel_edit_pivot(workbook_name=book.name)
    books = book.snapshot()[3]
    for kwargs, message in [
        ({"fields": [{"field": "產品", "area": "rows"}]}, "grow over 1 filled cells"),
        ({"fields": [{"field": "產品", "area": "columns"}, {"field": "沒有", "area": "rows"}]}, "'沒有' not found"),
        ({"fields": [{"field": "地區", "items": ["西"]}]}, "no item"),
        ({"fields": [{"field": "金額", "area": "values"}]}, "already in values"),
        ({"fields": [{"field": "金額", "caption": "產品"}]}, "already a field name"),
        ({"fields": [{"field": "產品", "function": "sum"}]}, "not in the values"),
        ({"fields": [{"field": "金額", "function": "median"}]}, "function must be"),
        ({}, "Nothing to update"),
    ]:
        with pytest.raises(ValueError, match=message):
            xa.excel_edit_pivot(**kwargs, **w)
    assert xa.excel_edit_pivot(workbook_name=book.name) == before and book.snapshot()[3] == books
    assert book.get("樞紐", "A9") == "使用者備註"
    r = xa.excel_edit_pivot(fields=[{"field": "產品", "area": "rows"}], allow_overwrite=True, **w)
    assert "Overwrote 1" in r["warnings"][0]


# --- navigation and registration --------------------------------------------------------------------

def test_goto_selects_and_scrolls(book):
    book.sheet("2024", [["x"]])
    book.sheet("最後")
    assert xa.goto("2024", "C200:D210", book.name) == {"workbook": book.name, "sheet": "2024", "range": "C200:D210"}
    state = book.do(lambda wb: (wb.ActiveSheet.Name, wb.Windows(1).RangeSelection.Address, wb.Windows(1).ScrollRow, wb.Application.ActiveWorkbook.Name))
    assert state == ("2024", "$C$200:$D$210", 200, book.name)
    book.do(lambda wb: setattr(wb.Worksheets("最後"), "Visible", 0))
    with pytest.raises(ValueError, match="hidden"):
        xa.goto("最後", "A1", book.name)


def test_handlers_match_schemas():
    import inspect

    for module in (xd, xa):
        assert {s["function"]["name"] for s in module.SCHEMAS} == set(module.HANDLERS)
        for s in module.SCHEMAS:
            fn = getattr(module, f"_{s['function']['name']}_sync")
            assert set(s["function"]["parameters"]["properties"]) == set(inspect.signature(fn).parameters)


def test_active_app_is_shared(excel_app, book):
    assert run_com(lambda: get_active_app("Excel.Application") is not None)


def test_change_log_sheet(book):
    book.sheet("資料", [["a", 1]])
    book.do(lambda wb: wb.Worksheets("資料").Activate())
    assert excel_log.append([("=1+1", "寫入儲存格\n第一行"), ("整理", "排序")], book.name) == 2
    assert excel_log.append([("再改", "x" * 900)], book.name) == 4
    rows = book.get(excel_log.SHEET, "A1:C4")
    assert rows[0] == list(excel_log.HEADERS) and [r[1] for r in rows[1:]] == ["=1+1", "整理", "再改"] and len(rows[3][2]) == 900
    assert book.do(lambda wb: (wb.ActiveSheet.Name, wb.Worksheets(excel_log.SHEET).Range("B2").HasFormula)) == ("資料", False)
    assert places.listing("excel", book.name)[-1]["insert"] == "@工作表「AI 修改紀錄」"  # last, so sheet numbers stay the same


def test_new_and_copied_sheets_go_after(book):
    book.sheet("甲", [["a", 1]])
    book.sheet("乙")
    names = lambda: book.do(lambda wb: [ws.Name for ws in wb.Worksheets])  # noqa: E731
    first = names()[0]
    change = lambda **k: excel.excel_modify_workbook_structure(workbook_name=book.name, **k)["sheet"]  # noqa: E731
    assert change(action="add", new_name="最後") == "最後"
    assert change(action="add", new_name="甲後面", after_sheet="甲") == "甲後面"
    assert change(action="copy", sheet_name="甲", new_name="甲副本") == "甲副本"
    assert names() == [first, "甲", "甲副本", "甲後面", "乙", "最後"]
    assert book.get("甲副本", "A1:B1") == [["a", 1]]


def test_search_finds_typed_text_results_and_hidden_rows(book):
    book.sheet("找", [["apple", None], ["Apple pie", None], ["=40+2", None], ["藏起來的apple", None]])
    book.do(lambda wb: setattr(wb.Worksheets("找").Rows(4), "Hidden", True))
    cells = lambda q, **k: [m["cell"] for m in excel.excel_search_data(query=q, sheet="找", workbook_name=book.name, **k)["matches"]]  # noqa: E731
    assert cells("apple") == ["A1", "A2", "A4"]
    assert cells("apple", match_case=True) == ["A1", "A4"]
    assert cells("42") == ["A3"] == cells("40+2")
    assert cells("沒有") == [] and cells("apple", max_results=2) == ["A1", "A2"]


def test_new_file_twice_gives_one_blank_workbook(excel_app):
    name = excel.excel_open_or_new()["name"]
    try:
        assert excel.excel_open_or_new()["name"] == name
        run_com(lambda: setattr(excel_app["app"].Workbooks(name).Worksheets(1).Range("B2"), "Value", 1))
        other = excel.excel_open_or_new()["name"]
        assert other != name
        run_com(lambda: excel_app["app"].Workbooks(other).Close(False))
    finally:
        run_com(lambda: excel_app["app"].Workbooks(name).Close(False))
