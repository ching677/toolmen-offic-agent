"""An optional sheet in the workbook that lists what the AI changed."""

from __future__ import annotations

from datetime import datetime
from typing import Any

from ..com_worker import run_com
from .excel import _get_excel_and_wb

SHEET = "AI 修改紀錄"
HEADERS = ("時間", "你的要求", "AI 做了什麼")


def _append_sync(rows: list[tuple[str, str]], workbook_name: str | None) -> int:
    app, book = _get_excel_and_wb(workbook_name)
    names = [str(book.Worksheets(i).Name) for i in range(1, int(book.Worksheets.Count) + 1)]
    if SHEET in names:
        sheet = book.Worksheets(SHEET)
    else:
        active = book.ActiveSheet
        sheet = book.Worksheets.Add(None, book.Sheets(book.Sheets.Count))  # last; pywin32 takes After= as Before
        sheet.Name = SHEET
        sheet.Range("A1:C1").Value = (HEADERS,)
        sheet.Range("A1:C1").Font.Bold = True
        for column, width in zip("ABC", (17, 40, 70)):
            sheet.Columns(column).ColumnWidth = width
        sheet.Range("A:C").WrapText = True
        sheet.Range("A:C").VerticalAlignment = -4160  # top
        active.Activate()  # adding a sheet moves the user to it
    first = int(sheet.Cells(sheet.Rows.Count, 1).End(-4162).Row) + 1
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    # The apostrophe keeps everything text: a request that starts with "=" must not become a formula.
    sheet.Range(f"A{first}:C{first + len(rows) - 1}").Value = tuple(tuple("'" + v for v in (now, *r)) for r in rows)
    return first


def append(rows: list[tuple[str, str]], workbook_name: str | None) -> int:
    """Add rows of (request, change); returns the first row used."""
    return run_com(_append_sync, [tuple(str(v)[:1000] for v in r) for r in rows], workbook_name)
