"""What "@" offers: sheets, slides or headings of the open file."""

from __future__ import annotations

from typing import Any

from ..com_worker import run_com
from .excel import _get_excel_and_wb
from .powerpoint import _get_ppt_and_pres
from .word import _get_word_and_doc

WD_REF_TYPE_HEADING = 1
MAX_PLACES = 300


def _word_sync(name: str | None) -> list[dict[str, str]]:
    _, doc = _get_word_and_doc(name)
    titles = [str(t).strip() for t in doc.GetCrossReferenceItems(WD_REF_TYPE_HEADING) or ()]
    return [{"label": t, "insert": f"@標題「{t}」", "kind": "標題"} for t in titles if t]


def _ppt_sync(name: str | None) -> list[dict[str, str]]:
    _, pres = _get_ppt_and_pres(name)
    out = []
    for i in range(1, min(int(pres.Slides.Count), MAX_PLACES) + 1):
        shapes = pres.Slides(i).Shapes
        title = " ".join(str(shapes.Title.TextFrame.TextRange.Text).split())[:60] if shapes.HasTitle else ""
        out.append({"label": f"第 {i} 張 {title}".strip(), "insert": f"@第 {i} 張投影片", "kind": "投影片"})
    return out


def _excel_sync(name: str | None) -> list[dict[str, str]]:
    _, book = _get_excel_and_wb(name)
    sheets = [str(book.Worksheets(i).Name) for i in range(1, int(book.Worksheets.Count) + 1)]
    return [{"label": s, "insert": f"@工作表「{s}」", "kind": "工作表"} for s in sheets]


def listing(host: str, document: str | None) -> list[dict[str, str]]:
    return run_com({"word": _word_sync, "powerpoint": _ppt_sync, "excel": _excel_sync}[host], document, timeout=20.0)[:MAX_PLACES]
