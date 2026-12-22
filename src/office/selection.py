"""The text the user selected in Word or PowerPoint, and replacing a passage without losing its formatting."""

from __future__ import annotations

from typing import Any, Callable

from ..com_worker import run_com
from .powerpoint import _find_shape, _get_ppt_and_pres, _iter_shapes_recursive
from .schema import tool
from .word import _begin_undo, _end_undo, _get_word_and_doc
from .word_review import get_paragraph, paragraph_index

WORD_TEXT_SELECTIONS = range(2, 7)  # normal, frame, column, row, block; 1 is only a cursor
PP_SHAPES, PP_TEXT = 2, 3
MAX_PARAGRAPHS, MAX_CHARS = 20, 4000
OBJECT_MARKS = "\x01\x02\x05"  # inline picture, footnote and comment marks inside Word text


def _plain(text: str) -> str:
    """Line breaks as \\n, one character for one, so positions stay valid."""
    return text.replace("\v", "\n").replace("\r", "\n")


def _units(text: str) -> int:
    return len(text.encode("utf-16-le")) // 2  # Office counts some rare characters and emoji as two


def _visible(text: str) -> str:
    text = _plain(text.replace("\r\x07", "").replace("\x07", "").rstrip("\r\n"))
    return "".join(c for c in text if c not in OBJECT_MARKS)


# --- Reading the selection -------------------------------------------------------------------------------


def has_word_selection(sel: Any) -> bool:
    return int(sel.Type) in WORD_TEXT_SELECTIONS and int(sel.End) > int(sel.Start)


def _word_selection_sync(doc_name: str | None) -> list[dict[str, Any]]:
    _, doc = _get_word_and_doc(doc_name)
    sel = doc.ActiveWindow.Selection
    if not has_word_selection(sel):
        return []
    rng = sel.Range
    first = paragraph_index(doc, rng)
    if first is None:
        raise ValueError("目前只能處理內文裡選取的文字，不含頁首、註腳和文字方塊")
    count = int(rng.Paragraphs.Count)
    if count > MAX_PARAGRAPHS:
        return [{"first": first, "last": first + count - 1}]
    items = []
    for i in range(1, count + 1):
        para = rng.Paragraphs(i).Range
        part = doc.Range(max(int(para.Start), int(rng.Start)), min(int(para.End), int(rng.End)))
        if text := _visible(str(part.Text or "")).strip():
            items.append({"place": f"第 {first + i} 段（p{first + i - 1}）", "text": text})
    return items


def _ppt_items(slide: Any, shape: Any, ranges: list[tuple[str, Any]]) -> list[dict[str, Any]]:
    path = next((p for p, sh in _iter_shapes_recursive(slide.Shapes) if int(sh.Id) == int(shape.Id)), None)
    number = int(slide.SlideIndex)
    items = []
    for cell, text_range in ranges:
        for line in str(text_range.Text or "").split("\r"):
            if text := _visible(line).strip():
                place = f"第 {number} 張（s{number - 1}）的「{shape.Name}」（shape_path {path}{cell}）"
                items.append({"place": place, "text": text})
    return items


def _ppt_selection_sync(pres_name: str | None) -> list[dict[str, Any]]:
    _, pres = _get_ppt_and_pres(pres_name)
    if not pres.Windows.Count:
        return []
    sel = pres.Windows(1).Selection
    if int(sel.Type) not in (PP_SHAPES, PP_TEXT):
        return []
    slide = sel.SlideRange(1)
    chosen = sel.ChildShapeRange if sel.HasChildShapeRange else sel.ShapeRange
    items: list[dict[str, Any]] = []
    for i in range(1, int(chosen.Count) + 1):
        shape = chosen(i)
        if shape.HasTable:
            table, ranges = shape.Table, []
            for r in range(1, int(table.Rows.Count) + 1):
                for c in range(1, int(table.Columns.Count) + 1):
                    if table.Cell(r, c).Selected:
                        ranges.append((f"，row {r - 1}，col {c - 1}", table.Cell(r, c).Shape.TextFrame.TextRange))
            if int(sel.Type) == PP_TEXT and len(ranges) == 1:
                ranges = [(ranges[0][0], sel.TextRange)]
        elif int(sel.Type) == PP_TEXT:
            ranges = [("", sel.TextRange)]
        elif shape.HasTextFrame:
            ranges = [("", shape.TextFrame.TextRange)]
        else:
            ranges = []
        items += _ppt_items(slide, shape, ranges)
    return items


def read(host: str, document: str | None) -> list[dict[str, Any]]:
    """The selected paragraphs as {place, text}, or one {first, last} when there are too many to quote."""
    items = run_com({"word": _word_selection_sync, "powerpoint": _ppt_selection_sync}[host], document)
    if sum(len(i.get("text", "")) for i in items) > MAX_CHARS and host == "word":
        numbers = [int(i["place"].split("（p")[1].rstrip("）")) for i in items]
        return [{"first": numbers[0], "last": numbers[-1]}]
    return items


QUICK_ACTIONS = {
    "polish": ("潤稿", "讓文句通順、修正錯字和標點，不要改變意思。"),
    "translate": ("翻譯", "中文翻成英文，其他語言翻成繁體中文，並用譯文取代原文。"),
    "shorten": ("縮短", "刪掉重複和不必要的字句，長度約為原本的一半，保留重點、數字和專有名詞。"),
    "formal": ("改正式", "改成正式的書面語氣，不要改變意思。"),
}


def message(action: str, items: list[dict[str, Any]]) -> str:
    """The chat message behind a quick button. The user sees it, so it stays readable."""
    label, how = QUICK_ACTIONS[action]
    head = f"{label}我選取的文字。{how}只改選取的部分，保留原本的格式。"
    if items and "first" in items[0]:
        a, b = items[0]["first"], items[0]["last"]
        return f"{head}\n\n範圍：第 {a + 1} 到 {b + 1} 段（p{a}–p{b}），內容請先讀取。"
    return head + "\n\n" + "\n".join(f"{i['place']}：「{i['text']}」" for i in items)


# --- Replacing a passage -----------------------------------------------------------------------------------


def _plan(whole: str, old_text: str, new_text: str) -> tuple[int, int, str] | None:
    """What to overwrite in `whole`: (start, end, text), counted as Office counts. None if nothing changes.

    Only the middle part that differs is replaced, so the formatting around it is not touched."""
    keep = [i for i, c in enumerate(whole) if c not in OBJECT_MARKS]  # the model never sees the marks
    shown = _plain("".join(whole[i] for i in keep))
    old, new = _plain(old_text).strip("\n"), _plain(new_text).strip("\n")
    if not old.strip():
        raise ValueError("old_text is empty")
    found = shown.find(old)
    if found < 0:
        raise ValueError(f"old_text is not in this paragraph, which reads: {shown.strip()[:300]!r}")
    if shown.find(old, found + 1) >= 0:
        raise ValueError("old_text appears more than once here. Include more of the text around it in old_text and new_text.")
    if old == new:
        return None
    head = 0
    while head < min(len(old), len(new)) and old[head] == new[head]:
        head += 1
    tail = 0
    while tail < min(len(old), len(new)) - head and old[-1 - tail] == new[-1 - tail]:
        tail += 1
    if head + tail == len(old):  # an insertion: rewrite one neighbour with it, to take its formatting
        if head:
            head -= 1
        else:
            tail -= 1
    start, end = keep[found + head], keep[found + len(old) - tail - 1] + 1
    if any(c in OBJECT_MARKS for c in whole[start:end]):
        raise ValueError(
            "This passage contains a picture, footnote or comment mark, which would be lost. "
            "Replace the text before it and after it in separate calls."
        )
    return _units(whole[:start]), _units(whole[:end]), new[head : len(new) - tail].replace("\n", "\v")


def _word_replace_text_sync(paragraph_index: int, old_text: str, new_text: str, doc_name: str | None) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    para = get_paragraph(doc, paragraph_index).Range
    whole = str(para.Text or "").replace("\r\x07", "").rstrip("\r")
    plan = _plan(whole, old_text, new_text)
    if plan:
        start, end, text = plan
        rng = doc.Range(int(para.Start) + start, int(para.Start) + end)
        expected = whole.encode("utf-16-le")[start * 2 : end * 2].decode("utf-16-le")
        if str(rng.Text or "") != expected:  # fields such as cross-references shift the positions
            raise ValueError(
                "This paragraph contains fields (page numbers, references or links), so part of it cannot be replaced safely. "
                "Use word_search_replace with a short, unique piece of text."
            )
        undo = _begin_undo(app, "AI Edit")
        try:
            rng.Text = text
        finally:
            _end_undo(undo)
    after = _visible(str(get_paragraph(doc, paragraph_index).Range.Text or ""))
    return {"paragraph_index": int(paragraph_index), "changed": bool(plan), "text": after[:600]}


def _ppt_replace_text_sync(
    slide_index: int, shape_path: str, old_text: str, new_text: str, row: int | None, col: int | None, pres_name: str | None
) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    shape = _find_shape(pres.Slides(int(slide_index) + 1), shape_path=str(shape_path))
    if shape.HasTable:
        if row is None or col is None:
            raise ValueError("This shape is a table: pass row and col")
        shape = shape.Table.Cell(int(row) + 1, int(col) + 1).Shape
    text_range = shape.TextFrame.TextRange
    whole = str(text_range.Text or "")
    plan = _plan(whole, old_text, new_text)
    if plan:
        start, end, text = plan
        text_range.Characters(start + 1, end - start).Text = text
    after = _plain(str(shape.TextFrame.TextRange.Text or ""))
    return {"slide_index": int(slide_index), "shape_path": str(shape_path), "changed": bool(plan), "text": after[:600]}


def word_replace_text(paragraph_index: int, old_text: str, new_text: str, doc_name: str | None = None) -> dict[str, Any]:
    return run_com(_word_replace_text_sync, paragraph_index, old_text, new_text, doc_name)


def ppt_replace_text(
    slide_index: int,
    shape_path: str,
    old_text: str,
    new_text: str,
    row: int | None = None,
    col: int | None = None,
    pres_name: str | None = None,
) -> dict[str, Any]:
    if any(len(_plain(t).strip("\n").split("\n")) > 1 for t in (old_text, new_text)):
        raise ValueError("Replace one paragraph per call: old_text and new_text must not contain line breaks")
    return run_com(_ppt_replace_text_sync, slide_index, shape_path, old_text, new_text, row, col, pres_name)


_OLD = {"type": "string", "description": "Exact current text; must occur once here"}
SCHEMAS = [
    tool(
        "word_replace_text",
        "Rewrite a passage of any length inside one paragraph, keeping its formatting. Best for polishing, translating or shortening.",
        {
            "paragraph_index": {"type": "integer", "description": "0-based"},
            "old_text": _OLD,
            "new_text": {"type": "string"},
            "doc_name": {"type": "string"},
        },
        ["paragraph_index", "old_text", "new_text"],
    ),
    tool(
        "ppt_replace_text",
        "Rewrite a passage inside one paragraph of a shape or table cell, keeping its formatting.",
        {
            "slide_index": {"type": "integer", "description": "0-based"},
            "shape_path": {"type": "string"},
            "old_text": _OLD,
            "new_text": {"type": "string"},
            "row": {"type": "integer"},
            "col": {"type": "integer"},
            "pres_name": {"type": "string"},
        },
        ["slide_index", "shape_path", "old_text", "new_text"],
    ),
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {
    "word_replace_text": word_replace_text,
    "ppt_replace_text": ppt_replace_text,
}
READ_ONLY: set[str] = set()
