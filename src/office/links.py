"""Hyperlinks to web pages, e-mail addresses and places in the same file."""

from __future__ import annotations

import re
from typing import Any, Callable

from ..com_worker import run_com
from .excel import _addr, _get_excel_and_wb, _get_sheet
from .ppt_design import _get_shape, _slide
from .powerpoint import _get_ppt_and_pres
from .schema import tool
from .word import _begin_undo, _end_undo, _get_word_and_doc
from .word_refs import _spot
from .word_review import get_paragraph, one_line, paragraph_index, plain

ACTIONS = ("list", "add", "edit", "remove")
MAX_LINKS = 200


def _act(action: str) -> str:
    act = str(action).strip().lower()
    if act not in ACTIONS:
        raise ValueError(f"Unsupported action: {action}. Use {', '.join(ACTIONS)}.")
    return act


def check_url(url: str) -> str:
    text = str(url).strip()
    if re.fullmatch(r"[^\s@:/]+@[^\s@]+\.[^\s@]+", text):
        return "mailto:" + text
    if re.fullmatch(r"(www\.)?[\w-]+(\.[\w-]+)+(/\S*)?", text):
        return "https://" + text
    if not re.match(r"(https?://[^\s/]|mailto:\S)", text, re.I):
        raise ValueError(f"Not a web or e-mail address: {url!r}. Use https://…, http://… or mailto:…")
    return text


def _one_target(url: str | None, place: Any) -> None:
    if bool(url) == (place is not None and place != ""):
        raise ValueError("Give either url or a place in the file, not both")


def _nth(items: Any, index: int | None) -> Any:
    total = int(items.Count)
    if index is None or not 0 <= int(index) < total:
        raise ValueError(f"index {index} is not valid; there are {total} links (0-based, from list)")
    return items(int(index) + 1)


def _point(link: Any, address: str, place: str) -> None:
    """Excel forgets one half when the other is emptied; PowerPoint empties a half only while the other is set."""
    if address:
        link.Address = address
        link.SubAddress = ""
        if not link.Address:
            link.Address = address
    else:
        link.SubAddress = place
        link.Address = ""
        if not link.SubAddress:
            link.SubAddress = place


# --- Word ---------------------------------------------------------------------


def _bookmark_for(doc: Any, index: int) -> str:
    para = get_paragraph(doc, index).Range
    n = 1
    while doc.Bookmarks.Exists(f"_Link{n}"):  # a leading underscore hides it from the user's list
        n += 1
    start = int(para.Start)
    doc.Bookmarks.Add(f"_Link{n}", doc.Range(start, max(start, int(para.End) - 1)))
    return f"_Link{n}"


def _word_hyperlinks_sync(
    action: str = "list",
    index: int | None = None,
    paragraph_index: int | None = None,
    text: str | None = None,
    url: str | None = None,
    to_paragraph: int | None = None,
    new_text: str | None = None,
    doc_name: str | None = None,
) -> dict[str, Any]:
    act = _act(action)
    app, doc = _get_word_and_doc(doc_name)
    if act == "list":
        return _word_links(doc)
    if act != "remove" and (act == "add" or url or to_paragraph is not None):
        _one_target(url, to_paragraph)
    address = check_url(url) if url else ""
    if to_paragraph is not None:
        get_paragraph(doc, to_paragraph)
    if act == "add":
        anchor = _spot(doc, paragraph_index, text) if text else None
        if anchor is None:
            if not new_text:
                raise ValueError("Pass text (words in the paragraph to turn into a link) or new_text (words to add at its end)")
            get_paragraph(doc, paragraph_index)
    else:
        link = _nth(doc.Hyperlinks, index)
        if act == "edit" and not (url or to_paragraph is not None or new_text):
            raise ValueError("Nothing to change: pass url, to_paragraph or new_text")
    undo = _begin_undo(app, "Hyperlink")
    try:
        if act == "remove":
            shown = one_line(plain(link.Range))
            link.Delete()
            return {"removed": shown, "text_kept": True}
        place = _bookmark_for(doc, to_paragraph) if to_paragraph is not None else ""
        if act == "add":
            if anchor is None:
                end = int(get_paragraph(doc, paragraph_index).Range.End) - 1
                anchor = doc.Range(end, end)
                anchor.InsertAfter(new_text)
            elif new_text:
                anchor.Text = new_text
            link = doc.Hyperlinks.Add(anchor, address, place)
        else:
            if url or place:
                _point(link, address, place)
            if new_text:
                link.TextToDisplay = new_text
        return {"text": one_line(plain(link.Range)), "url": str(link.Address or ""), "place": str(link.SubAddress or "")}
    finally:
        _end_undo(undo)


def _word_links(doc: Any) -> dict[str, Any]:
    links, contents = [], 0
    for i in range(1, int(doc.Hyperlinks.Count) + 1):
        link = doc.Hyperlinks(i)
        place = str(link.SubAddress or "")
        if place.startswith("_Toc") and not link.Address:
            contents += 1
            continue
        links.append({
            "index": i - 1, "text": one_line(plain(link.Range)), "url": str(link.Address or ""), "place": place,
            "paragraph_index": paragraph_index(doc, link.Range),
        })
    out = {"name": doc.Name, "total": len(links), "links": links[:MAX_LINKS]}
    return {**out, "table_of_contents_links_not_shown": contents} if contents else out


# --- PowerPoint -----------------------------------------------------------------


def _ppt_hyperlinks_sync(
    action: str = "list",
    slide_index: int | None = None,
    index: int | None = None,
    shape: Any = None,
    text: str | None = None,
    url: str | None = None,
    to_slide: int | None = None,
    pres_name: str | None = None,
) -> dict[str, Any]:
    act = _act(action)
    _, pres = _get_ppt_and_pres(pres_name)
    if act == "list":
        slides = [_slide(pres, slide_index)] if slide_index is not None else list(pres.Slides)
        links = [link for s in slides for link in _slide_links(s)]
        return {"name": pres.Name, "total": len(links), "links": links[:MAX_LINKS]}
    slide = _slide(pres, slide_index)
    if act == "remove":
        link = _nth(slide.Hyperlinks, index)
        info = _slide_links(slide)[int(index)]
        link.Delete()
        return {"removed": info}
    _one_target(url, to_slide)
    if url:
        address, place = check_url(url), ""
    else:
        target = _slide(pres, to_slide)
        title = str(target.Shapes.Title.TextFrame.TextRange.Text) if target.Shapes.HasTitle else f"Slide {target.SlideIndex}"
        address, place = "", f"{target.SlideID},{target.SlideIndex},{one_line(title, 80)}"
    if act == "edit":
        link = _nth(slide.Hyperlinks, index)
    else:
        if shape is None:
            raise ValueError("shape is required: its name or 0-based index")
        sh = _get_shape(slide, shape)
        owner = sh
        if text:
            owner = sh.TextFrame.TextRange.Find(text) if sh.HasTextFrame else None
            if owner is None:
                raise ValueError(f"{text!r} is not in this shape")
        setting = owner.ActionSettings(1)  # on click
        setting.Action = 7  # hyperlink
        link = setting.Hyperlink
    _point(link, address, place)
    return {"slide_index": int(slide.SlideIndex) - 1, "links": _slide_links(slide)}


def _slide_links(slide: Any) -> list[dict[str, Any]]:
    out = []
    for i in range(1, int(slide.Hyperlinks.Count) + 1):
        link = slide.Hyperlinks(i)
        try:
            shown = str(link.TextToDisplay or "") if int(link.Type) == 0 else ""  # 0 = on text, 1 = on a shape
        except Exception:
            shown = ""
        entry = {"slide_index": int(slide.SlideIndex) - 1, "index": i - 1, "text": one_line(shown), "url": str(link.Address or "")}
        if place := str(link.SubAddress or ""):
            entry["place"] = place
            if (m := re.match(r"(\d+),", place)) and not link.Address:
                entry["to_slide"] = next((int(s.SlideIndex) - 1 for s in slide.Parent.Slides if int(s.SlideID) == int(m[1])), None)
        out.append(entry)
    return out


# --- Excel ------------------------------------------------------------------------


def _excel_hyperlinks_sync(
    action: str = "list",
    sheet: Any = None,
    cell: str | None = None,
    url: str | None = None,
    to_cell: str | None = None,
    new_text: str | None = None,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    act = _act(action)
    _, wb = _get_excel_and_wb(workbook_name)
    if act == "list":
        sheets = [_get_sheet(wb, sheet)] if sheet not in (None, "") else list(wb.Worksheets)
        links = [_cell_link(ws, ws.Hyperlinks(i)) for ws in sheets for i in range(1, int(ws.Hyperlinks.Count) + 1)]
        return {"name": wb.Name, "total": len(links), "links": links[:MAX_LINKS]}
    ws = _get_sheet(wb, sheet)
    if not cell:
        raise ValueError("cell is required, e.g. B3")
    rng = ws.Range(cell)
    if act == "remove":
        count = int(rng.Hyperlinks.Count)
        if not count:
            raise ValueError(f"No link in {cell}")
        rng.Hyperlinks.Delete()
        return {"removed": count, "text_kept": True}
    exists = int(rng.Hyperlinks.Count) > 0
    if act == "edit" and not exists:
        raise ValueError(f"No link in {cell}. Use add.")
    if act == "add" or url or to_cell:
        _one_target(url, to_cell)
    place = _sheet_place(wb, ws, to_cell) if to_cell else ""
    if act == "add":
        if int(rng.Count) != 1 and not rng.MergeCells:
            raise ValueError("Add a link to one cell at a time")
        if exists:
            raise ValueError(f"{cell} already has a link. Use edit.")
        if new_text and rng.Cells(1, 1).HasFormula:
            raise ValueError(f"{cell} holds a formula; leave out new_text to keep it")
        shown = new_text or (None if rng.Cells(1, 1).Value is not None else url or place)
        args = [rng, check_url(url) if url else "", place]
        link = ws.Hyperlinks.Add(*args) if shown is None else ws.Hyperlinks.Add(*args, "", shown)
    else:
        link = rng.Hyperlinks(1)
        if url or to_cell:
            _point(link, check_url(url) if url else "", place)
        if new_text:
            link.TextToDisplay = new_text
    return _cell_link(ws, link)


def _sheet_place(wb: Any, ws: Any, to_cell: str) -> str:
    name, _, address = str(to_cell).rpartition("!")
    target = wb.Worksheets(name.strip("'").replace("''", "'")) if name else ws
    quoted = str(target.Name).replace("'", "''")
    return f"'{quoted}'!{_addr(target.Range(address))}"


def _cell_link(ws: Any, link: Any) -> dict[str, Any]:
    on_shape = int(link.Type) == 1
    return {
        "sheet": str(ws.Name),
        "cell": "" if on_shape else _addr(link.Range),
        "text": one_line(str(link.Shape.Name if on_shape else link.TextToDisplay or "")),
        "url": str(link.Address or ""),
        "place": str(link.SubAddress or ""),
    }


def word_hyperlinks(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_hyperlinks_sync, **kwargs)


def ppt_hyperlinks(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_hyperlinks_sync, **kwargs)


def excel_hyperlinks(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_hyperlinks_sync, **kwargs)


_ACTION = {"type": "string", "enum": list(ACTIONS), "default": "list"}
_URL = {"type": "string", "description": "Web address or e-mail address"}
_INDEX = {"type": "integer", "description": "edit/remove: 0-based, from list"}
SCHEMAS = [
    tool(
        "word_hyperlinks",
        "List, add, edit or remove links in the document. A link goes to a web page, an e-mail address or a paragraph. Removing keeps the text.",
        {
            "action": _ACTION,
            "index": _INDEX,
            "paragraph_index": {"type": "integer", "description": "add: paragraph that gets the link"},
            "text": {"type": "string", "description": "add: words in that paragraph to turn into the link"},
            "url": _URL,
            "to_paragraph": {"type": "integer", "description": "Instead of url: jump to this paragraph"},
            "new_text": {"type": "string", "description": "Text to show; with add and no text, it is added at the paragraph's end"},
            "doc_name": {"type": "string"},
        },
    ),
    tool(
        "ppt_hyperlinks",
        "List, add, edit or remove links on slides, on a shape or on words in it. A link goes to a web page, an e-mail address or a slide.",
        {
            "action": _ACTION,
            "slide_index": {"type": "integer"},
            "index": _INDEX,
            "shape": {"description": "add: shape name or 0-based index"},
            "text": {"type": "string", "description": "add: only these words of the shape; otherwise the whole shape"},
            "url": _URL,
            "to_slide": {"type": "integer", "description": "Instead of url: jump to this 0-based slide"},
            "pres_name": {"type": "string"},
        },
    ),
    tool(
        "excel_hyperlinks",
        "List, add, edit or remove cell links. A link goes to a web page, an e-mail address or a cell. Removing keeps the text.",
        {
            "action": _ACTION,
            "sheet": {},
            "cell": {"type": "string"},
            "url": _URL,
            "to_cell": {"type": "string", "description": "Instead of url: a place such as 總表!A1"},
            "new_text": {"type": "string", "description": "Text to show in the cell"},
            "workbook_name": {"type": "string"},
        },
    ),
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {
    "word_hyperlinks": word_hyperlinks, "ppt_hyperlinks": ppt_hyperlinks, "excel_hyperlinks": excel_hyperlinks,
}
READ_ONLY: set[str] = set()
