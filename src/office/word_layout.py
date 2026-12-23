"""Page, column and section breaks, and pages turned sideways."""

from __future__ import annotations

from typing import Any, Callable

from ..com_worker import run_com
from .schema import tool
from .word import _begin_undo, _end_undo, _get_word_and_doc
from .word_review import get_paragraph, one_line, paragraph_index, plain

KINDS = {"page": 7, "column": 8, "section_next": 2, "section_continuous": 3}
SECTION_STARTS = {0: "section_continuous", 1: "section_column", 2: "section_next", 3: "section_even", 4: "section_odd"}
ORIENTATIONS = {"portrait": 0, "landscape": 1}
WD_WITHIN_TABLE = 12
MAX_BREAKS = 300


def _breaks(doc: Any) -> list[dict[str, Any]]:
    """Every break with its position. A section break belongs to the section after it."""
    found = []
    for i in range(1, int(doc.Sections.Count)):
        end = int(doc.Sections(i).Range.End)
        kind = SECTION_STARTS.get(int(doc.Sections(i + 1).PageSetup.SectionStart), "section_next")
        found.append((end - 1, end, kind))
    sections = {start for start, _, _ in found}
    for code, kind in (("^m", "page"), ("^n", "column")):
        rng = doc.Content
        find = rng.Find
        find.ClearFormatting()
        # FindText, MatchCase, WholeWord, Wildcards, SoundsLike, AllWordForms, Forward, Wrap (0 = stop at the end)
        while len(found) < MAX_BREAKS and find.Execute(code, False, False, False, False, False, True, 0):
            start, end = int(rng.Start), int(rng.End)
            if start not in sections and end > start:
                found.append((start, end, kind))
            rng.SetRange(end, int(doc.Content.End))
            if end >= int(doc.Content.End) - 1:
                break
    return [{"start": s, "end": e, "kind": k} for s, e, k in sorted(found)]


def _describe(doc: Any) -> list[dict[str, Any]]:
    out = []
    for i, b in enumerate(_breaks(doc)):
        after = doc.Range(b["end"], min(b["end"] + 60, int(doc.Content.End)))
        out.append({
            "index": i, "kind": b["kind"], "paragraph_index": paragraph_index(doc, doc.Range(b["start"], b["start"])),
            "followed_by": one_line(plain(after), 40),
        })
    return out


def _sections(doc: Any) -> list[dict[str, Any]]:
    return [
        {
            "section_index": i - 1,
            "orientation": "landscape" if int(doc.Sections(i).PageSetup.Orientation) == 1 else "portrait",
            "first_paragraph": paragraph_index(doc, doc.Range(int(doc.Sections(i).Range.Start), int(doc.Sections(i).Range.Start))),
        }
        for i in range(1, int(doc.Sections.Count) + 1)
    ]


def _insert_at(doc: Any, position: int, kind: str) -> None:
    here = doc.Range(position, position)
    if here.Information(WD_WITHIN_TABLE):
        table = here.Tables(1)
        if position != int(table.Range.Start):
            raise ValueError("That paragraph is inside a table; a break can go before the table or after it, not in it")
        if position == 0:
            raise ValueError("The document starts with this table; there is nothing to put a break after")
        position -= 1  # end of the paragraph above, which leaves the table whole
        here = doc.Range(position, position)
        if here.Information(WD_WITHIN_TABLE):
            raise ValueError("Two tables touch here; add a paragraph between them first")
    here.InsertBreak(KINDS[kind])


def _word_breaks_sync(
    action: str = "list",
    paragraph_index: int | None = None,
    end_paragraph: int | None = None,
    kind: str = "page",
    orientation: str = "landscape",
    index: int | None = None,
    doc_name: str | None = None,
) -> dict[str, Any]:
    act = str(action).strip().lower()
    app, doc = _get_word_and_doc(doc_name)
    if act == "list":
        breaks = _describe(doc)
        return {"name": doc.Name, "total": len(breaks), "breaks": breaks, "sections": _sections(doc)}
    if act not in ("insert", "delete", "isolate"):
        raise ValueError(f"Unsupported action: {action}. Use list, insert, delete or isolate.")
    if act == "delete":
        breaks = _breaks(doc)
        if index is None or not 0 <= int(index) < len(breaks):
            raise ValueError(f"index {index} is not valid; there are {len(breaks)} breaks (0-based, from list)")
    else:
        first = get_paragraph(doc, paragraph_index)
        if act == "insert" and kind not in KINDS:
            raise ValueError(f"kind must be one of: {', '.join(KINDS)}")
        if act == "isolate":
            if orientation not in ORIENTATIONS:
                raise ValueError("orientation must be portrait or landscape")
            last_index = paragraph_index if end_paragraph is None else end_paragraph
            if int(last_index) < int(paragraph_index):
                raise ValueError("end_paragraph is before paragraph_index")
            last = get_paragraph(doc, last_index)

    undo = _begin_undo(app, "Breaks")
    try:
        if act == "delete":
            b = breaks[int(index)]
            doc.Range(b["start"], b["end"]).Delete()
            out: dict[str, Any] = {"deleted": b["kind"]}
            if b["kind"].startswith("section"):
                out["note"] = "The text before it now has the page layout of the section after it."
        elif act == "insert":
            _insert_at(doc, int(first.Range.Start), kind)
            out = {"inserted": kind}
        else:
            start, end = _whole_tables(doc, int(first.Range.Start), int(last.Range.End))
            edges = {int(doc.Sections(i).Range.Start) for i in range(1, int(doc.Sections.Count) + 1)}
            # Word puts a section break in a paragraph of its own, so an old one may follow right after.
            if end < int(doc.Content.End) and not {end, end + 1} & edges:  # the end first: it does not move the start
                _insert_at(doc, end, "section_next")
            if start > 0 and start not in edges:
                _insert_at(doc, start, "section_next")
                start += 1
            section = doc.Range(start, start).Sections(1)
            section.PageSetup.Orientation = ORIENTATIONS[orientation]
            out = {"section_index": int(section.Index) - 1, "orientation": orientation}
        return {**out, "breaks": _describe(doc), "sections": _sections(doc)}
    finally:
        _end_undo(undo)


def _whole_tables(doc: Any, start: int, end: int) -> tuple[int, int]:
    for table in doc.Range(start, end).Tables:
        start, end = min(start, int(table.Range.Start)), max(end, int(table.Range.End))
    return start, end


def word_breaks(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_breaks_sync, **kwargs)


SCHEMAS = [
    tool(
        "word_breaks",
        "List, insert or delete page, column and section breaks. isolate gives some paragraphs their own pages with another "
        "orientation, e.g. one landscape page for a wide table. Paragraph numbers shift afterwards.",
        {
            "action": {"type": "string", "enum": ["list", "insert", "delete", "isolate"], "default": "list"},
            "paragraph_index": {"type": "integer", "description": "insert: the break goes before it; isolate: first paragraph"},
            "end_paragraph": {"type": "integer", "description": "isolate: last paragraph"},
            "kind": {"type": "string", "enum": list(KINDS), "default": "page"},
            "orientation": {"type": "string", "enum": list(ORIENTATIONS), "default": "landscape"},
            "index": {"type": "integer", "description": "delete: 0-based, from list"},
            "doc_name": {"type": "string"},
        },
    )
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {"word_breaks": word_breaks}
READ_ONLY: set[str] = set()
