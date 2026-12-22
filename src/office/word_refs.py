"""Word footnotes, bookmarks, captions, cross-references and list numbering."""

from __future__ import annotations

import random
import re
import unicodedata
from bisect import bisect_right
from typing import Any, Callable

from ..com_worker import run_com
from .schema import tool
from .word import WD_ALIGN, _apply_font, _begin_undo, _clean_word_text, _end_undo, _get_word_and_doc
from .word_review import paragraph_index as _body_index
from .word_review import (
    STORY_NAMES,
    WD_MAIN_STORY,
    get_paragraph,
    one_line,
    pick,
    plain,
    stories,
)

WD_STYLE_CAPTION = -35
WD_FIELD_EMPTY = -1
WD_FIELD_REF, WD_FIELD_SEQ, WD_FIELD_TOC, WD_FIELD_PAGEREF = 3, 12, 13, 37
WD_FIELD_ASK, WD_FIELD_FILLIN, WD_FIELD_NOTEREF, WD_FIELD_HYPERLINK = 38, 39, 72, 88
WD_ADJUSTED_PAGE_NUMBER = 1
WD_APPLY_TO_SELECTION = 2
WD_BULLET_STYLE = 23

_ERROR_TEXT = re.compile(r"(?:Error|Errore|Erreur|Erro|Fehler|錯誤|错误|エラー|오류)\s*[!！]", re.I)
# In plain text only Word's own messages count, not somebody writing "Error!".
_ERROR_MESSAGE = re.compile(r"(?:Error|錯誤|错误)\s*[!！]\s*(?:Reference source|Bookmark|No text|找不到|尚未|未找到|未定义|沒有|文档中没有)", re.I)
_CJK_DIGITS = {c: i for i, c in enumerate("〇一二三四五六七八九")} | {"零": 0}


# --- places in the text -----------------------------------------------------


def _units(text: str) -> int:
    """Length as Word counts it (UTF-16)."""
    return len(text.encode("utf-16-le")) // 2


def _find_in(doc: Any, start: int, end: int, text: str) -> list[Any]:
    """Every occurrence of text between two positions, as ranges."""
    if not text:
        raise ValueError("The text to look for is empty")
    whole = doc.Range(start, end)
    content = plain(whole)
    if _units(content) == end - start:  # no fields or cell marks in between: positions are plain offsets
        hits = []
        at = content.find(text)
        while at >= 0:
            s = start + _units(content[:at])
            hits.append(doc.Range(s, s + _units(text)))
            at = content.find(text, at + len(text))
        return hits
    if len(text) > 120:
        raise ValueError("Use a shorter piece of text (at most 120 characters)")
    hits = []
    pos = start
    while pos < end:
        rng = doc.Range(pos, end)
        find = rng.Find
        find.ClearFormatting()
        ok = find.Execute(
            FindText=text.replace("^", "^^"),
            MatchCase=True,
            MatchWholeWord=False,
            MatchWildcards=False,
            MatchSoundsLike=False,
            MatchAllWordForms=False,
            Forward=True,
            Wrap=0,
            Format=False,
        )
        if not ok or int(rng.Start) < pos or int(rng.End) > end or int(rng.End) <= pos:
            break
        hits.append(rng)
        pos = int(rng.End)
    return hits


def _content_bounds(para: Any) -> tuple[int, int]:
    return int(para.Range.Start), int(para.Range.End) - 1


def _spot(doc: Any, index: Any, text: str | None) -> Any:
    """The paragraph's content, or the first occurrence of text in it."""
    start, end = _content_bounds(get_paragraph(doc, index))
    if not text:
        return doc.Range(start, end)
    hits = _find_in(doc, start, end, text)
    if not hits:
        raise ValueError(f"Paragraph {index} does not contain: {text}")
    return hits[0]


class _Paragraphs:
    """Text of every body paragraph, read in one call: one by one takes seconds in a long document."""

    def __init__(self, doc: Any) -> None:
        self.doc = doc
        total = int(doc.Paragraphs.Count)
        content = plain(doc.Content)
        for ends in ("\r\x07?", "\r\x07?|\x0c"):  # a section break also ends a paragraph, a page break does not
            pieces = re.findall(rf"(.*?)({ends})", content, re.S)
            if len(pieces) == total:
                self.texts = [_clean_word_text(text) for text, _ in pieces]
                break
        else:
            pieces = []
            self.texts = [_clean_word_text(plain(p.Range)) for p in doc.Paragraphs]
        # Without fields or hidden text, positions follow from the lengths.
        self.starts = [0]
        for text, _ in pieces:
            self.starts.append(self.starts[-1] + _units(text) + 1)
        self.exact = bool(pieces) and self.starts[-1] == int(doc.Content.End)

    def at(self, position: int) -> int:
        if self.exact:
            return min(bisect_right(self.starts, position), len(self.texts)) - 1
        return int(self.doc.Range(0, min(position + 1, int(self.doc.Content.End))).Paragraphs.Count) - 1

    def bounds(self, index: int) -> tuple[int, int]:
        if self.exact:
            return self.starts[index], self.starts[index + 1]
        rng = self.doc.Paragraphs(index + 1).Range
        return int(rng.Start), int(rng.End)


# --- footnotes and endnotes -------------------------------------------------


def _word_notes_sync(
    action: str = "list",
    kind: str | None = None,
    index: int | None = None,
    paragraph_index: int | None = None,
    after_text: str | None = None,
    text: str | None = None,
    max_results: int = 100,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    act = action.strip().lower()
    if kind not in (None, "footnote", "endnote"):
        raise ValueError("kind must be footnote or endnote")
    collections = {"footnote": doc.Footnotes, "endnote": doc.Endnotes}

    if act == "list":
        notes = []
        for name, items in collections.items():
            if kind not in (None, name):
                continue
            for i in range(1, int(items.Count) + 1):
                ref = items(i).Reference
                where = _body_index(doc, ref)
                notes.append(
                    {
                        "kind": name,
                        "index": i,
                        "text": one_line(plain(items(i).Range), 500),
                        "paragraph_index": where,
                        "after": one_line(plain(doc.Range(max(0, int(ref.Start) - 20), int(ref.Start)))),
                    }
                )
        return _capped({"name": doc.Name}, "notes", notes, max_results)

    kind = kind or "footnote"
    items = collections[kind]
    if act not in ("add", "edit", "delete"):
        raise ValueError(f"Unsupported action: {action}. Use list/add/edit/delete.")
    if act in ("add", "edit") and not (text or "").strip():
        raise ValueError(f"text is required for {act}")
    if act != "add":
        index = pick(items, index, kind)[0]
    undo = _begin_undo(app, f"{kind} {act}")
    try:
        if act == "add":
            place = _spot(doc, paragraph_index, after_text)
            place.Collapse(0)
            note = items.Add(place)
            note.Range.Text = str(text)
            return {"action": act, "kind": kind, "index": int(note.Index), "count": int(items.Count)}
        note = items(index)
        if act == "edit":
            note.Range.Text = str(text)
            return {"action": act, "kind": kind, "index": index, "text": one_line(plain(note.Range), 500)}
        before = int(items.Count)
        note.Reference.Delete()
        out = {"action": act, "kind": kind, "index": index, "count": int(items.Count)}
        if out["count"] == before:
            out["note"] = "Track changes is on: the note is marked as deleted and goes away when that is accepted."
        return out
    finally:
        _end_undo(undo)


def _capped(out: dict[str, Any], key: str, items: list[Any], max_results: int) -> dict[str, Any]:
    out["total"] = len(items)
    out[key] = items[: int(max_results)]
    if len(items) > int(max_results):
        out["truncated"] = True
    return out


# --- bookmarks --------------------------------------------------------------


def _word_bookmarks_sync(
    action: str = "list",
    name: str | None = None,
    paragraph_index: int | None = None,
    text: str | None = None,
    max_results: int = 100,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    act = action.strip().lower()
    if act == "list":
        marks = [
            {"name": str(b.Name), "paragraph_index": _body_index(doc, b.Range), "text": one_line(plain(b.Range))}
            for b in doc.Bookmarks
            if not str(b.Name).startswith("_")  # Word's own hidden ones
        ]
        marks.sort(key=lambda m: -1 if m["paragraph_index"] is None else m["paragraph_index"])
        return _capped({"name": doc.Name}, "bookmarks", marks, max_results)
    if act not in ("add", "delete"):
        raise ValueError(f"Unsupported action: {action}. Use list/add/delete.")
    name = (name or "").strip()
    if not name:
        raise ValueError("name is required")
    exists = bool(doc.Bookmarks.Exists(name))
    if act == "delete" and not exists:
        raise ValueError(f"Bookmark not found: {name}")
    if act == "add":
        if not re.fullmatch(r"[^\W\d_]\w{0,39}", name):
            raise ValueError("A bookmark name starts with a letter, has only letters, digits and _, and is at most 40 long")
        if exists:
            raise ValueError(f"Bookmark {name} already exists; delete it first or use another name")
    undo = _begin_undo(app, f"Bookmark {act}")
    try:
        if act == "delete":
            doc.Bookmarks(name).Delete()
        else:
            doc.Bookmarks.Add(name, _spot(doc, paragraph_index, text))
            return {"action": act, "bookmark": name, "text": one_line(plain(doc.Bookmarks(name).Range))}
        return {"action": act, "bookmark": name}
    finally:
        _end_undo(undo)


# --- fields -----------------------------------------------------------------


def _number(text: str) -> str:
    """'３', '三' and '3' all become '3'; '1-2' stays as it is."""
    text = unicodedata.normalize("NFKC", text).strip()
    if text and all(c in _CJK_DIGITS or c == "十" for c in text):
        if "十" not in text:
            return str(int("".join(str(_CJK_DIGITS[c]) for c in text)))
        tens, _, ones = text.partition("十")
        if len(tens) <= 1 and len(ones) <= 1:
            return str((_CJK_DIGITS[tens] if tens else 1) * 10 + (_CJK_DIGITS[ones] if ones else 0))
    return text


def _field_info(field: Any) -> dict[str, Any]:
    kind = int(field.Type)
    info: dict[str, Any] = {"field": field, "type": kind, "code": plain(field.Code).strip()}
    try:
        info["result"] = plain(field.Result)
        info["start"], info["end"] = int(field.Code.Start) - 1, int(field.Result.End) + 1
    except Exception:  # fields without a result, such as index entries
        info["result"] = ""
        info["start"] = info["end"] = int(field.Code.Start) - 1
    return info


def _first_argument(code: str) -> str:
    m = re.match(r'\s*\S+\s+(?:"([^"]*)"|(\S+))', code)
    return (m.group(1) or m.group(2) or "") if m else ""


def _fields(doc: Any) -> list[dict[str, Any]]:
    return [_field_info(f) for f in doc.Fields]


def _captions(doc: Any, fields: list[dict[str, Any]], paras: _Paragraphs) -> list[dict[str, Any]]:
    """Paragraphs with a SEQ number; index counts per label, as in Word's cross-reference list."""
    counts: dict[str, int] = {}
    seen: set[int] = set()
    out = []
    for f in fields:
        if f["type"] != WD_FIELD_SEQ or re.search(r"\\[ch]\b", f["code"]):
            continue
        where = paras.at(f["start"])
        if where in seen:
            continue
        seen.add(where)
        label = _first_argument(f["code"])
        counts[label] = counts.get(label, 0) + 1
        text = paras.texts[where]
        start, end = paras.bounds(where)
        shown = label.replace("_", " ")
        number_start = f["start"]
        number = f["result"]
        if text.startswith(shown):
            lead = text[: len(shown) + len(text[len(shown):]) - len(text[len(shown):].lstrip())]
            between = plain(doc.Range(start, f["start"]))
            if between.startswith(lead):
                number_start = start + _units(lead)
                number = between[len(lead):] + f["result"]
        out.append(
            {
                "label": label,
                "index": counts[label],
                "number": number,
                "text": text,
                "paragraph_index": where,
                "span": (number_start, f["end"]),
                "bounds": (start, end),
            }
        )
    return out


def _stale_seq(fields: list[dict[str, Any]]) -> list[tuple[dict[str, Any], str]]:
    """SEQ fields whose shown number is not the one their position gives."""
    counters: dict[str, int] = {}
    unknown = {_first_argument(f["code"]) for f in fields if f["type"] == WD_FIELD_SEQ and re.search(r"\\s\b", f["code"])}
    stale = []
    for f in fields:
        if f["type"] != WD_FIELD_SEQ:
            continue
        label = _first_argument(f["code"])
        reset = re.search(r"\\r\s*(\d+)", f["code"])
        if reset:
            counters[label] = int(reset.group(1))
        elif not re.search(r"\\c\b", f["code"]):
            counters[label] = counters.get(label, 0) + 1
        shown = _number(f["result"])
        # Numbers that restart per chapter, and letters or roman numerals, are left alone.
        if label not in unknown and shown.isdigit() and int(shown) != counters.get(label, 0):
            stale.append((f, str(counters.get(label, 0))))
    return stale


def _stale_reference(doc: Any, f: dict[str, Any], pages: bool = True) -> str | None:
    """What a REF/PAGEREF field should show when that differs from what it shows. The target must exist."""
    code = f["code"]
    target = doc.Bookmarks(_first_argument(code)).Range
    shown = one_line(f["result"], 10_000)
    if f["type"] == WD_FIELD_PAGEREF:
        if not pages or not shown.isdigit() or re.search(r"\\p\b", code):
            return None
        target.Collapse(1)
        page = str(int(target.Information(WD_ADJUSTED_PAGE_NUMBER)))
        return page if page != shown else None
    if f["type"] != WD_FIELD_REF or re.search(r"\\[pfdt]\b", code):
        return None
    if re.search(r"\\[nrw]\b", code):
        number = str(target.ListFormat.ListString or "").strip(" .、")
        have = shown.strip(" .、")
        return number if number and number not in have and have not in number else None
    now = one_line(plain(target), 10_000)
    return now if now != shown else None


def _is_reference(f: dict[str, Any]) -> bool:
    return f["type"] in (WD_FIELD_REF, WD_FIELD_PAGEREF, WD_FIELD_NOTEREF) and not _first_argument(f["code"]).startswith("\\")


def _renumber(doc: Any) -> None:
    """After captions moved: bring their numbers, and the references that show them, up to date."""
    fields = [_field_info(f) for f in doc.Fields if int(f.Type) in (WD_FIELD_SEQ, WD_FIELD_REF)]
    for f, _ in _stale_seq(fields):
        f["field"].Update()
    for f in fields:
        if _is_reference(f) and doc.Bookmarks.Exists(_first_argument(f["code"])) and _stale_reference(doc, f, pages=False):
            f["field"].Update()


# --- captions ---------------------------------------------------------------


def _new_paragraph_at(doc: Any, block: Any, is_table: bool, above: bool, label: str) -> Any:
    """An empty paragraph directly above or below a paragraph or table range."""
    if not above:
        if is_table:
            return _break_before(doc, int(block.End))
        at = int(block.End) - 1
        doc.Range(at, at).InsertAfter("\r")
        return doc.Range(at + 1, at + 1).Paragraphs(1)
    start = int(block.Start)
    if start > 0:
        prev = doc.Range(start - 1, start - 1).Paragraphs(1)
        if not plain(prev.Range).endswith("\x07"):  # not the end of a table cell
            # Behind the previous paragraph, so bookmarks around the target do not grow.
            doc.Range(start - 1, start - 1).InsertAfter("\r")
            return doc.Range(start, start).Paragraphs(1)
    if is_table:
        # Any other way puts the new paragraph inside the first cell.
        block.InsertCaption(label, "", "", 0)
        first = doc.Range(start, start).Paragraphs(1)
        doc.Range(start, int(first.Range.End) - 1).Text = ""
        return doc.Range(start, start).Paragraphs(1)
    return _break_before(doc, start)


def _break_before(doc: Any, position: int) -> Any:
    """New empty paragraph in front of the one starting here. Bookmarks that start here would swallow it."""
    shown = bool(doc.Bookmarks.ShowHidden)
    doc.Bookmarks.ShowHidden = True
    try:
        here = doc.Range(position, position).Paragraphs(1).Range.Bookmarks
        starting = [(str(b.Name), int(b.Range.End)) for b in here if int(b.Range.Start) == position]
        doc.Range(position, position).InsertBefore("\r")
        for name, end in starting:
            doc.Bookmarks.Add(name, doc.Range(position + 1, end + 1))
    finally:
        doc.Bookmarks.ShowHidden = shown
    return doc.Range(position, position).Paragraphs(1)


def _word_captions_sync(
    action: str = "list",
    label: str | None = None,
    text: str = "",
    paragraph_index: int | None = None,
    table_index: int | None = None,
    image_index: int | None = None,
    position: str | None = None,
    alignment: str | None = None,
    font_zh: str | None = None,
    font_en: str | None = None,
    font_size: float | None = None,
    max_results: int = 100,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    act = action.strip().lower()
    if act == "list":
        captions = [
            {k: v for k, v in c.items() if k not in ("span", "bounds")}
            for c in _captions(doc, _fields(doc), _Paragraphs(doc))
            if not label or c["label"] == label.strip().replace(" ", "_")
        ]
        return _capped({"name": doc.Name}, "captions", captions, max_results)
    if act != "add":
        raise ValueError(f"Unsupported action: {action}. Use list/add.")

    label = (label or "").strip()
    if not label or not re.fullmatch(r"[^\W\d][\w ]*", label):
        raise ValueError("label is required and has only letters, digits and spaces, such as 圖, 表, Figure or Table")
    if sum(v is not None for v in (paragraph_index, table_index, image_index)) != 1:
        raise ValueError("Give exactly one of paragraph_index, table_index or image_index")
    position = position or ("below" if table_index is None else "above")
    if position not in ("above", "below"):
        raise ValueError("position must be above or below")
    if alignment is not None and alignment.lower() not in WD_ALIGN:
        raise ValueError("alignment must be left, center, right or justify")

    if table_index is not None:
        if not 0 <= int(table_index) < int(doc.Tables.Count):
            raise ValueError(f"table_index {table_index} is out of range; the document has {doc.Tables.Count} tables")
        table = doc.Tables(int(table_index) + 1)
        block, align = table.Range, int(table.Rows.Alignment)
    elif image_index is not None:
        if not 0 <= int(image_index) < int(doc.InlineShapes.Count):
            raise ValueError(f"image_index {image_index} is out of range; the document has {doc.InlineShapes.Count} inline pictures")
        para = doc.InlineShapes(int(image_index) + 1).Range.Paragraphs(1)
        block, align = para.Range, int(para.Alignment)
    else:
        para = get_paragraph(doc, paragraph_index)
        block, align = para.Range, int(para.Alignment)
    if alignment is not None:
        align = WD_ALIGN[alignment.lower()]

    undo = _begin_undo(app, f"Caption {label}")
    try:
        known = {str(app.CaptionLabels(i).Name) for i in range(1, int(app.CaptionLabels.Count) + 1)}
        if label not in known:
            app.CaptionLabels.Add(label)
        identifier = label.replace(" ", "_")
        # Keep the number style (1, 一, A…) of captions already there.
        style = next(
            (m.group(0) for f in doc.Fields if int(f.Type) == WD_FIELD_SEQ
             and _first_argument(plain(f.Code)) == identifier and (m := re.search(r"\\\*\s*\w+", plain(f.Code)))),
            r"\* ARABIC",
        )
        keep_together = position == "below" and table_index is None
        cap = _new_paragraph_at(doc, block, table_index is not None, position == "above", label)
        if int(cap.Range.ListFormat.ListType):
            cap.Range.ListFormat.RemoveNumbers()
        cap.Style = doc.Styles(WD_STYLE_CAPTION)
        cap.Format.Reset()
        cap.Range.Font.Reset()
        if align in (0, 1, 2, 3):
            cap.Format.Alignment = align
        cap.Format.KeepWithNext = position == "above"
        start = int(cap.Range.Start)
        doc.Range(start, start).InsertAfter(f"{label} ")
        end = start + _units(label) + 1
        doc.Fields.Add(doc.Range(end, end), WD_FIELD_EMPTY, f"SEQ {identifier} {style}", False)
        cap = doc.Range(start, start).Paragraphs(1)
        text = str(text or "").strip()
        if text:
            tail = int(cap.Range.End) - 1
            doc.Range(tail, tail).InsertAfter(text if text[0] in "：:，,.。、-—" else f" {text}")
            cap = doc.Range(start, start).Paragraphs(1)
        _apply_font(cap.Range.Font, font_zh=font_zh, font_en=font_en, font_size=font_size)
        if keep_together and cap.Previous() is not None:
            cap.Previous().Format.KeepWithNext = True
        _renumber(doc)
        cap = doc.Range(start, start).Paragraphs(1)
        return {
            "action": act,
            "label": label,
            "caption": _clean_word_text(plain(cap.Range)),
            "paragraph_index": _body_index(doc, cap.Range),
        }
    finally:
        _end_undo(undo)


# --- cross-references -------------------------------------------------------

_REF_TYPES: dict[str, Any] = {"numbered": 0, "heading": 1, "bookmark": 2, "footnote": 3, "endnote": 4}
_FULL_TEXT, _FULL_NUMBER, _ENTIRE_CAPTION, _LABEL_NUMBER, _PAGE = -1, -4, 2, 3, 7


def _targets(doc: Any, kind: str, label: str | None = None) -> list[str]:
    if kind == "bookmark":
        return [str(b.Name) for b in doc.Bookmarks if not str(b.Name).startswith("_")]
    items = doc.GetCrossReferenceItems(label if kind == "caption" else _REF_TYPES[kind])
    return [str(i).strip() for i in items or ()]


def _choose_target(items: list[str], target: Any, what: str) -> int:
    """1-based position of the target, given as that number or as (the start of) its text."""
    if not items:
        raise ValueError(f"The document has no {what} to refer to")
    if isinstance(target, str) and not target.strip():
        target = None
    if target is None:
        raise ValueError("target is required: an index or the text from list")
    if isinstance(target, int):
        if not 1 <= target <= len(items):
            raise ValueError(f"No {what} number {target}; there are {len(items)}")
        return target

    def norm(s: str) -> str:
        return re.sub(r"\s+", "", unicodedata.normalize("NFKC", s)).lower()

    key = norm(target)
    texts = [norm(i) for i in items]
    for test in (
        lambda t: t == key,
        lambda t: t.startswith(key) and not (key[-1].isdigit() and t[len(key):len(key) + 1].isdigit()),
        lambda t: key in t and not key.isdigit(),
    ):
        hits = [i for i, t in enumerate(texts, 1) if test(t)]
        if len(hits) == 1:
            return hits[0]
        if hits:
            raise ValueError(f"'{target}' fits several: {[items[i - 1] for i in hits[:5]]}. Use the index.")
    if key.isdigit():
        return _choose_target(items, int(key), what)
    raise ValueError(f"No {what} matches '{target}'. Available: {items[:10]}")


def _word_cross_reference_sync(
    action: str = "list",
    target_type: str | None = None,
    label: str | None = None,
    target: int | str | None = None,
    show: str | None = None,
    paragraph_index: int | None = None,
    placeholder: str | None = None,
    max_results: int = 50,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    act = action.strip().lower()
    kinds = [*_REF_TYPES, "caption"]
    if target_type not in (None, *kinds):
        raise ValueError(f"target_type must be one of {kinds}")
    identifier = (label or "").strip().replace(" ", "_")

    if act == "list":
        out: dict[str, Any] = {"name": doc.Name}
        limit = int(max_results)

        def add(key: str, items: list[str]) -> None:
            if items:
                out[key] = [{"index": i, "text": one_line(t, 120)} for i, t in enumerate(items[:limit], 1)]
                if len(items) > limit:
                    out.setdefault("truncated", {})[key] = len(items)

        for kind in _REF_TYPES:
            if target_type in (None, kind):
                add(kind, _targets(doc, kind))
        if target_type in (None, "caption"):
            labels = dict.fromkeys(_first_argument(plain(f.Code)) for f in doc.Fields if int(f.Type) == WD_FIELD_SEQ)
            for name in labels:
                if not identifier or name == identifier:
                    add(f"caption:{name}", _targets(doc, "caption", name))
        return out

    if act != "insert":
        raise ValueError(f"Unsupported action: {action}. Use list/insert.")
    if target_type is None:
        raise ValueError(f"target_type is required: one of {kinds}")
    if target_type == "caption" and not identifier:
        raise ValueError("label is required for a caption, such as 圖")
    default = {"caption": "label_number", "heading": "full_text", "bookmark": "full_text"}.get(target_type, "number")
    show = show or default
    if show not in ("label_number", "number", "full_text", "page"):
        raise ValueError("show must be label_number, number, full_text or page")
    note = target_type in ("footnote", "endnote")
    if note and show == "full_text":
        raise ValueError("Word cannot show a note's text in a cross-reference; use number or page")

    items = _targets(doc, target_type, identifier)
    item = _choose_target(items, target, f"{identifier} caption" if target_type == "caption" else target_type)

    if placeholder:
        if paragraph_index is None:
            places = _find_in(doc, 0, int(doc.Content.End) - 1, placeholder)
            if not places:
                raise ValueError(f"The document does not contain: {placeholder}")
        else:
            places = [_spot(doc, paragraph_index, placeholder)]
        spots = [(int(p.Start), int(p.End)) for p in places]
    else:
        _, end = _content_bounds(get_paragraph(doc, paragraph_index))
        spots = [(end, end)]

    if note:
        kind_id = _PAGE if show == "page" else 5 if target_type == "footnote" else 6
    elif show == "page":
        kind_id = _PAGE
    elif target_type == "caption":
        kind_id = {"label_number": _LABEL_NUMBER, "full_text": _ENTIRE_CAPTION, "number": None}[show]
    else:
        kind_id = _FULL_TEXT if show == "full_text" else _FULL_NUMBER

    ref_type = identifier if target_type == "caption" else _REF_TYPES[target_type]
    undo = _begin_undo(app, "Cross-reference")
    try:
        code = None
        if kind_id is None:  # Word has no "number only" for captions: refer to a hidden bookmark on the number
            caption = [c for c in _captions(doc, _fields(doc), _Paragraphs(doc)) if c["label"] == identifier]
            if len(caption) != len(items):
                raise ValueError("Word lists these captions differently; use show=label_number")
            code = f"REF {_number_bookmark(doc, caption[item - 1]['span'])} \\h"
        shown = ""
        for start, end in reversed(spots):
            shown = _insert_reference(doc, start, end, ref_type, kind_id, item, items[item - 1], code)
        return {"action": act, "target": items[item - 1], "show": show, "inserted": len(spots), "result": shown}
    finally:
        _end_undo(undo)


def _number_bookmark(doc: Any, span: tuple[int, int]) -> str:
    shown = bool(doc.Bookmarks.ShowHidden)
    doc.Bookmarks.ShowHidden = True
    try:
        for b in doc.Range(*span).Bookmarks:
            if str(b.Name).startswith("_Ref") and (int(b.Range.Start), int(b.Range.End)) == span:
                return str(b.Name)
        while True:
            name = f"_Ref{random.randint(10**8, 10**9 - 1)}"
            if not doc.Bookmarks.Exists(name):
                doc.Bookmarks.Add(name, doc.Range(*span))
                return name
    finally:
        doc.Bookmarks.ShowHidden = shown


def _insert_reference(
    doc: Any, start: int, end: int, ref_type: int | str, kind_id: int | None, item: int, name: str, code: str | None
) -> str:
    """Put the field in place of [start, end) and return what it shows."""
    # Inside the placeholder, so the field takes over its look; the rest of it goes afterwards.
    at = start + 1 if end - start > 1 else start
    before = int(doc.Content.End)
    place = doc.Range(at, at)
    if code:
        doc.Fields.Add(place, WD_FIELD_EMPTY, code, False)
    else:
        place.InsertCrossReference(ref_type, kind_id, name if ref_type == _REF_TYPES["bookmark"] else item, True)
    field = next(f for f in doc.Range(at, at + int(doc.Content.End) - before).Fields)

    if kind_id == _FULL_NUMBER:
        target = doc.Bookmarks(_first_argument(plain(field.Code))).Range
        if not str(target.ListFormat.ListString or ""):
            field.Delete()
            raise ValueError(f"'{name}' has no automatic number; use show=full_text")
    if int(field.Type) == WD_FIELD_REF:
        # Look like the text around it, not like the caption or heading it copies.
        field.Code.InsertAfter(r"\* CHARFORMAT ")
        field.Update()
        field = next(f for f in doc.Range(at, at + int(doc.Content.End) - before).Fields)
    shown = plain(field.Result)
    grown = int(doc.Content.End) - before
    if end > at:
        doc.Range(at + grown, end + grown).Text = ""
    if at > start:
        doc.Range(start, at).Text = ""
    return shown



# --- list numbering ---------------------------------------------------------


_NUMBER_STYLES = (("壹", 34), ("甲", 30), ("子", 31), ("一", 33), ("①", 18), ("1", 0), ("A", 3), ("a", 4), ("I", 1), ("i", 2))


_TYPED_NUMBER = re.compile(r"\d+(?:\.\d+)*[.、\s]|[一二三四五六七八九十]+、|第.{1,3}[章節]")


def _parse_format(number_format: str) -> tuple[str, int]:
    """'(一)' -> ('(%1)', style). The sample's first number decides the kind of number."""
    for sample, style in _NUMBER_STYLES:
        if sample in number_format:
            return number_format.replace(sample, "%1", 1), style
    raise ValueError("number_format is a sample containing 1, A, a, I, i, 一, 壹, 甲, 子 or ①, such as '1.', '(1)' or '一、'")


def _is_bullet(fmt: Any) -> bool:
    if int(fmt.ListType) in (2, 6):
        return True
    text = str(fmt.ListString or "")
    return not any(unicodedata.category(c)[0] in "LN" for c in text)


def _lists(doc: Any, paras: _Paragraphs) -> list[dict[str, Any]]:
    """Automatic lists in document order, each with its numbered paragraphs in order."""
    found = []
    for li in range(1, int(doc.Lists.Count) + 1):
        items = []
        bullet = True
        for p in doc.Lists(li).ListParagraphs:
            fmt = p.Range.ListFormat
            if not int(fmt.ListType):
                continue
            bullet = bullet and _is_bullet(fmt)
            where = paras.at(int(p.Range.Start))
            items.append(
                {
                    "paragraph_index": where,
                    "number": str(fmt.ListString or ""),
                    "level": int(fmt.ListLevelNumber),
                    "value": int(fmt.ListValue),
                    "text": one_line(paras.texts[where], 80),
                }
            )
        if not items:
            continue
        items.sort(key=lambda i: i["paragraph_index"])
        look = ""
        if not bullet:
            first = doc.Paragraphs(items[0]["paragraph_index"] + 1).Range.ListFormat
            try:
                level = first.ListTemplate.ListLevels(items[0]["level"])
                look = f"{level.NumberFormat}|{level.NumberStyle}"
            except Exception:
                look = re.sub(r"\w+", "%", items[0]["number"])
        found.append({"type": "bullet" if bullet else "number", "look": look, "items": items})
    found.sort(key=lambda i: i["items"][0]["paragraph_index"])
    return found


def _numbering_issues(lists: list[dict[str, Any]]) -> list[dict[str, Any]]:
    issues = []
    last: dict[str, dict[str, Any]] = {}  # per look, the last top item of the list before
    for li in lists:
        if li["type"] == "bullet":
            continue
        current: dict[int, int] = {}
        top = li["items"][0]["level"]
        for n, item in enumerate(li["items"]):
            level, value = item["level"], item["value"]
            where = {"paragraph_index": item["paragraph_index"], "number": item["number"]}
            if n == 0:
                before = last.get(li["look"])
                expected = before["value"] + 1 if before else 1
                if value == 1 and before:
                    issues.append({"issue": "restart", **where, "previous_number": before["number"],
                                   "previous_paragraph_index": before["paragraph_index"]})
                elif value != expected:
                    issues.append({"issue": "gap", **where, "expected": expected,
                                   **({"previous_number": before["number"]} if before else {})})
            elif level > max(current) + 1:
                issues.append({"issue": "skipped level", **where, "level": level, "previous_level": max(current)})
            elif value != current.get(level, 0) + 1 and level in current:
                issues.append({"issue": "gap", **where, "expected": current[level] + 1})
            current = {k: v for k, v in current.items() if k < level} | {level: value}
            if level == top:
                last[li["look"]] = item
    return issues


def _new_level(level: Any, number_format: str, style: int, indent: float, trailing: int) -> None:
    level.NumberFormat = number_format
    level.NumberStyle = style
    level.TrailingCharacter = trailing  # 0 tab, 1 space
    level.Alignment = 0
    level.NumberPosition = 0
    level.TextPosition = indent
    level.TabPosition = indent if indent else 9999999
    level.StartAt = 1


def _reapply(doc: Any, targets: list[int], template: Any, resume: bool, keep_levels: bool = True) -> None:
    """Move paragraphs to a list. Word misses the first one unless the old numbers go first."""
    levels = []
    for i in targets:
        fmt = doc.Paragraphs(i + 1).Range.ListFormat
        levels.append(int(fmt.ListLevelNumber) if keep_levels and int(fmt.ListType) else 1)
        if int(fmt.ListType):
            fmt.RemoveNumbers()
    # Whole stretches at once: cell by cell, Word starts a second list inside a table.
    stretches: list[list[int]] = []
    for i in targets:
        if stretches and all(_is_row_end(doc.Paragraphs(k + 1)) for k in range(stretches[-1][-1] + 1, i)):
            stretches[-1].append(i)
        else:
            stretches.append([i])
    for n, part in enumerate(stretches):
        rng = doc.Range(int(doc.Paragraphs(part[0] + 1).Range.Start), int(doc.Paragraphs(part[-1] + 1).Range.End))
        rng.ListFormat.ApplyListTemplate(template, resume or n > 0, WD_APPLY_TO_SELECTION)
    for i, level in zip(targets, levels):
        if level != 1:
            doc.Paragraphs(i + 1).Range.ListFormat.ListLevelNumber = level


def _word_numbering_sync(
    action: str = "list",
    paragraph_index: int | None = None,
    end_paragraph: int | None = None,
    style: str | None = None,
    number_format: str | None = None,
    levels: int = 3,
    value: int = 1,
    max_results: int = 200,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    act = action.strip().lower()
    if act not in ("list", "continue_previous", "restart_at", "apply", "remove"):
        raise ValueError(f"Unsupported action: {action}. Use list/continue_previous/restart_at/apply/remove.")
    if style not in (None, "numbered", "bulleted", "headings"):
        raise ValueError("style must be numbered, bulleted or headings")

    if act == "list":
        found = _lists(doc, _Paragraphs(doc))
        left = int(max_results)
        out: dict[str, Any] = {"name": doc.Name, "total": sum(len(i["items"]) for i in found), "lists": []}
        for n, li in enumerate(found):
            if left <= 0:
                break
            shown = [{k: v for k, v in i.items() if k != "value"} for i in li["items"][:left]]
            left -= len(shown)
            out["lists"].append({"list": n, "type": li["type"], "items": shown})
        if out["total"] > int(max_results):
            out["truncated"] = True
        out["issues"] = _numbering_issues(found)[: int(max_results)]
        return out

    if style == "headings" and act in ("apply", "remove"):
        return _number_headings(app, doc, act, int(levels), number_format)
    if act == "apply" and style is None:
        raise ValueError("style is required for apply: numbered, bulleted or headings")
    get_paragraph(doc, paragraph_index)
    first = int(paragraph_index)  # type: ignore[arg-type]
    last = first if end_paragraph is None else int(end_paragraph)
    get_paragraph(doc, last)
    if last < first:
        raise ValueError("end_paragraph is before paragraph_index")

    undo = _begin_undo(app, f"Numbering {act}")
    try:
        if act == "remove":
            targets = [i for i in range(first, last + 1) if int(doc.Paragraphs(i + 1).Range.ListFormat.ListType)]
            for i in targets:
                doc.Paragraphs(i + 1).Range.ListFormat.RemoveNumbers()
        elif act == "apply":
            # Cells' end-of-row marks are paragraphs too, and cannot carry a number.
            targets = [i for i in range(first, last + 1) if not _is_row_end(doc.Paragraphs(i + 1))]
            template = doc.ListTemplates.Add(False)
            level = template.ListLevels(1)
            if style == "bulleted":
                _new_level(level, number_format or chr(0xF06C), WD_BULLET_STYLE, 18, 0)
                if not number_format:
                    level.Font.Name = "Wingdings"
            else:
                fmt, kind = _parse_format(number_format or "1.")
                _new_level(level, fmt, kind, 24, 0)
            _reapply(doc, targets, template, False, keep_levels=False)
        else:
            targets = _move_list(doc, first, end_paragraph, act, int(value))
        numbers = [
            {"paragraph_index": i, "number": str(doc.Paragraphs(i + 1).Range.ListFormat.ListString or "")}
            for i in targets[:50]
        ]
        return {"action": act, "changed": len(targets), "paragraphs": numbers}
    finally:
        _end_undo(undo)


def _is_row_end(para: Any) -> bool:
    return str(para.Range.Text or "") == "\r\x07" and int(para.Range.End) - int(para.Range.Start) == 1 \
        and bool(para.Range.Information(31))


def _move_list(doc: Any, first: int, end_paragraph: int | None, act: str, value: int) -> list[int]:
    found = [li for li in _lists(doc, _Paragraphs(doc)) if li["type"] == "number"]
    own = next((li for li in found if any(i["paragraph_index"] == first for i in li["items"])), None)
    if own is None:
        raise ValueError(f"Paragraph {first} is not automatically numbered; use apply first")
    targets = [i["paragraph_index"] for i in own["items"] if i["paragraph_index"] >= first]
    if end_paragraph is not None:
        targets = [i for i in targets if i <= int(end_paragraph)]
    template = doc.Paragraphs(first + 1).Range.ListFormat.ListTemplate

    if act == "restart_at":
        item = next(i for i in own["items"] if i["paragraph_index"] == first)
        if item["level"] != 1:
            raise ValueError("restart_at works on top-level items only; sub-levels restart by themselves under each parent")
        if value < 0:
            raise ValueError("value must be 0 or more")
        level = template.ListLevels(1)
        usual = int(level.StartAt)
        level.StartAt = value
        try:
            _reapply(doc, targets, template, False)
        finally:
            level.StartAt = usual
        return targets

    earlier = [li for li in found if li["items"][0]["paragraph_index"] < first and li is not own]
    if own["items"][0]["paragraph_index"] < first:
        raise ValueError(f"Paragraph {first} already continues the list before it")
    if not earlier:
        raise ValueError(f"There is no numbered list before paragraph {first}")
    before = max(
        (i["paragraph_index"] for li in earlier for i in li["items"] if i["paragraph_index"] < first),
    )
    _reapply(doc, targets, doc.Paragraphs(before + 1).Range.ListFormat.ListTemplate, True)
    return targets


def _number_headings(app: Any, doc: Any, act: str, levels: int, number_format: str | None) -> dict[str, Any]:
    if not 1 <= levels <= 9:
        raise ValueError("levels must be 1 to 9")
    if number_format:
        raise ValueError("headings are numbered 1, 1.1, 1.1.1; number_format does not apply")
    undo = _begin_undo(app, f"Heading numbers {act}")
    try:
        if act == "remove":
            for n in range(1, 10):
                style = doc.Styles(-1 - n)
                if style.ListTemplate is not None:
                    style.LinkToListTemplate(None)
        else:
            template = doc.ListTemplates.Add(True)
            for n in range(1, levels + 1):
                level = template.ListLevels(n)
                _new_level(level, ".".join(f"%{k}" for k in range(1, n + 1)), 0, 0, 1)
                level.LinkedStyle = str(doc.Styles(-1 - n).NameLocal)
            headings = []
            paras = _Paragraphs(doc)
            for li in range(1, int(doc.Lists.Count) + 1):
                for p in doc.Lists(li).ListParagraphs:
                    if int(p.OutlineLevel) <= levels:
                        i = paras.at(int(p.Range.Start))
                        number = str(p.Range.ListFormat.ListString or "")
                        headings.append({"paragraph_index": i, "number": number, "text": one_line(paras.texts[i], 60)})
            headings.sort(key=lambda h: h["paragraph_index"])
            typed = [h["paragraph_index"] for h in headings if _TYPED_NUMBER.match(h["text"])]
            out: dict[str, Any] = {"action": act, "style": "headings", "headings": headings[:50], "total": len(headings)}
            if typed:
                out["also_typed_by_hand"] = typed[:50]
                out["note"] = "These headings also start with a number typed as text; remove that text."
            return out
        return {"action": act, "style": "headings"}
    finally:
        _end_undo(undo)


# --- checking and updating --------------------------------------------------

_KNOWN_LABELS = ("圖表", "表格", "附圖", "附表", "圖", "表", "Figure", "Table", "Fig.")
_NUMBER_PATTERN = r"[0-9０-９]+(?:[-‑–.．][0-9０-９]+)*|[一二三四五六七八九十]+(?![張個份種項件幅些般樣部])"
_NOT_BEFORE = {"圖": "地意試企版截插構藍附貼製繪略草縮", "表": "代發外儀手列圖報附填製課"}


def _typed_reference_pattern(labels: list[str]) -> re.Pattern[str]:
    parts = []
    for label in sorted({*labels, *_KNOWN_LABELS}, key=len, reverse=True):
        if label.isascii():
            parts.append(rf"(?<![A-Za-z]){re.escape(label)}")
        else:
            parts.append((f"(?<![{_NOT_BEFORE[label]}])" if label in _NOT_BEFORE else "") + re.escape(label))
    return re.compile(rf"({'|'.join(parts)})[ \u3000\u00a0]*({_NUMBER_PATTERN})", re.I)


def _same_label(label: str) -> str:
    label = label.replace("_", " ").casefold()
    return "figure" if label == "fig." else label


def _toc_problem(f: dict[str, Any], headings: list[str]) -> str | None:
    levels = re.search(r'\\o\s*"(\d)-(\d)"', f["code"])
    if not levels or re.search(r"\\[bct]\b", f["code"]):
        return None
    low, high = int(levels.group(1)), int(levels.group(2))
    lines = [re.sub(r"\s|\x02", "", x) for x in re.split(r"[\r\n]", f["result"]) if x.strip()]
    # Word's list of headings indents each level by two spaces.
    wanted = [
        re.sub(r"\s|\x02", "", t) for t in headings if t.strip() and low <= (len(t) - len(t.lstrip(" "))) // 2 + 1 <= high
    ]
    missing = [t for t in wanted if not any(t in line for line in lines)]
    if missing:
        return f"headings missing from the table of contents: {missing[:5]}"
    if len(lines) != len(wanted):
        return f"the table of contents has {len(lines)} entries for {len(wanted)} headings"
    return None


def _word_check_document_sync(max_results: int = 100, doc_name: str | None = None) -> dict[str, Any]:
    _, doc = _get_word_and_doc(doc_name)
    paras = _Paragraphs(doc)
    body = _fields(doc)
    issues: list[dict[str, Any]] = []

    # Fields, everywhere.
    outside = [
        (STORY_NAMES.get(int(s.StoryType), "other"), _field_info(f))
        for s in stories(doc)
        if int(s.StoryType) != WD_MAIN_STORY
        for f in s.Fields
    ]
    stale_numbers = {id(f): want for f, want in _stale_seq(body)}
    headings: list[str] | None = None
    for location, f in [("body", f) for f in body] + outside:
        where: dict[str, Any] = {"paragraph_index": paras.at(f["start"])} if location == "body" else {"location": location}
        shown = {"shows": one_line(f["result"], 80), "field": f["code"][:80]}
        name = _first_argument(f["code"])
        if f["type"] == WD_FIELD_HYPERLINK:
            m = re.search(r'\\l\s+"([^"]+)"', f["code"])
            is_local = m and re.match(r'\s*HYPERLINK\s+\\l', f["code"], re.I)
            if is_local and m.group(1) != "_top" and not doc.Bookmarks.Exists(m.group(1)):
                issues.append({"issue": "broken reference", **where, **shown, "detail": "the link's target no longer exists"})
        elif _is_reference(f) and not doc.Bookmarks.Exists(name):
            issues.append({"issue": "broken reference", **where, **shown, "detail": "the target no longer exists"})
        elif f["type"] != WD_FIELD_TOC and _ERROR_TEXT.search(f["result"]):
            issues.append({"issue": "broken reference", **where, **shown})
        elif _is_reference(f):
            want = _stale_reference(doc, f)
            if want is not None:
                issues.append({"issue": "stale field", **where, **shown, "should_show": one_line(want, 80)})
        elif id(f) in stale_numbers:
            issues.append({"issue": "stale field", **where, **shown, "should_show": stale_numbers[id(f)]})
        elif f["type"] == WD_FIELD_TOC and location == "body":
            if headings is None:
                headings = [str(h) for h in doc.GetCrossReferenceItems(_REF_TYPES["heading"]) or ()]
            problem = _toc_problem(f, headings)
            if problem:
                issues.append({"issue": "stale field", **where, "field": f["code"][:80], "detail": problem})

    issues += [
        {"issue": "numbering gap", **{k: v for k, v in i.items() if k != "issue"}, "detail": i["issue"]}
        for i in _numbering_issues(_lists(doc, paras))
        if i["issue"] != "restart"
    ]

    # Captions, and references to them.
    captions = _captions(doc, body, paras)
    pattern = _typed_reference_pattern([c["label"].replace("_", " ") for c in captions])
    tocs = [(f["start"], f["end"]) for f in body if f["type"] == WD_FIELD_TOC]
    numbered = {(_same_label(c["label"]), _number(c["number"])): c for c in captions}
    captioned = {c["paragraph_index"] for c in captions}
    typed: list[tuple[int, str, tuple[str, str]]] = []
    typed_captions: dict[tuple[str, str], int] = {}
    for i, text in enumerate(paras.texts):
        is_error = _ERROR_MESSAGE.search(text)
        if not is_error and not pattern.search(text):
            continue
        start, end = paras.bounds(i)
        if is_error and not any(f["start"] < end and f["end"] > start for f in body):
            issues.append({"issue": "broken reference", "paragraph_index": i, "shows": one_line(text, 80),
                           "detail": "error text left as plain text"})
        if not pattern.search(text) or any(s <= start < e for s, e in tocs):
            continue
        # Blank out what fields show: those references are live.
        for f in body:
            if f["start"] < end and f["end"] > start and f["result"]:
                at = len(plain(doc.Range(start, f["start"]))) if f["start"] > start else 0
                text = text[:at] + "\x00" * len(f["result"]) + text[at + len(f["result"]):]
        for m in pattern.finditer(text):
            key = (_same_label(m.group(1)), _number(re.sub("[‑–]", "-", m.group(2))))
            rest = text[m.end():]
            if not text[: m.start()].strip() and i not in captioned and len(text) <= 80 and not text.rstrip().endswith(("。", "，", ".")) \
                    and (not rest or rest[0] in " \u3000：:.、．"):
                typed_captions[key] = i
            else:
                typed.append((i, m.group(0), key))
    for i, shown_text, key in typed:
        entry: dict[str, Any] = {"paragraph_index": i, "text": shown_text}
        if key in numbered:
            entry = {"issue": "typed reference", **entry, "detail": "typed by hand; replace it with a cross-reference"}
        elif key in typed_captions:
            entry = {"issue": "typed reference", **entry, "detail": f"its caption (paragraph {typed_captions[key]}) is typed by hand too"}
        else:
            entry = {"issue": "reference without caption", **entry}
        issues.append(entry)

    targets = []
    for f in [*body, *(f for _, f in outside)]:
        if _is_reference(f) and doc.Bookmarks.Exists(_first_argument(f["code"])):
            rng = doc.Bookmarks(_first_argument(f["code"])).Range
            if int(rng.StoryType) == WD_MAIN_STORY and not any(s <= f["start"] < e for s, e in tocs):
                targets.append((int(rng.Start), int(rng.End)))
    typed_keys = {key for _, _, key in typed}
    for c in captions:
        start, end = c["bounds"]
        if any(s < end and e > start for s, e in targets):
            continue
        entry = {"issue": "caption not referenced", "paragraph_index": c["paragraph_index"], "text": one_line(c["text"], 80)}
        if (_same_label(c["label"]), _number(c["number"])) in typed_keys:
            entry["detail"] = "only mentioned as typed text"
        issues.append(entry)

    counts: dict[str, int] = {}
    for entry in issues:
        counts[entry["issue"]] = counts.get(entry["issue"], 0) + 1
    return _capped({"name": doc.Name, "counts": counts}, "issues", issues, max_results)


def _word_update_fields_sync(doc_name: str | None = None) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    undo = _begin_undo(app, "Update fields")
    try:
        updated: dict[str, int] = {}
        skipped = 0

        def update(rng: Any, place: str) -> None:
            nonlocal skipped
            count = int(rng.Fields.Count)
            if not count:
                return
            # These open a dialog when updated, which would leave Word waiting.
            asking = [f for f in rng.Fields if int(f.Type) in (WD_FIELD_ASK, WD_FIELD_FILLIN) and not f.Locked]
            for f in asking:
                f.Locked = True
            try:
                rng.Fields.Update()
            finally:
                for f in asking:
                    f.Locked = False
            skipped += len(asking)
            updated[place] = updated.get(place, 0) + count - len(asking)

        for story in stories(doc):
            kind = int(story.StoryType)
            place = STORY_NAMES.get(kind, "other")
            update(story, place)
            if 6 <= kind <= 11:  # text boxes in headers and footers have no story of their own
                for shape in story.ShapeRange:
                    try:
                        inner = shape.TextFrame.TextRange if shape.TextFrame.HasText else None
                    except Exception:
                        inner = None  # pictures and lines
                    if inner is not None:
                        update(inner, place)
        for tables in (doc.TablesOfContents, doc.TablesOfFigures):
            for i in range(1, int(tables.Count) + 1):
                tables(i).Update()
        broken = [
            {"location": STORY_NAMES.get(int(s.StoryType), "other"), "field": info["code"][:80], "shows": one_line(info["result"], 80)}
            for s in stories(doc)
            for info in map(_field_info, s.Fields)
            if info["type"] != WD_FIELD_TOC and _ERROR_TEXT.search(info["result"])
        ]
        out: dict[str, Any] = {"name": doc.Name, "updated": updated, "broken": broken[:50], "broken_count": len(broken)}
        if skipped:
            out["skipped_fields_that_ask_the_user"] = skipped
        return out
    finally:
        _end_undo(undo)


# --- public -----------------------------------------------------------------


def word_notes(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_notes_sync, **kwargs)


def word_bookmarks(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_bookmarks_sync, **kwargs)


def word_captions(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_captions_sync, **kwargs)


def word_cross_reference(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_cross_reference_sync, **kwargs)


def word_numbering(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_numbering_sync, **kwargs)


def word_check_document(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_check_document_sync, **kwargs)


def word_update_fields(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_update_fields_sync, **kwargs)


_INT = {"type": "integer"}
_STR = {"type": "string"}


def _action(*names: str) -> dict[str, Any]:
    return {"type": "string", "enum": list(names), "default": "list"}


SCHEMAS: list[dict[str, Any]] = [
    tool(
        "word_notes",
        "Footnotes and endnotes: list, add (at a paragraph's end or after given text in it), edit, delete.",
        {
            "action": _action("list", "add", "edit", "delete"),
            "kind": {"type": "string", "enum": ["footnote", "endnote"], "description": "Default footnote; list shows both"},
            "index": {"type": "integer", "description": "1-based note number, for edit and delete"},
            "paragraph_index": _INT,
            "after_text": _STR,
            "text": {"type": "string", "description": "The note"},
            "max_results": {"type": "integer", "default": 100},
            "doc_name": _STR,
        },
    ),
    tool(
        "word_bookmarks",
        "Bookmarks: list, add (on a paragraph, or on given text in it), delete.",
        {
            "action": _action("list", "add", "delete"),
            "name": _STR,
            "paragraph_index": _INT,
            "text": {"type": "string", "description": "Part of the paragraph to mark"},
            "max_results": {"type": "integer", "default": 100},
            "doc_name": _STR,
        },
    ),
    tool(
        "word_captions",
        "List captions, or add an automatically numbered one to a paragraph, table or inline picture (all 0-based; give one).",
        {
            "action": _action("list", "add"),
            "label": {"type": "string", "description": "圖, 表, Figure, Table or your own"},
            "text": {"type": "string", "description": "Without label and number"},
            "paragraph_index": _INT,
            "table_index": _INT,
            "image_index": _INT,
            "position": {"type": "string", "enum": ["above", "below"], "description": "Default: tables above, others below"},
            "alignment": {"type": "string", "enum": ["left", "center", "right"]},
            "font_zh": _STR,
            "font_en": _STR,
            "font_size": {"type": "number"},
            "max_results": {"type": "integer", "default": 100},
            "doc_name": _STR,
        },
    ),
    tool(
        "word_cross_reference",
        "List what can be referred to, or insert a live cross-reference at a paragraph's end or in place of a placeholder such as [圖1].",
        {
            "action": _action("list", "insert"),
            "target_type": {"type": "string", "enum": ["caption", "heading", "numbered", "bookmark", "footnote", "endnote"]},
            "label": {"type": "string", "description": "Caption label, such as 圖"},
            "target": {"type": ["integer", "string"], "description": "Index or text from list, such as 圖 1"},
            "show": {"type": "string", "enum": ["label_number", "number", "full_text", "page"]},
            "paragraph_index": _INT,
            "placeholder": {"type": "string", "description": "Without paragraph_index, replaced everywhere"},
            "max_results": {"type": "integer", "default": 50},
            "doc_name": _STR,
        },
    ),
    tool(
        "word_numbering",
        "List automatic numbering with gaps and restarts; continue or restart a list from a paragraph; apply or remove numbers.",
        {
            "action": _action("list", "continue_previous", "restart_at", "apply", "remove"),
            "paragraph_index": _INT,
            "end_paragraph": {"type": "integer", "description": "Last paragraph, included"},
            "style": {
                "type": "string",
                "enum": ["numbered", "bulleted", "headings"],
                "description": "headings: 1, 1.1, 1.1.1 on the heading styles of the whole document",
            },
            "number_format": {"type": "string", "description": "Sample: 1. (1) 一、 (一) A. i."},
            "levels": {"type": "integer", "default": 3, "description": "Heading levels"},
            "value": {"type": "integer", "default": 1, "description": "For restart_at"},
            "max_results": {"type": "integer", "default": 200},
            "doc_name": _STR,
        },
    ),
    tool(
        "word_check_document",
        "Find broken references, outdated fields, numbering gaps, captions nobody refers to, and references typed by hand.",
        {"max_results": {"type": "integer", "default": 100}, "doc_name": _STR},
    ),
    tool(
        "word_update_fields",
        "Update every field, including tables of contents, headers, footers and notes; reports the broken ones.",
        {"doc_name": _STR},
    ),
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {
    "word_notes": word_notes,
    "word_bookmarks": word_bookmarks,
    "word_captions": word_captions,
    "word_cross_reference": word_cross_reference,
    "word_numbering": word_numbering,
    "word_check_document": word_check_document,
    "word_update_fields": word_update_fields,
}
READ_ONLY: set[str] = {"word_check_document"}
