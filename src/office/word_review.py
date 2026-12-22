"""Word comments and tracked changes."""

from __future__ import annotations

from typing import Any, Callable, Iterator

from ..com_worker import run_com
from .schema import tool
from .word import _begin_undo, _clean_word_text, _end_undo, _get_word_and_doc

WD_MAIN_STORY = 1
WD_WINDOW_MINIMIZE = 2
WD_WINDOW_NORMAL = 0
STORY_NAMES = {
    1: "body", 2: "footnotes", 3: "endnotes", 4: "comments", 5: "text box",
    6: "header", 7: "header", 8: "footer", 9: "footer", 10: "header", 11: "footer",
}
REVISION_TYPES = {
    1: "insert", 2: "delete", 3: "format", 4: "paragraph number", 5: "field display", 6: "reconcile",
    7: "conflict", 8: "style", 9: "replace", 10: "paragraph format", 11: "table format",
    12: "section format", 13: "style definition", 14: "moved from", 15: "moved to",
    16: "cell insert", 17: "cell delete", 18: "cell merge", 19: "cell split",
    20: "conflict insert", 21: "conflict delete",
}


def plain(rng: Any) -> str:
    """Visible text of a range: never field codes, even when the user displays them."""
    try:
        rng.TextRetrievalMode.IncludeFieldCodes = False
    except Exception:
        pass
    return str(rng.Text or "")


def one_line(text: str, limit: int = 200) -> str:
    text = " ".join(text.replace("\x07", " ").replace("\x02", "").split())
    return text if len(text) <= limit else text[:limit] + "…"


def get_paragraph(doc: Any, index: Any) -> Any:
    total = int(doc.Paragraphs.Count)
    if index is None:
        raise ValueError("paragraph_index is required")
    if not 0 <= int(index) < total:
        raise ValueError(f"paragraph_index {index} is out of range; the document has paragraphs 0 to {total - 1}")
    return doc.Paragraphs(int(index) + 1)


def paragraph_index(doc: Any, rng: Any) -> int | None:
    """0-based index of the body paragraph where rng starts; None outside the body."""
    if int(rng.StoryType) != WD_MAIN_STORY:
        return None
    end = min(int(rng.Start) + 1, int(doc.Content.End))
    return int(doc.Range(0, end).Paragraphs.Count) - 1


def stories(doc: Any) -> Iterator[Any]:
    """Body first, then every header, footer, footnote and text box story."""
    others = []
    for story in doc.StoryRanges:
        while story is not None:
            if int(story.StoryType) == WD_MAIN_STORY:
                yield story
            else:
                others.append(story)
            story = story.NextStoryRange
    yield from others


def pick(items: Any, indices: list[int] | int | None, what: str) -> list[int]:
    total = int(items) if isinstance(items, int) else int(items.Count)
    if indices is None or indices == []:
        raise ValueError(f"indices is required; list the {what}s first")
    wanted = sorted({int(i) for i in (indices if isinstance(indices, (list, tuple)) else [indices])})
    bad = [i for i in wanted if not 1 <= i <= total]
    if bad:
        raise ValueError(f"No {what} with index {bad}; valid indices are 1 to {total}" if total else f"The document has no {what}s")
    return wanted


def _stamp(item: Any) -> str:
    try:
        return item.Date.strftime("%Y-%m-%d %H:%M")
    except Exception:
        return ""


# --- comments ---------------------------------------------------------------


def _word_comments_sync(
    action: str = "list",
    indices: list[int] | None = None,
    text: str | None = None,
    include_resolved: bool = True,
    max_results: int = 100,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    act = action.strip().lower()

    if act == "list":
        found: list[dict[str, Any]] = []
        by_index: dict[int, dict[str, Any]] = {}
        hidden = 0
        for i in range(1, int(doc.Comments.Count) + 1):
            c = doc.Comments(i)
            entry = {"index": i, "author": str(c.Author), "date": _stamp(c), "text": _clean_word_text(plain(c.Range))}
            parent = c.Ancestor
            if parent is not None:
                if int(parent.Index) in by_index:
                    by_index[int(parent.Index)]["replies"].append(entry)
                continue
            resolved = bool(c.Done)
            if resolved and not include_resolved:
                hidden += 1
                continue
            entry.update(
                anchor=one_line(plain(c.Scope)),
                paragraph_index=paragraph_index(doc, c.Scope),
                resolved=resolved,
                replies=[],
            )
            by_index[i] = entry
            found.append(entry)
        out: dict[str, Any] = {"name": doc.Name, "total": len(found), "comments": found[: int(max_results)]}
        if hidden:
            out["resolved_not_shown"] = hidden
        if len(found) > int(max_results):
            out["truncated"] = True
        return out

    if act not in ("reply", "resolve", "reopen", "delete"):
        raise ValueError(f"Unsupported action: {action}. Use list/reply/resolve/reopen/delete.")
    wanted = pick(doc.Comments, indices, "comment")
    if act == "reply" and not (text or "").strip():
        raise ValueError("text is required for reply")

    undo = _begin_undo(app, f"Comment {act}")
    try:
        done: list[int] = []
        # From the back, so that new replies and deletions do not move what is still to do.
        for i in reversed(wanted):
            if i > int(doc.Comments.Count):
                continue  # a reply that went away with its parent
            c = doc.Comments(i)
            top = c.Ancestor or c
            if act == "reply":
                top.Replies.Add(top.Scope, str(text))
            elif act == "delete":
                c.DeleteRecursively() if c.Ancestor is None else c.Delete()
            else:
                top.Done = act == "resolve"
            done.append(i)
        return {"action": act, "indices": sorted(done), "comment_count": int(doc.Comments.Count)}
    finally:
        _end_undo(undo)


# --- tracked changes --------------------------------------------------------


def _revisions(doc: Any) -> list[tuple[Any, int]]:
    """(story, position in that story) for every revision. The place in this list + 1 is the tool's index.

    Word's own Document.Revisions leaves out headers, footers and notes.
    """
    return [(s, i) for s in stories(doc) for i in range(1, int(s.Revisions.Count) + 1)]


def _signature(rev: Any) -> tuple[Any, ...]:
    return int(rev.Type), int(rev.Range.Start), str(rev.Author), _stamp(rev)


def _describe_revision(doc: Any, index: int, story: Any, rev: Any) -> dict[str, Any]:
    rng = rev.Range
    kind = int(rev.Type)
    entry: dict[str, Any] = {
        "index": index,
        "type": REVISION_TYPES.get(kind, f"type {kind}"),
        "author": str(rev.Author),
        "date": _stamp(rev),
        "text": "¶" if plain(rng) == "\r" else one_line(plain(rng)),
        "paragraph_index": paragraph_index(doc, rng),
    }
    detail = str(rev.FormatDescription or "")
    if detail:
        entry["format"] = detail
    if int(story.StoryType) != WD_MAIN_STORY:
        entry["location"] = STORY_NAMES.get(int(story.StoryType), "other")
    before, after = rng.Duplicate, rng.Duplicate
    before.SetRange(max(int(story.Start), int(rng.Start) - 20), int(rng.Start))
    after.SetRange(int(rng.End), min(int(story.End), int(rng.End) + 20))
    entry["context"] = f"{one_line(plain(before))}[…]{one_line(plain(after))}"
    return entry


def _word_revisions_sync(
    action: str = "list",
    indices: list[int] | None = None,
    author: str | None = None,
    all: bool = False,
    max_results: int = 100,
    doc_name: str | None = None,
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    act = action.strip().lower()
    if act not in ("list", "accept", "reject"):
        raise ValueError(f"Unsupported action: {action}. Use list/accept/reject.")
    if act != "list" and not (indices or author or all):
        raise ValueError("Say which changes: indices, author, or all=true")

    refs = _revisions(doc)
    chosen = list(range(1, len(refs) + 1))
    if indices:
        chosen = pick(len(refs), indices, "tracked change")
    if author:
        key = author.strip().lower()
        authors = {i: str(refs[i - 1][0].Revisions(refs[i - 1][1]).Author) for i in chosen}
        chosen = [i for i in chosen if authors[i].strip().lower() == key]
        if not chosen and act != "list":
            raise ValueError(f"No tracked changes by {author}. Authors: {sorted(set(authors.values()))}")

    if act == "list":
        shown = chosen[: int(max_results)]
        out: dict[str, Any] = {
            "name": doc.Name,
            "tracking": bool(doc.TrackRevisions),
            "total": len(chosen),
            "revisions": [
                _describe_revision(doc, i, refs[i - 1][0], refs[i - 1][0].Revisions(refs[i - 1][1])) for i in shown
            ],
        }
        if len(shown) < len(chosen):
            out["truncated"] = True
        return out

    tracking = bool(doc.TrackRevisions)
    marks = {i: _signature(refs[i - 1][0].Revisions(refs[i - 1][1])) for i in chosen}
    undo = _begin_undo(app, f"Revisions {act}")
    try:
        handled: list[int] = []
        with_pair: list[int] = []
        # From the back: what lies behind a change cannot move the ones still to do.
        for i in reversed(chosen):
            story, pos = refs[i - 1]
            rev = story.Revisions(pos) if pos <= int(story.Revisions.Count) else None
            if rev is None or _signature(rev) != marks[i]:
                rev = next((r for r in story.Revisions if _signature(r) == marks[i]), None)
            if rev is None:
                with_pair.append(i)  # e.g. the other half of a move
                continue
            rev.Accept() if act == "accept" else rev.Reject()
            handled.append(i)
        if bool(doc.TrackRevisions) != tracking:
            doc.TrackRevisions = tracking
        remaining = len(_revisions(doc))
        out = {"action": act, "processed": len(handled), "remaining": remaining, "tracking": tracking}
        if with_pair:
            out["resolved_with_another_change"] = sorted(with_pair)
        expected = len(refs) - len(chosen)
        if remaining != expected:
            out["note"] = f"{expected} changes were expected to remain; Word merged or split some. List them again."
        return out
    finally:
        _end_undo(undo)


# --- jumping to a place (called by the server, not by the model) ------------


def _show(app: Any, doc: Any, rng: Any) -> None:
    doc.Activate()
    window = doc.ActiveWindow
    if int(window.WindowState) == WD_WINDOW_MINIMIZE:
        window.WindowState = WD_WINDOW_NORMAL
    rng.Select()
    window.ScrollIntoView(rng, True)
    try:
        app.Activate()
    except Exception:
        pass  # Windows may refuse to change the foreground window


def _goto_sync(target_paragraph: int, doc_name: str | None = None) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    para = get_paragraph(doc, target_paragraph)
    _show(app, doc, para.Range)
    return {"name": doc.Name, "paragraph_index": int(target_paragraph), "text": one_line(plain(para.Range))}


def _goto_revision_sync(index: int, doc_name: str | None = None) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    refs = _revisions(doc)
    pick(len(refs), [index], "tracked change")
    story, pos = refs[int(index) - 1]
    rev = story.Revisions(pos)
    _show(app, doc, rev.Range)
    return {"name": doc.Name, **_describe_revision(doc, int(index), story, rev)}


def goto(target_paragraph: int, doc_name: str | None = None) -> dict[str, Any]:
    return run_com(_goto_sync, target_paragraph, doc_name)


def goto_revision(index: int, doc_name: str | None = None) -> dict[str, Any]:
    return run_com(_goto_revision_sync, index, doc_name)


def word_comments(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_comments_sync, **kwargs)


def word_revisions(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_revisions_sync, **kwargs)


_INDICES = {"type": "array", "items": {"type": "integer"}, "description": "1-based, from list"}

SCHEMAS: list[dict[str, Any]] = [
    tool(
        "word_comments",
        "List comments with their replies, or reply to, resolve, reopen or delete them. Indices change after reply and delete.",
        {
            "action": {"type": "string", "enum": ["list", "reply", "resolve", "reopen", "delete"], "default": "list"},
            "indices": _INDICES,
            "text": {"type": "string", "description": "Reply text"},
            "include_resolved": {"type": "boolean", "default": True},
            "max_results": {"type": "integer", "default": 100},
            "doc_name": {"type": "string"},
        },
    ),
    tool(
        "word_revisions",
        "List tracked changes, or accept/reject them by indices, by author, or all. List again after each accept/reject.",
        {
            "action": {"type": "string", "enum": ["list", "accept", "reject"], "default": "list"},
            "indices": _INDICES,
            "author": {"type": "string"},
            "all": {"type": "boolean", "default": False},
            "max_results": {"type": "integer", "default": 100},
            "doc_name": {"type": "string"},
        },
    ),
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {
    "word_comments": word_comments,
    "word_revisions": word_revisions,
}
READ_ONLY: set[str] = set()
