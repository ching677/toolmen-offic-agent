"""Bring slides over from another presentation."""

from __future__ import annotations

import tempfile
from pathlib import Path
from typing import Any, Callable

from ..com_worker import run_com
from .files import user_path
from .ppt_design import _slide
from .powerpoint import MSO_FALSE, MSO_TRUE, _get_ppt_and_pres
from .schema import tool
from .word_review import one_line


def _open_deck(app: Any, name: str) -> Any | None:
    wanted = name.strip().lower()
    for pres in app.Presentations:
        if wanted in (str(pres.Name).lower(), str(pres.FullName).lower()):
            return pres
    return None


def _title(slide: Any) -> str:
    if slide.Shapes.HasTitle and slide.Shapes.Title.TextFrame.HasText:
        return one_line(str(slide.Shapes.Title.TextFrame.TextRange.Text), 80)
    for sh in slide.Shapes:
        if sh.HasTextFrame and sh.TextFrame.HasText:
            return one_line(str(sh.TextFrame.TextRange.Text), 80)
    return ""


def _ppt_import_slides_sync(
    source: str,
    action: str = "list",
    slides: list[int] | None = None,
    position: int | None = None,
    keep_design: bool = False,
    pres_name: str | None = None,
) -> dict[str, Any]:
    act = str(action).strip().lower()
    if act not in ("list", "insert"):
        raise ValueError(f"Unsupported action: {action}. Use list or insert.")
    app, pres = _get_ppt_and_pres(pres_name)
    opened = _open_deck(app, source)
    if opened is not None and str(opened.FullName) == str(pres.FullName):
        raise ValueError("The source is this presentation itself. Use ppt_manage_slides to duplicate slides.")
    with tempfile.TemporaryDirectory(prefix="toolmen-", ignore_cleanup_errors=True) as tmp:
        if opened is not None:  # what the user sees now, unsaved changes included
            path = Path(tmp) / "source.pptx"
            opened.SaveCopyAs(str(path))
        else:
            path = user_path(source, pres, must_exist=True)
            if path.suffix.lower() not in (".pptx", ".pptm", ".ppt", ".potx", ".ppsx"):
                raise ValueError(f"Not a PowerPoint file: {path.name}")
        deck = app.Presentations.Open(str(path), MSO_TRUE, MSO_FALSE, MSO_FALSE)  # read-only, no window
        try:
            total = int(deck.Slides.Count)
            if act == "list":
                return {"source": Path(source).name, "slides": [{"slide_index": i, "title": _title(deck.Slides(i + 1))} for i in range(total)]}
            wanted = list(range(total)) if slides is None else [int(i) for i in slides]
            if not wanted:
                raise ValueError("slides is empty")
            for i in wanted:
                _slide(deck, i)
            count = int(pres.Slides.Count)
            at = count if position is None else int(position)
            if not 0 <= at <= count:
                raise ValueError(f"position {position} is out of range; use 0 to {count}")
            designs: dict[str, Any] = {}
            for n, i in enumerate(wanted):
                pres.Slides.InsertFromFile(str(path), at + n, i + 1, i + 1)
                if keep_design:
                    _take_design(pres, deck.Slides(i + 1), pres.Slides(at + n + 1), designs)
            out: dict[str, Any] = {
                "inserted": [{"slide_index": at + n, "from": i, "title": _title(pres.Slides(at + n + 1))} for n, i in enumerate(wanted)],
                "slide_count": int(pres.Slides.Count),
            }
            size = lambda p: (round(float(p.PageSetup.SlideWidth)), round(float(p.PageSetup.SlideHeight)))  # noqa: E731
            if size(deck) != size(pres):
                out["warning"] = f"The source slides are {size(deck)} pt and these are {size(pres)} pt; check the layout with ppt_screenshot."
            return out
        finally:
            deck.Saved = MSO_TRUE
            deck.Close()


def _take_design(pres: Any, original: Any, slide: Any, designs: dict[str, Any]) -> None:
    key = str(original.Design.Name)
    if key not in designs:
        designs[key] = pres.Designs.Clone(original.Design)
    slide.CustomLayout = designs[key].SlideMaster.CustomLayouts(int(original.CustomLayout.Index))


def ppt_import_slides(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_import_slides_sync, timeout=180.0, **kwargs)


SCHEMAS = [
    tool(
        "ppt_import_slides",
        "Copy slides from another presentation into this one, or list what it holds. The slides take this deck's design unless keep_design is set. "
        "The source is not changed.",
        {
            "source": {"type": "string", "description": "Name of an open presentation, or a file path"},
            "action": {"type": "string", "enum": ["list", "insert"], "default": "list"},
            "slides": {"type": "array", "items": {"type": "integer"}, "description": "0-based, in the order wanted; default all"},
            "position": {"type": "integer", "description": "0-based index of the first new slide; default at the end"},
            "keep_design": {"type": "boolean", "default": False},
            "pres_name": {"type": "string"},
        },
        ["source"],
    )
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {"ppt_import_slides": ppt_import_slides}
READ_ONLY: set[str] = set()
