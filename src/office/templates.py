"""The user's own Word and PowerPoint templates: new files from one, or its look on a file that exists."""

from __future__ import annotations

import os
from collections import Counter
from pathlib import Path
from typing import Any, Callable

from .. import config
from ..com_worker import run_com
from .common import get_or_launch_app
from .powerpoint import MSO_FALSE, MSO_TRUE, _get_ppt_and_pres
from .schema import tool
from .word import _begin_undo, _end_undo, _get_word_and_doc

# No macro formats: a template is opened without the user looking at it.
EXTENSIONS = {"word": (".dotx", ".docx"), "powerpoint": (".potx", ".pptx")}
_PAGE = (
    "PageWidth", "PageHeight", "TopMargin", "BottomMargin", "LeftMargin", "RightMargin",
    "Gutter", "HeaderDistance", "FooterDistance",
)
_FONT = ("NameAscii", "NameOther", "NameFarEast", "Size", "Color")
_KINDS = (1, 2, 3)  # primary, first page and even page headers and footers
WD_WITHIN_TABLE = 12


def listing(host: str | None = None) -> list[dict[str, Any]]:
    hosts = [host] if host else list(EXTENSIONS)
    files = sorted(config.TEMPLATES_DIR.iterdir()) if config.TEMPLATES_DIR.is_dir() else []
    return [
        {"name": p.name, "app": h, "size": p.stat().st_size}
        for h in hosts
        for p in files
        if p.suffix.lower() in EXTENSIONS.get(h, ()) and not p.name.startswith("~$")
    ]


def path_of(name: str) -> Path:
    """A file directly in the templates folder."""
    path = (config.TEMPLATES_DIR / name).resolve()
    if not name or path.parent != config.TEMPLATES_DIR.resolve():
        raise ValueError("範本名稱不正確")
    return path


def find(name: str, host: str) -> str:
    """Full path of a saved template, or of a file in uploads/ or workspace/."""
    name = str(name or "").strip().replace("\\", "/").removeprefix("templates/")
    saved = {t["name"].lower(): t["name"] for t in listing(host)}
    stems = {Path(n).stem: n for n in saved}
    key = name.lower()
    if key in saved or key in stems:
        return str(path_of(saved.get(key) or saved[stems[key]]))
    try:
        path = config.safe_resolve_path(name, must_exist=True)
    except (ValueError, FileNotFoundError):
        have = ", ".join(saved.values()) or "none; the user can add them in the Files tab"
        raise FileNotFoundError(f"Template not found: {name!r}. Saved templates: {have}") from None
    if path.suffix.lower() not in EXTENSIONS[host]:
        raise ValueError(f"A template must be one of {', '.join(EXTENSIONS[host])}: {name}")
    return os.path.abspath(path)


# --- Word ----------------------------------------------------------------------------------------------------


def _copy_page_setup(doc: Any, source: Any) -> dict[str, Any]:
    kept = []
    for i in range(1, int(doc.Sections.Count) + 1):
        page = doc.Sections(i).PageSetup
        if int(page.Orientation) != int(source.Orientation):
            kept.append(i - 1)  # a landscape page for a wide table should stay landscape
            continue
        for name in _PAGE:
            setattr(page, name, getattr(source, name))
    return {"sections_changed": int(doc.Sections.Count) - len(kept), "kept_other_orientation": kept}


def _copy_headers(doc: Any, tpl: Any) -> None:
    source = tpl.Sections(1)
    for i in range(1, int(doc.Sections.Count) + 1):
        section = doc.Sections(i)
        section.PageSetup.DifferentFirstPageHeaderFooter = source.PageSetup.DifferentFirstPageHeaderFooter
        section.PageSetup.OddAndEvenPagesHeaderFooter = source.PageSetup.OddAndEvenPagesHeaderFooter
        for parts in ("Headers", "Footers"):
            for kind in _KINDS:
                part = getattr(section, parts)(kind)
                if i > 1:
                    part.LinkToPrevious = True
                    continue
                for k in range(int(part.Shapes.Count), 0, -1):  # one list for all headers and footers
                    if int(part.Shapes(k).Anchor.StoryType) == int(part.Range.StoryType):
                        part.Shapes(k).Delete()
                part.Range.FormattedText = getattr(source, parts)(kind).Range.FormattedText
                last = part.Range.Paragraphs(part.Range.Paragraphs.Count)
                if part.Range.Paragraphs.Count > 1 and not str(last.Range.Text or "").strip():
                    last.Range.Delete()  # copying leaves one empty paragraph behind
                    last = part.Range.Paragraphs(part.Range.Paragraphs.Count)
                    if not str(last.Range.Text or "").strip() and part.Range.Paragraphs.Count > 1:
                        part.Range.Characters(part.Range.Characters.Count - 1).Delete()


def _follow_styles(doc: Any) -> int:
    """Drop fonts, sizes, colours and indents set by hand. Bold, italics, alignment and lists stay."""
    fonts: dict[str, dict[str, Any]] = {}
    changed = 0
    for para in doc.Paragraphs:
        rng = para.Range
        style = para.Style
        name = str(style.NameLocal)
        if name not in fonts:
            fonts[name] = {k: getattr(style.Font, k) for k in _FONT}
        in_table = bool(rng.Information(WD_WITHIN_TABLE))
        touched = False
        for key, value in fonts[name].items():
            if in_table and key not in ("NameAscii", "NameOther", "NameFarEast"):
                continue  # tables often use a smaller size or coloured headings on purpose
            if getattr(rng.Font, key) != value:
                setattr(rng.Font, key, value)
                touched = True
        if not in_table and int(rng.ListFormat.ListType) == 0:
            align, before = int(para.Alignment), (para.LeftIndent, para.FirstLineIndent, para.SpaceBefore, para.SpaceAfter, para.LineSpacing)
            para.Format.Reset()
            if int(para.Alignment) != align:
                para.Alignment = align
            touched = touched or before != (para.LeftIndent, para.FirstLineIndent, para.SpaceBefore, para.SpaceAfter, para.LineSpacing)
        changed += touched
    return changed


def _differs_from_style(doc: Any, limit: int = 300) -> int:
    count = 0
    for i, para in enumerate(doc.Paragraphs):
        if i >= limit:
            break
        font, own = para.Range.Font, para.Style.Font
        count += any(getattr(font, k) != getattr(own, k) for k in ("NameFarEast", "NameAscii", "Size"))
    return count


def _word_apply_template_sync(
    path: str, page_setup: bool, header_footer: bool, clear_manual_format: bool, doc_name: str | None
) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    # By position: pywin32 shifts named arguments when earlier ones are left out. Read-only, not in the
    # recent files, UTF-8 (only used for text files), no window.
    tpl = app.Documents.Open(path, False, True, False, "", "", False, "", "", 0, 65001, False)
    undo = None
    try:
        if str(tpl.FullName).lower() == str(doc.FullName).lower():
            raise ValueError("The template and the document are the same file")
        undo = _begin_undo(app, "Apply Template")
        doc.CopyStylesFromTemplate(path)
        doc.ApplyDocumentTheme(path)
        result: dict[str, Any] = {"document": str(doc.Name), "template": Path(path).name, "styles_copied": True}
        if page_setup:
            result["page_setup"] = _copy_page_setup(doc, tpl.Sections(1).PageSetup)
        if header_footer:
            _copy_headers(doc, tpl)
            result["header_footer_copied"] = True
        if clear_manual_format:
            result["paragraphs_changed_to_style"] = _follow_styles(doc)
        elif manual := _differs_from_style(doc):
            result["note"] = (
                f"{manual} paragraphs have a font or size set by hand, so they do not show the template's look. "
                "Call again with clear_manual_format=true if the user wants the whole document to follow it."
            )
        used = Counter(str(p.Style.NameLocal) for p in doc.Paragraphs)
        result["styles_in_document"] = dict(used.most_common(12))
        result["styles_in_template_text"] = sorted({str(p.Style.NameLocal) for p in tpl.Paragraphs})[:20]
        return result
    finally:
        _end_undo(undo)
        tpl.Close(False)


# --- PowerPoint ------------------------------------------------------------------------------------------------


def _ppt_apply_template_sync(path: str, pres_name: str | None) -> dict[str, Any]:
    app, pres = _get_ppt_and_pres(pres_name)
    if str(pres.FullName).lower() == path.lower():
        raise ValueError("The template and the presentation are the same file")
    size = (round(float(pres.PageSetup.SlideWidth)), round(float(pres.PageSetup.SlideHeight)))
    pres.ApplyTemplate(path)
    after = (round(float(pres.PageSetup.SlideWidth)), round(float(pres.PageSetup.SlideHeight)))
    source = app.Presentations.Open(path, MSO_TRUE, MSO_TRUE, MSO_FALSE)  # read-only, untitled, no window
    try:
        template_size = (round(float(source.PageSetup.SlideWidth)), round(float(source.PageSetup.SlideHeight)))
    finally:
        source.Saved = MSO_TRUE
        source.Close()
    result: dict[str, Any] = {
        "presentation": str(pres.Name),
        "template": Path(path).name,
        "design": str(pres.SlideMaster.Name),
        "slide_layouts": [
            {"slide_index": i - 1, "layout": str(pres.Slides(i).CustomLayout.Name)}
            for i in range(1, min(int(pres.Slides.Count), 60) + 1)
        ],
        "next": "Run ppt_verify_slides and ppt_screenshot: text may no longer fit the new layouts.",
    }
    if after != size:
        result["slide_size_changed"] = {"from": size, "to": after}
    if template_size != after:
        result["note"] = f"The slides are {after[0]}x{after[1]} but the template is made for {template_size[0]}x{template_size[1]}."
    return result


def _new_file_sync(host: str, path: str, with_window: bool) -> dict[str, Any]:
    if host == "word":
        app, launched = get_or_launch_app("Word.Application")
        doc = app.Documents.Add(Template=path)
        app.Visible = True
        app.Activate()
        return {
            "name": str(doc.Name), "path": "", "launched_new_app": launched, "from_template": Path(path).name,
            "paragraph_count": int(doc.Paragraphs.Count),
        }
    app, launched = get_or_launch_app("PowerPoint.Application")
    pres = app.Presentations.Open(path, MSO_FALSE, MSO_TRUE, MSO_TRUE if with_window else MSO_FALSE)
    return {
        "name": str(pres.Name), "path": "", "launched_new_app": launched, "from_template": Path(path).name,
        "slide_count": int(pres.Slides.Count),
    }


def new_file(host: str, template: str, with_window: bool = True) -> dict[str, Any]:
    """An unsaved file that starts as a copy of the template; the template itself is not opened."""
    return run_com(_new_file_sync, host, find(template, host), with_window)


def word_apply_template(
    template: str,
    page_setup: bool = True,
    header_footer: bool = False,
    clear_manual_format: bool = False,
    doc_name: str | None = None,
) -> dict[str, Any]:
    path = find(template, "word")
    return run_com(_word_apply_template_sync, path, page_setup, header_footer, clear_manual_format, doc_name, timeout=300.0)


def ppt_apply_template(template: str, pres_name: str | None = None) -> dict[str, Any]:
    return run_com(_ppt_apply_template_sync, find(template, "powerpoint"), pres_name, timeout=300.0)


SCHEMAS = [
    tool(
        "word_apply_template",
        "Give the open document a saved template's styles, theme and page size and margins. The text stays.",
        {
            "template": {"type": "string", "description": "Template file name"},
            "page_setup": {"type": "boolean", "default": True},
            "header_footer": {"type": "boolean", "default": False, "description": "Replace headers and footers with the template's"},
            "clear_manual_format": {
                "type": "boolean",
                "default": False,
                "description": "Also make text with a hand-set font, size or indent follow its style",
            },
            "doc_name": {"type": "string"},
        },
        ["template"],
    ),
    tool(
        "ppt_apply_template",
        "Give the open presentation a saved template's design: master, layouts, colours and fonts. The content stays.",
        {"template": {"type": "string", "description": "Template file name"}, "pres_name": {"type": "string"}},
        ["template"],
    ),
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {
    "word_apply_template": word_apply_template,
    "ppt_apply_template": ppt_apply_template,
}
READ_ONLY: set[str] = set()
