"""PowerPoint templates, slides built on them, shape styling, connectors, arranging and diagrams."""

from __future__ import annotations

import math
import os
import re
from typing import Any, Callable

from ..com_worker import run_com
from ..config import safe_resolve_path
from .common import bgr_to_hex, hex_to_bgr
from .powerpoint import (
    MSO_FALSE,
    MSO_GROUP,
    MSO_TRUE,
    PP_ALIGN,
    XL_CHART_TYPES,
    _find_shape,
    _get_ppt_and_pres,
    _iter_shapes_recursive,
    _set_notes,
)
from .schema import tool

MSO_PLACEHOLDER = 14

# ThemeColorScheme.Colors(i) order
THEME_SLOTS = (
    "dark1", "light1", "dark2", "light2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hyperlink", "followed_hyperlink",
)
# MsoThemeColorIndex. text/background follow the master's colour map; dark/light are the raw slots.
THEME_ROLES = {
    "dark1": 1, "light1": 2, "dark2": 3, "light2": 4, "accent1": 5, "accent2": 6, "accent3": 7, "accent4": 8,
    "accent5": 9, "accent6": 10, "hyperlink": 11, "followed_hyperlink": 12, "text1": 13, "background1": 14,
    "text2": 15, "background2": 16,
}
ROLE_NAMES = {v: k for k, v in THEME_ROLES.items()}

PLACEHOLDER_TYPES = {
    1: "title", 2: "body", 3: "title", 4: "subtitle", 5: "vertical_title", 6: "vertical_body", 7: "content",
    8: "chart", 9: "picture", 10: "media", 11: "smartart", 12: "table", 13: "slide_number", 14: "header",
    15: "footer", 16: "date", 17: "vertical_content", 18: "picture",
}
FOOTER_TYPES = {13, 14, 15, 16}
TITLE_TYPES = {1, 3, 5}
PICTURE_ONLY = {9, 18}
# What a requested type may land on, best match first.
TYPE_MATCHES = {
    "title": ({1, 3, 5},),
    "subtitle": ({4},),
    "body": ({2, 6}, {7, 17}),
    "content": ({7, 17}, {2, 6}),
    "picture": ({9, 18}, {7}),
    "table": ({12}, {7}),
    "chart": ({8}, {7}),
}

DASHES = {"solid": 1, "square_dot": 2, "dot": 3, "dash": 4, "dash_dot": 5, "long_dash": 7}
SHAPES = {
    "rectangle": 1, "rounded_rectangle": 5, "oval": 9, "diamond": 4, "triangle": 7, "hexagon": 10,
    "parallelogram": 2, "right_arrow": 33, "left_arrow": 34, "chevron": 52, "pentagon": 51, "cloud": 179,
}
CONNECTORS = {"straight": 1, "elbow": 2, "curved": 3}
SIDES = {"top": (0, -1), "bottom": (0, 1), "left": (-1, 0), "right": (1, 0)}
ELEMENT_TYPES = ("textbox", "shape", "table", "chart", "image", "diagram")
DIAGRAMS = ("process", "vertical_process", "cycle", "hierarchy", "matrix", "timeline")

Color = tuple[str, int, float]  # ("theme", role index, brightness) or ("rgb", bgr, 0)


# --- Helpers ---------------------------------------------------------------------------------------------


def _slide(pres: Any, index: Any) -> Any:
    total = int(pres.Slides.Count)
    if isinstance(index, bool) or not isinstance(index, (int, float)) or not 0 <= int(index) < total:
        raise ValueError(f"slide_index {index} is out of range; the presentation has {total} slides (0-based)")
    return pres.Slides(int(index) + 1)


def _num(value: Any, label: str, low: float | None = None, high: float | None = None) -> float:
    if isinstance(value, bool):
        raise ValueError(f"{label} must be a number")
    try:
        out = float(value)
    except (TypeError, ValueError):
        raise ValueError(f"{label} must be a number, got {value!r}") from None
    if not math.isfinite(out) or (low is not None and out < low) or (high is not None and out > high):
        raise ValueError(f"{label}={value} is out of range")
    return out


def _choice(value: Any, options: Any, label: str) -> str:
    key = str(value).strip().lower()
    if key not in options:
        raise ValueError(f"{label} must be one of: {', '.join(options)}; got {value!r}")
    return key


def _parse_color(value: Any) -> Color:
    text = str(value).strip().lower()
    m = re.fullmatch(r"([a-z_]+[1-6]?)\s*(?:([+-])\s*(\d{1,3})%?)?", text)
    if m and m.group(1) in THEME_ROLES:
        shade = min(100, int(m.group(3) or 0)) / 100
        return ("theme", THEME_ROLES[m.group(1)], -shade if m.group(2) == "-" else shade)
    try:
        return ("rgb", hex_to_bgr(text), 0.0)
    except ValueError:
        raise ValueError(
            f"Invalid colour {value!r}. Use hex like #2563EB or a theme role: {', '.join(THEME_ROLES)} "
            "(accent1+40 is 40% lighter, accent1-25 is 25% darker)"
        ) from None


def _set_color(color_format: Any, color: Color) -> None:
    kind, value, shade = color
    if kind == "theme":
        color_format.ObjectThemeColor = value
        color_format.Brightness = shade
    else:
        color_format.RGB = value


def _shaded(color: Color, amount: float) -> Color:
    """Lighter (amount > 0) or darker version of a colour; theme colours stay linked."""
    kind, value, shade = color
    if kind == "theme":
        return (kind, value, max(-0.9, min(0.9, shade + amount)))
    parts = [(value >> s) & 0xFF for s in (0, 8, 16)]
    parts = [round(c + (255 - c) * amount) if amount > 0 else round(c * (1 + amount)) for c in parts]
    return (kind, parts[0] | parts[1] << 8 | parts[2] << 16, 0.0)


def _describe_color(color_format: Any) -> str:
    role = ROLE_NAMES.get(int(color_format.ObjectThemeColor))
    if not role:
        return bgr_to_hex(int(color_format.RGB))
    shade = round(float(color_format.Brightness) * 100)
    return f"{role}{shade:+d}" if shade else role


def _luminance(bgr: int) -> float:
    def linear(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    r, g, b = (linear(((bgr >> s) & 0xFF) / 255) for s in (0, 8, 16))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _set_fill(sh: Any, color: Color | None) -> None:
    if color is None:
        sh.Fill.Visible = MSO_FALSE
        return
    sh.Fill.Visible = MSO_TRUE
    sh.Fill.Solid()
    _set_color(sh.Fill.ForeColor, color)


def _readable_text(slide: Any, sh: Any) -> Color:
    """The theme's light or dark colour, whichever reads better on this shape's fill."""
    scheme = slide.ThemeColorScheme
    fill = _luminance(int(sh.Fill.ForeColor.RGB))

    def contrast(slot: int) -> float:
        other = _luminance(int(scheme.Colors(slot).RGB))
        return (max(fill, other) + 0.05) / (min(fill, other) + 0.05)

    light, dark = contrast(2), contrast(1)
    return ("theme", 2 if light >= 3.5 or light >= dark else 1, 0.0)


def _index_of(slide: Any, sh: Any) -> int:
    shape_id = int(sh.Id)
    for i in range(1, int(slide.Shapes.Count) + 1):
        if int(slide.Shapes(i).Id) == shape_id:
            return i - 1
    return -1


def _get_shape(slide: Any, ref: Any) -> Any:
    """Shape by name, 0-based index, or a path such as '2.0' into a group."""
    if isinstance(ref, float) and ref.is_integer():
        ref = int(ref)
    text = str(ref).strip()
    if not isinstance(ref, int):
        matches = [sh for _p, sh in _iter_shapes_recursive(slide.Shapes) if str(sh.Name).lower() == text.lower()]
        if len(matches) > 1:
            raise ValueError(f"{len(matches)} shapes are named {text!r}; use the index or shape_path instead")
        if matches:
            return matches[0]
    if re.fullmatch(r"\d+(\.\d+)*", text):
        try:
            return _find_shape(slide, shape_path=text)
        except Exception:
            pass
    names = [str(slide.Shapes(i).Name) for i in range(1, int(slide.Shapes.Count) + 1)]
    raise ValueError(f"Shape {ref!r} not found on this slide. Shapes: {', '.join(names) or 'none'}")


def _get_shapes(slide: Any, refs: Any) -> list[Any]:
    if not isinstance(refs, list):
        refs = [refs]
    if not refs:
        raise ValueError("shapes must not be empty")
    found = [_get_shape(slide, r) for r in refs]
    if len({int(s.Id) for s in found}) != len(found):
        raise ValueError("The same shape is listed twice")
    return found


def _resolve_image(path: Any) -> str:
    return os.path.abspath(str(safe_resolve_path(str(path), must_exist=True)))


def _paragraphs(spec: dict[str, Any]) -> list[tuple[str, int]] | None:
    """[(text, level)] from a spec's `paragraphs` or `text`; None when it has neither."""
    raw = spec.get("paragraphs")
    if raw is None:
        raw = spec.get("text")
        if raw is None:
            return None
        raw = re.split(r"\r\n|\r|\n", str(raw))
    if not isinstance(raw, list):
        raise ValueError("paragraphs must be a list of strings or {text, level}")
    out = []
    for p in raw:
        text, level = (p.get("text", ""), p.get("level", 1)) if isinstance(p, dict) else (p, 1)
        out.append((re.sub(r"[\r\n]+", "\v", str(text)), int(_num(level, "level", 1, 5))))
    return out


def _write_paragraphs(sh: Any, paragraphs: list[tuple[str, int]]) -> None:
    text_range = sh.TextFrame.TextRange
    text_range.Text = "\r".join(t for t, _ in paragraphs)
    for i, (text, level) in enumerate(paragraphs, 1):
        if level > 1 and text:
            text_range.Paragraphs(i).IndentLevel = level


def _overflow(sh: Any) -> str | None:
    frame = sh.TextFrame
    if not frame.HasText:
        return None
    vertical = int(frame.Orientation) != 1
    needed = float(frame.TextRange.BoundWidth if vertical else frame.TextRange.BoundHeight)
    room = float(sh.Width) - frame.MarginLeft - frame.MarginRight if vertical else (
        float(sh.Height) - frame.MarginTop - frame.MarginBottom
    )
    if needed <= room + 2:
        return None
    return f"Text in '{sh.Name}' needs {needed:.0f}pt but has {room:.0f}pt; shorten it or split the slide"


# --- Template --------------------------------------------------------------------------------------------


def _layouts(pres: Any) -> list[Any]:
    """Every layout of every master. The first master's come first, so indices match ppt_manage_slides."""
    out = []
    for d in range(1, int(pres.Designs.Count) + 1):
        layouts = pres.Designs(d).SlideMaster.CustomLayouts
        out += [layouts(i) for i in range(1, int(layouts.Count) + 1)]
    return out


def _layout_key(layout: Any) -> tuple[int, int]:
    return int(layout.Design.Index), int(layout.Index)


def _fillable(shapes: Any) -> list[tuple[int, Any]]:
    """(type, shape) of the placeholders on a layout or slide that hold content, in order."""
    out = []
    for i in range(1, int(shapes.Placeholders.Count) + 1):
        ph = shapes.Placeholders(i)
        kind = int(ph.PlaceholderFormat.Type)
        if kind not in FOOTER_TYPES:
            out.append((kind, ph))
    return out


def _box(sh: Any) -> list[float]:
    return [round(float(v), 1) for v in (sh.Left, sh.Top, sh.Width, sh.Height)]


def _ppt_read_template_sync(pres_name: str | None = None) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    theme = pres.SlideMaster.Theme
    fonts = theme.ThemeFontScheme

    def font_pair(font: Any) -> dict[str, str]:
        return {"latin": str(font(1).Name or ""), "east_asian": str(font(3).Name or "") or "(system default)"}

    # MsoFontLanguageIndex: 1 Latin, 2 complex script, 3 East Asian
    layouts = _layouts(pres)
    keys = [_layout_key(layout) for layout in layouts]
    used: dict[int, list[int]] = {}
    for i in range(1, int(pres.Slides.Count) + 1):
        used.setdefault(keys.index(_layout_key(pres.Slides(i).CustomLayout)), []).append(i - 1)

    out = []
    for index, layout in enumerate(layouts):
        item: dict[str, Any] = {"index": index, "name": str(layout.Name)}
        if int(pres.Designs.Count) > 1:
            item["master"] = str(layout.Design.Name)
        item["placeholders"] = [
            {
                "index": n,
                "type": PLACEHOLDER_TYPES.get(kind, "other"),
                "box": _box(ph),
                "font_size": round(float(ph.TextFrame.TextRange.Paragraphs(1).Font.Size), 1),
            }
            for n, (kind, ph) in enumerate(_fillable(layout.Shapes))
        ]
        if index in used:
            item["used_by_slides"] = used[index]
        out.append(item)
    return {
        "name": str(pres.Name),
        "slide_size": [round(float(pres.PageSetup.SlideWidth), 1), round(float(pres.PageSetup.SlideHeight), 1)],
        "colors": {
            role: bgr_to_hex(int(theme.ThemeColorScheme.Colors(i).RGB)) for i, role in enumerate(THEME_SLOTS, 1)
        },
        "fonts": {"headings": font_pair(fonts.MajorFont), "body": font_pair(fonts.MinorFont)},
        "box_format": "[left, top, width, height]",
        "layouts": out,
    }


# --- Adding slides ---------------------------------------------------------------------------------------


def _find_layout(layouts: list[Any], names: list[str], wanted: Any) -> int:
    listing = ", ".join(f"{i}: {n}" for i, n in enumerate(names))
    if isinstance(wanted, str):
        key = wanted.strip().lower()
        exact = [i for i, n in enumerate(names) if n.lower() == key]
        partial = exact or [i for i, n in enumerate(names) if key and key in n.lower()]
        if exact or len(partial) == 1:
            return partial[0]
        if key.isdigit():
            wanted = int(key)
    if isinstance(wanted, (int, float)) and not isinstance(wanted, bool) and 0 <= int(wanted) < len(layouts):
        return int(wanted)
    raise ValueError(f"Layout {wanted!r} not found or ambiguous. Layouts: {listing}")


def _table_data(data: Any) -> list[list[str]]:
    if not isinstance(data, list) or not data or not all(isinstance(r, list) and r for r in data):
        raise ValueError("A table needs `data`: a list of rows, each a non-empty list of cells")
    cols = max(len(r) for r in data)
    return [["" if v is None else str(v) for v in r] + [""] * (cols - len(r)) for r in data]


def _chart_spec(raw: dict[str, Any]) -> dict[str, Any]:
    kind = _choice(raw.get("chart_type", "column"), XL_CHART_TYPES, "chart_type")
    categories, series = raw.get("categories"), raw.get("series")
    if not isinstance(categories, list) or not categories or not isinstance(series, list) or not series:
        raise ValueError("A chart needs non-empty `categories` and `series`")
    clean = []
    for s in series:
        values = s.get("values") if isinstance(s, dict) else None
        if not isinstance(values, list) or len(values) != len(categories):
            raise ValueError("Each chart series needs a `values` list as long as `categories`")
        clean.append(
            (str(s.get("name", f"Series {len(clean) + 1}")), [None if v is None else _num(v, "value") for v in values])
        )
    return {"type": kind, "categories": categories, "series": clean, "title": raw.get("text")}


def _check_placeholder(raw: Any, kinds: list[int], taken: set[int]) -> dict[str, Any]:
    if not isinstance(raw, dict):
        raise ValueError("Each placeholder must be an object with index or type")
    available = ", ".join(f"{i}: {PLACEHOLDER_TYPES.get(k, 'other')}" for i, k in enumerate(kinds)) or "none"
    if raw.get("index") is not None:
        index = int(_num(raw["index"], "placeholder index"))
        if not 0 <= index < len(kinds):
            raise ValueError(f"placeholder index {index} does not exist in this layout ({available})")
        if index in taken:
            raise ValueError(f"placeholder {index} is filled twice")
    elif raw.get("type"):
        kind = _choice(raw["type"], TYPE_MATCHES, "placeholder type")
        free = [i for group in TYPE_MATCHES[kind] for i, k in enumerate(kinds) if k in group and i not in taken]
        if not free:
            raise ValueError(f"This layout has no free {kind} placeholder ({available})")
        index = free[0]
    else:
        raise ValueError("Each placeholder needs an index or a type")
    taken.add(index)

    out: dict[str, Any] = {"index": index}
    given = [k for k in ("image", "data", "categories") if raw.get(k) is not None]
    paragraphs = _paragraphs(raw) if "categories" not in given else None
    if len(given) + (paragraphs is not None) != 1:
        raise ValueError(f"placeholder {index} needs exactly one of: text, paragraphs, image, data (table), categories (chart)")
    if paragraphs is not None:
        if kinds[index] in PICTURE_ONLY:
            raise ValueError(f"placeholder {index} takes a picture, not text")
        out["paragraphs"] = paragraphs
        return out
    allowed = {"image": {7, 9, 18}, "data": {7, 12}, "categories": {7, 8}}[given[0]]
    if kinds[index] not in allowed:
        raise ValueError(f"placeholder {index} is a {PLACEHOLDER_TYPES.get(kinds[index])} placeholder and cannot hold {given[0]}")
    if given[0] == "image":
        out["image"] = _resolve_image(raw["image"])
        out["alt_text"] = raw.get("alt_text")
    elif given[0] == "data":
        out["data"] = _table_data(raw["data"])
    else:
        out["chart"] = _chart_spec(raw)
    return out


def _check_element(raw: Any, width: float, height: float) -> dict[str, Any]:
    if not isinstance(raw, dict):
        raise ValueError("Each element must be an object")
    kind = _choice(raw.get("type"), ELEMENT_TYPES, "element type")
    if kind == "diagram":
        return {"type": kind, "diagram": _check_diagram(raw.get("diagram"), raw, width, height)}
    box = [_num(raw.get(k), f"element {k}", 0 if k in ("left", "top") else 1) for k in ("left", "top", "width", "height")]
    if box[0] + box[2] > width + 0.5 or box[1] + box[3] > height + 0.5:
        raise ValueError(f"The {kind} element at {box} reaches outside the {width:g} x {height:g} slide")
    out: dict[str, Any] = {"type": kind, "box": box, "alt_text": raw.get("alt_text")}
    if kind == "image":
        out["image"] = _resolve_image(raw.get("image") or "")
        return out
    if kind == "chart":
        out["chart"] = _chart_spec(raw)
        return out
    if raw.get("font_size") is not None:
        out["font_size"] = _num(raw["font_size"], "font_size", 1, 400)
    if kind == "table":
        out["data"] = _table_data(raw.get("data"))
        return out
    out["paragraphs"] = _paragraphs(raw)
    if kind == "textbox" and out["paragraphs"] is None:
        raise ValueError("A textbox element needs text or paragraphs")
    if kind == "shape":
        out["shape"] = SHAPES[_choice(raw.get("shape", "rectangle"), SHAPES, "shape")]
    if raw.get("fill") is not None:
        out["fill"] = _parse_color(raw["fill"])
    if raw.get("text_color") is not None:
        out["text_color"] = _parse_color(raw["text_color"])
    if raw.get("alignment") is not None:
        out["alignment"] = PP_ALIGN[_choice(raw["alignment"], PP_ALIGN, "alignment")]
    out["bold"] = raw.get("bold")
    return out


def _fill_table(sh: Any, data: list[list[str]], font_size: float | None) -> None:
    for r, row in enumerate(data, 1):
        for c, value in enumerate(row, 1):
            text_range = sh.Table.Cell(r, c).Shape.TextFrame.TextRange
            text_range.Text = value
            if font_size:
                text_range.Font.Size = font_size


def _add_chart(slide: Any, spec: dict[str, Any], box: list[float]) -> Any:
    sh = slide.Shapes.AddChart2(-1, XL_CHART_TYPES[spec["type"]], *box)
    chart = sh.Chart
    # A new chart's workbook is already loaded. ChartData.Activate would open a visible Excel window.
    book = chart.ChartData.Workbook
    try:
        sheet = book.Worksheets(1)
        rows = [("", *(name for name, _ in spec["series"]))]
        rows += [(c, *(values[i] for _, values in spec["series"])) for i, c in enumerate(spec["categories"])]
        try:
            sheet.ListObjects(1).Resize(sheet.Range(sheet.Cells(1, 1), sheet.Cells(len(rows), len(rows[0]))))
        except Exception:
            pass
        sheet.Cells.ClearContents()
        target = sheet.Range(sheet.Cells(1, 1), sheet.Cells(len(rows), len(rows[0])))
        target.Value = rows
        chart.SetSourceData(f"='{sheet.Name}'!{target.Address}", 2)  # series in columns
    finally:
        book.Close()
    chart.HasTitle = bool(spec["title"])
    if spec["title"]:
        chart.ChartTitle.Text = str(spec["title"])
    chart.HasLegend = len(spec["series"]) > 1 or spec["type"] == "pie"
    return sh


def _add_blocked(slide: Any, target: Any | None, add: Callable[[], Any], image: str | None = None) -> Any:
    """Run `add` so that its object lands in `target`, or in no placeholder at all.

    PowerPoint puts every inserted picture, table or chart into the first empty placeholder that accepts it,
    so the ones before the target are occupied while the object is added.
    """
    texts, pictures = [], []
    for kind, ph in _fillable(slide.Shapes):
        if target is not None and int(ph.Id) == int(target.Id):
            break
        if int(ph.PlaceholderFormat.ContainedType) != 1 or (ph.HasTextFrame and ph.TextFrame.HasText):
            continue
        if kind not in PICTURE_ONLY:
            ph.TextFrame.TextRange.Text = "x"
            texts.append(ph)
        elif image:
            pictures.append(slide.Shapes.AddPicture(image, MSO_FALSE, MSO_TRUE, 0, 0))
    try:
        return add()
    finally:
        for ph in texts:
            ph.TextFrame.TextRange.Text = ""
        for pic in pictures:
            pic.Delete()  # leaves the empty placeholder behind


def _put_object(slide: Any, spec: dict[str, Any], box: list[float], target: Any | None) -> Any:
    if "image" in spec:
        def add() -> Any:
            if target is not None:
                return slide.Shapes.AddPicture(spec["image"], MSO_FALSE, MSO_TRUE, 0, 0)
            return slide.Shapes.AddPicture(spec["image"], MSO_FALSE, MSO_TRUE, *box)
    elif "data" in spec:
        def add() -> Any:
            rows = len(spec["data"])
            height = box[3] if target is None else min(box[3], rows * 32)
            return slide.Shapes.AddTable(rows, len(spec["data"][0]), box[0], box[1], box[2], height)
    else:
        def add() -> Any:
            return _add_chart(slide, spec["chart"], box)

    sh = _add_blocked(slide, target, add, spec.get("image"))
    if target is not None and int(sh.Type) != MSO_PLACEHOLDER:
        raise RuntimeError(f"PowerPoint did not put the object into placeholder '{target.Name}'")
    if "data" in spec:
        _fill_table(sh, spec["data"], spec.get("font_size") or 16)
    if spec.get("alt_text"):
        sh.AlternativeText = str(spec["alt_text"])
    return sh


def _put_element(pres: Any, slide: Any, spec: dict[str, Any]) -> tuple[Any, str | None]:
    if spec["type"] == "diagram":
        return _build_diagram(pres, slide, spec["diagram"])["shape"], None
    if spec["type"] in ("image", "table", "chart"):
        sh = _put_object(slide, spec, spec["box"], None)
        bottom = float(sh.Top) + float(sh.Height)
        if bottom > float(pres.PageSetup.SlideHeight) + 1:
            return sh, f"The {spec['type']} '{sh.Name}' grew past the bottom of the slide"
        return sh, None
    if spec["type"] == "textbox":
        sh = slide.Shapes.AddTextbox(1, *spec["box"])
        sh.TextFrame.WordWrap = MSO_TRUE
        sh.TextFrame.AutoSize = 0
        sh.Height = spec["box"][3]
    else:
        sh = slide.Shapes.AddShape(spec["shape"], *spec["box"])
    if "fill" in spec:
        _set_fill(sh, spec["fill"])
    if spec["paragraphs"] is not None:
        _write_paragraphs(sh, spec["paragraphs"])
        text_range = sh.TextFrame.TextRange
        if spec.get("font_size"):
            text_range.Font.Size = spec["font_size"]
        if spec["bold"] is not None:
            text_range.Font.Bold = MSO_TRUE if spec["bold"] else MSO_FALSE
        if "alignment" in spec:
            text_range.ParagraphFormat.Alignment = spec["alignment"]
        if "text_color" in spec:
            _set_color(text_range.Font.Color, spec["text_color"])
        elif spec["type"] == "shape" or "fill" in spec:
            _set_color(text_range.Font.Color, _readable_text(slide, sh))
    if spec["alt_text"]:
        sh.AlternativeText = str(spec["alt_text"])
    return sh, _overflow(sh)


def _footer_state(pres: Any, position: int) -> dict[str, Any]:
    """Which footer items the nearest existing content slide shows, so new slides match the deck."""
    for i in range(min(position, int(pres.Slides.Count)), 0, -1):
        slide = pres.Slides(i)
        if any(kind in (3, 4) for kind, _ in _fillable(slide.Shapes)):
            continue  # title slides usually hide them
        state: dict[str, Any] = {}
        for name in ("SlideNumber", "Footer", "DateAndTime"):
            try:
                item = getattr(slide.HeadersFooters, name)
                if item.Visible:
                    state[name] = str(item.Text) if name == "Footer" else True
            except Exception:
                pass
        return state
    return {}


def _ppt_add_elements_sync(elements: list[Any], slide_index: int, pres_name: str | None = None) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    slide = _slide(pres, slide_index)
    width, height = float(pres.PageSetup.SlideWidth), float(pres.PageSetup.SlideHeight)
    plan = []
    for n, raw in enumerate(elements):
        try:
            plan.append(_check_element(raw, width, height))
        except (ValueError, FileNotFoundError) as exc:
            raise type(exc)(f"elements[{n}]: {exc}. Nothing was added.") from None
    made: list[Any] = []
    warnings = []
    try:
        for spec in plan:
            sh, warning = _put_element(pres, slide, spec)
            made.append(sh)
            warnings.append(warning)
    except Exception:
        for sh in reversed(made):
            sh.Delete()
        raise
    out: dict[str, Any] = {"slide_index": int(slide_index), "added": [{"shape_index": _index_of(slide, sh), "name": str(sh.Name)} for sh in made]}
    if any(warnings):
        out["warnings"] = [w for w in warnings if w]
    return out


def _ppt_add_slides_sync(
    slides: list[dict[str, Any]],
    position: int | None = None,
    remove_empty: bool = True,
    pres_name: str | None = None,
) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    if not isinstance(slides, list) or not slides:
        raise ValueError("slides must be a non-empty list")
    count = int(pres.Slides.Count)
    start = count if position is None else int(_num(position, "position"))
    if not 0 <= start <= count:
        raise ValueError(f"position {position} is out of range (0-{count})")
    width, height = float(pres.PageSetup.SlideWidth), float(pres.PageSetup.SlideHeight)
    layouts = _layouts(pres)
    names = [str(layout.Name) for layout in layouts]

    plan = []
    for n, raw in enumerate(slides):
        try:
            if not isinstance(raw, dict) or raw.get("layout") is None:
                raise ValueError("a layout name or index is required")
            layout = layouts[_find_layout(layouts, names, raw["layout"])]
            kinds = [kind for kind, _ in _fillable(layout.Shapes)]
            taken: set[int] = set()
            # Explicit indices first, so that a type never takes a placeholder that is named by index.
            entries = sorted(raw.get("placeholders") or [], key=lambda p: not isinstance(p, dict) or p.get("index") is None)
            fills = [_check_placeholder(p, kinds, taken) for p in entries]
            elements = [_check_element(e, width, height) for e in raw.get("elements") or []]
            plan.append((layout, kinds, fills, elements, raw.get("notes")))
        except (ValueError, FileNotFoundError) as exc:
            raise type(exc)(f"slides[{n}]: {exc}. Nothing was added.") from None

    footers = _footer_state(pres, start)
    created: list[Any] = []
    report = []
    try:
        for n, (layout, kinds, fills, elements, notes) in enumerate(plan):
            slide = pres.Slides.AddSlide(start + n + 1, layout)
            created.append(slide)
            found = _fillable(slide.Shapes)
            if [kind for kind, _ in found] != kinds:
                raise RuntimeError(f"slides[{n}]: PowerPoint did not create the placeholders of layout '{layout.Name}'")
            holders = [ph for _, ph in found]
            warnings = []
            for fill in fills:
                if "paragraphs" in fill:
                    _write_paragraphs(holders[fill["index"]], fill["paragraphs"])
                    warnings.append(_overflow(holders[fill["index"]]))
            removed = []
            if remove_empty:
                filled = {f["index"] for f in fills}
                for i, ph in enumerate(holders):
                    if i not in filled:
                        removed.append(i)
                        ph.Delete()
            for fill in sorted(fills, key=lambda f: f["index"]):
                if "paragraphs" not in fill:
                    target = holders[fill["index"]]
                    _put_object(slide, fill, [float(v) for v in (target.Left, target.Top, target.Width, target.Height)], target)
            for spec in elements:
                warnings.append(_put_element(pres, slide, spec)[1])
            if not any(kind in (3, 4) for kind in kinds):
                for name, value in footers.items():
                    try:
                        item = getattr(slide.HeadersFooters, name)
                        item.Visible = MSO_TRUE
                        if name == "Footer":
                            item.Text = value
                    except Exception:
                        pass  # this layout has no such footer
            if notes:
                _set_notes(slide, str(notes))
            item = {"slide_index": start + n, "layout": str(layout.Name)}
            if removed:
                item["removed_placeholders"] = removed
            if any(warnings):
                item["warnings"] = [w for w in warnings if w]
            report.append(item)
    except Exception:
        for slide in reversed(created):
            try:
                slide.Delete()
            except Exception:
                pass
        raise
    return {"slide_indices": [r["slide_index"] for r in report], "slides": report, "slide_count": int(pres.Slides.Count)}


# --- Shape properties ------------------------------------------------------------------------------------


def _check_line(raw: dict[str, Any]) -> dict[str, Any]:
    out: dict[str, Any] = {}
    if raw.get("line_color") is not None:
        out["color"] = None if str(raw["line_color"]).lower() == "none" else _parse_color(raw["line_color"])
    if raw.get("line_width") is not None:
        out["width"] = _num(raw["line_width"], "line_width", 0, 200)
    if raw.get("line_dash") is not None:
        out["dash"] = DASHES[_choice(raw["line_dash"], DASHES, "line_dash")]
    return out


def _set_line(sh: Any, line: dict[str, Any]) -> None:
    if "color" in line:
        if line["color"] is None:
            sh.Line.Visible = MSO_FALSE
            return
        sh.Line.Visible = MSO_TRUE
        _set_color(sh.Line.ForeColor, line["color"])
    if "width" in line:
        sh.Line.Weight = line["width"]
    if "dash" in line:
        sh.Line.DashStyle = line["dash"]


Z_ORDER = {"front": 0, "back": 1, "forward": 2, "backward": 3}


def _ppt_set_shape_sync(slide_index: int, edits: list[dict[str, Any]], pres_name: str | None = None) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    slide = _slide(pres, slide_index)
    if not isinstance(edits, list) or not edits:
        raise ValueError("edits must be a non-empty list")
    plan = []
    for n, raw in enumerate(edits):
        try:
            if not isinstance(raw, dict) or raw.get("shapes") is None:
                raise ValueError("shapes is required")
            shapes = _get_shapes(slide, raw["shapes"])
            geometry = {}
            for key in ("left", "top", "width", "height", "rotation"):
                if raw.get(key) is not None:
                    geometry[key.capitalize()] = _num(raw[key], key, 0 if key in ("width", "height") else None)
            fill = raw.get("fill")
            if fill is not None:
                fill = "none" if str(fill).lower() == "none" else _parse_color(fill)
            text_color = _parse_color(raw["text_color"]) if raw.get("text_color") is not None else None
            if text_color and any(not sh.HasTextFrame for sh in shapes):
                raise ValueError("text_color: at least one of these shapes cannot hold text (address the shapes inside a group by path)")
            order = raw.get("z_order")
            if order is not None:
                order = Z_ORDER[_choice(order, Z_ORDER, "z_order")]
            name = raw.get("name")
            if name is not None:
                name = str(name).strip()
                if len(shapes) > 1 or not name:
                    raise ValueError("name must not be empty and needs exactly one shape")
            line = _check_line(raw)
            if not (geometry or fill or text_color or line or order is not None or name or raw.get("alt_text") is not None):
                raise ValueError("nothing to change")
            plan.append((shapes, geometry, fill, line, text_color, order, name, raw.get("alt_text")))
        except ValueError as exc:
            raise ValueError(f"edits[{n}]: {exc}. Nothing was changed.") from None

    changed: dict[int, Any] = {}
    for shapes, geometry, fill, line, text_color, order, name, alt in plan:
        for sh in shapes:
            both = "Width" in geometry and "Height" in geometry
            locked = int(sh.LockAspectRatio) if both else 0
            if locked:
                sh.LockAspectRatio = MSO_FALSE
            # Size first: resizing can move a rotated shape.
            for key in ("Width", "Height", "Rotation", "Left", "Top"):
                if key in geometry:
                    setattr(sh, key, geometry[key])
            if locked:
                sh.LockAspectRatio = locked
            if fill is not None:
                _set_fill(sh, None if fill == "none" else fill)
            _set_line(sh, line)
            if text_color:
                _set_color(sh.TextFrame.TextRange.Font.Color, text_color)
            if name:
                sh.Name = name
            if alt is not None:
                sh.AlternativeText = str(alt)
            changed[int(sh.Id)] = sh
        if order is not None:
            # Keep the shapes' own stacking when several move together.
            for sh in sorted(shapes, key=lambda s: int(s.ZOrderPosition), reverse=order in (1, 2)):
                sh.ZOrder(order)

    out = []
    for sh in changed.values():
        item: dict[str, Any] = {"name": str(sh.Name), "index": _index_of(slide, sh), "box": _box(sh)}
        if item["index"] < 0:
            del item["index"]  # inside a group
        if float(sh.Rotation):
            item["rotation"] = round(float(sh.Rotation), 1)
        try:
            if int(sh.Type) != MSO_GROUP and not sh.Connector and sh.Fill.Visible:
                item["fill"] = _describe_color(sh.Fill.ForeColor)
        except Exception:
            pass
        out.append(item)
    return {"slide_index": int(slide_index), "shapes": out}


# --- Connectors ------------------------------------------------------------------------------------------


def _bounds(sh: Any) -> tuple[float, float, float, float]:
    """left, top, width, height as seen on the slide, rotation included."""
    left, top, width, height = (float(v) for v in (sh.Left, sh.Top, sh.Width, sh.Height))
    angle = math.radians(float(sh.Rotation))
    if not angle:
        return left, top, width, height
    w = abs(width * math.cos(angle)) + abs(height * math.sin(angle))
    h = abs(width * math.sin(angle)) + abs(height * math.cos(angle))
    return left + (width - w) / 2, top + (height - h) / 2, w, h


def _sites(slide: Any, sh: Any) -> list[tuple[float, float, float, float]]:
    """(x, y, outward x, outward y) of each connection site, measured with a throwaway connector."""
    left, top, width, height = _bounds(sh)
    probe = slide.Shapes.AddConnector(1, 0, 0, 1, 1)
    out = []
    try:
        for i in range(1, int(sh.ConnectionSiteCount) + 1):
            probe.ConnectorFormat.BeginConnect(sh, i)
            x = float(probe.Left) + (float(probe.Width) if probe.HorizontalFlip else 0)
            y = float(probe.Top) + (float(probe.Height) if probe.VerticalFlip else 0)
            # Relative to the shape's proportions, so that a site on a wide shape's top edge points up.
            dx = (x - left - width / 2) / max(width, 1)
            dy = (y - top - height / 2) / max(height, 1)
            size = math.hypot(dx, dy) or 1
            out.append((x, y, dx / size, dy / size))
    finally:
        probe.Delete()
    return out


def _site_cost(a: tuple[float, ...], b: tuple[float, ...]) -> float:
    """Short is good, but leaving a shape on the side that faces away from the other one is not."""
    dx, dy = b[0] - a[0], b[1] - a[1]
    distance = math.hypot(dx, dy)
    if distance < 0.5:
        return 0.0
    turn_a = 1 - (a[2] * dx + a[3] * dy) / distance
    turn_b = 1 + (b[2] * dx + b[3] * dy) / distance
    return distance * (1 + turn_a + turn_b) + 20 * (turn_a + turn_b)


def _pick_sites(slide: Any, begin: Any, end: Any, begin_side: str | None, end_side: str | None) -> tuple[Any, ...]:
    """(begin site, end site, begin point, end point)"""
    def candidates(sh: Any, side: str | None) -> list[tuple[int, tuple[float, ...]]]:
        sites = list(enumerate(_sites(slide, sh), 1))
        if side:
            ux, uy = SIDES[side]
            sites = [max(sites, key=lambda s: s[1][2] * ux + s[1][3] * uy)]
        return sites

    pairs = [(_site_cost(a, b), i, j, a, b) for i, a in candidates(begin, begin_side) for j, b in candidates(end, end_side)]
    return min(pairs)[1:]


def _label_point(kind: str, a: tuple[float, ...], b: tuple[float, ...]) -> tuple[float, float]:
    """A point on the connector, near its middle."""
    a_level, b_level = abs(a[2]) > abs(a[3]), abs(b[2]) > abs(b[3])
    if kind == "straight" or a_level == b_level:
        return (a[0] + b[0]) / 2, (a[1] + b[1]) / 2
    corner = (b[0], a[1]) if a_level else (a[0], b[1])  # the line turns once
    if kind == "curved":
        far = (a[0] + b[0] - corner[0], a[1] + b[1] - corner[1])
        return far[0] + 0.707 * (corner[0] - far[0]), far[1] + 0.707 * (corner[1] - far[1])
    end = max((a, b), key=lambda p: math.dist(p[:2], corner))
    return (end[0] + corner[0]) / 2, (end[1] + corner[1]) / 2


def _connect(
    slide: Any, kind: str, begin: Any, begin_site: int, end: Any, end_site: int,
    color: Color, width: float = 1.75, arrow: str = "end", dash: int | None = None,
) -> Any:
    line = slide.Shapes.AddConnector(CONNECTORS[kind], 0, 0, 10, 10)
    line.ConnectorFormat.BeginConnect(begin, begin_site)
    line.ConnectorFormat.EndConnect(end, end_site)
    _set_line(line, {"color": color, "width": width, **({"dash": dash} if dash else {})})
    line.Line.BeginArrowheadStyle = 2 if arrow in ("begin", "both") else 1
    line.Line.EndArrowheadStyle = 2 if arrow in ("end", "both") else 1
    if arrow in ("begin", "both"):
        line.Line.BeginArrowheadLength = line.Line.BeginArrowheadWidth = 3
    if arrow in ("end", "both"):
        line.Line.EndArrowheadLength = line.Line.EndArrowheadWidth = 3
    return line


def _ppt_connect_sync(
    slide_index: int,
    from_shape: Any,
    to_shape: Any,
    connector: str = "elbow",
    arrow: str = "end",
    from_side: str | None = None,
    to_side: str | None = None,
    line_color: str = "text1",
    line_width: float = 1.5,
    line_dash: str = "solid",
    label: str | None = None,
    name: str | None = None,
    pres_name: str | None = None,
) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    slide = _slide(pres, slide_index)
    begin, end = _get_shapes(slide, [from_shape, to_shape])
    kind = _choice(connector, CONNECTORS, "connector")
    arrow = _choice(arrow, ("none", "begin", "end", "both"), "arrow")
    from_side = _choice(from_side, SIDES, "from_side") if from_side else None
    to_side = _choice(to_side, SIDES, "to_side") if to_side else None
    style = _check_line({"line_color": line_color, "line_width": line_width, "line_dash": line_dash})
    if style["color"] is None:
        raise ValueError("line_color cannot be none")
    for sh in (begin, end):
        if int(sh.ConnectionSiteCount) < 1:
            raise ValueError(f"'{sh.Name}' has no connection points; for a group, use a shape inside it (path like '2.0')")

    *sites, start, stop = _pick_sites(slide, begin, end, from_side, to_side)
    line = _connect(slide, kind, begin, sites[0], end, sites[1], style["color"], style["width"], arrow, style["dash"])
    if name:
        line.Name = str(name)
    out: dict[str, Any] = {
        "slide_index": int(slide_index),
        "name": str(line.Name),
        "from": str(begin.Name),
        "to": str(end.Name),
        "sites": sites,
    }
    if label:
        box = slide.Shapes.AddTextbox(1, 0, 0, 10, 10)
        frame = box.TextFrame
        frame.WordWrap = MSO_FALSE
        frame.AutoSize = 1
        frame.MarginLeft = frame.MarginRight = 3
        frame.MarginTop = frame.MarginBottom = 1
        frame.TextRange.Text = str(label)
        frame.TextRange.Font.Size = 12
        frame.TextRange.ParagraphFormat.Alignment = 2
        x, y = _label_point(kind, start, stop)
        box.Left = x - float(box.Width) / 2
        if abs(start[1] - stop[1]) < 2:  # a level line: write above it
            box.Top = y - float(box.Height) - 2
        else:
            box.Top = y - float(box.Height) / 2
            box.Fill.Background()  # hides the line behind the text
        box.Name = f"{line.Name} label"
        out["label"] = str(box.Name)
        lx, ly, lw, lh = _bounds(box)
        for sh in (begin, end):
            sx, sy, sw, s_h = _bounds(sh)
            if min(lx + lw, sx + sw) - max(lx, sx) > 2 and min(ly + lh, sy + s_h) - max(ly, sy) > 2:
                out["warning"] = f"The label overlaps '{sh.Name}'; shorten it or move the shapes further apart"
    return out


# --- Arranging -------------------------------------------------------------------------------------------

ARRANGE_HOW = {
    "align": ("left", "center", "right", "top", "middle", "bottom"),
    "distribute": ("horizontal", "vertical"),
    "same_size": ("both", "width", "height"),
}


def _ppt_arrange_sync(
    slide_index: int,
    action: str,
    shapes: list[Any],
    how: str | None = None,
    relative_to: str = "shapes",
    name: str | None = None,
    pres_name: str | None = None,
) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    slide = _slide(pres, slide_index)
    act = _choice(action, (*ARRANGE_HOW, "group", "ungroup"), "action")
    if act in ARRANGE_HOW:
        how = _choice(how or ("both" if act == "same_size" else None), ARRANGE_HOW[act], f"how for {act}")
    to_slide = _choice(relative_to, ("shapes", "slide"), "relative_to") == "slide"
    items = _get_shapes(slide, shapes)
    needed = {"align": 1 if to_slide else 2, "distribute": 1 if to_slide else 3, "same_size": 2, "group": 2, "ungroup": 1}[act]
    if len(items) < needed:
        raise ValueError(f"{act} needs at least {needed} shapes")

    if act == "group":
        indices = [_index_of(slide, sh) for sh in items]
        if -1 in indices:
            raise ValueError("Shapes inside a group cannot be grouped again; ungroup first")
        held = [str(sh.Name) for sh in items if int(sh.Type) == MSO_PLACEHOLDER]
        if held:
            raise ValueError(f"PowerPoint cannot group placeholders: {', '.join(held)}")
        group = slide.Shapes.Range([i + 1 for i in indices]).Group()
        if name:
            group.Name = str(name)
        return {"slide_index": int(slide_index), "group": str(group.Name), "index": _index_of(slide, group)}
    if act == "ungroup":
        wrong = [str(sh.Name) for sh in items if int(sh.Type) != MSO_GROUP]
        if wrong:
            raise ValueError(f"Not a group: {', '.join(wrong)}")
        freed = []
        for sh in items:
            parts = sh.Ungroup()
            freed += [str(parts(i).Name) for i in range(1, int(parts.Count) + 1)]
        return {"slide_index": int(slide_index), "shapes": freed}

    boxes = [_bounds(sh) for sh in items]
    if act == "same_size":
        first = items[0]
        width, height = float(first.Width), float(first.Height)
        for sh in items[1:]:
            locked = int(sh.LockAspectRatio)
            sh.LockAspectRatio = MSO_FALSE
            if how in ("both", "width"):
                sh.Width = width
            if how in ("both", "height"):
                sh.Height = height
            sh.LockAspectRatio = locked
    else:
        if to_slide:
            area = (0.0, 0.0, float(pres.PageSetup.SlideWidth), float(pres.PageSetup.SlideHeight))
        else:
            x, y = min(b[0] for b in boxes), min(b[1] for b in boxes)
            area = (x, y, max(b[0] + b[2] for b in boxes) - x, max(b[1] + b[3] for b in boxes) - y)
        horizontal = how in ("left", "center", "right", "horizontal")
        pos, size, prop = (0, 2, "Left") if horizontal else (1, 3, "Top")
        if act == "align":
            share = {"left": 0, "top": 0, "center": 0.5, "middle": 0.5, "right": 1, "bottom": 1}[how]
            targets = [area[pos] + (area[size] - b[size]) * share for b in boxes]
        else:
            order = sorted(range(len(items)), key=lambda i: boxes[i][pos] + boxes[i][size] / 2)
            spare = area[size] - sum(b[size] for b in boxes)
            gap = spare / (len(items) + 1 if to_slide else len(items) - 1)
            if to_slide and gap < 0:
                raise ValueError("The shapes together are larger than the slide")
            targets = [0.0] * len(items)
            cursor = area[pos] + (gap if to_slide else 0)
            for i in order:
                targets[i] = cursor
                cursor += boxes[i][size] + gap
        for sh, box, target in zip(items, boxes, targets):
            setattr(sh, prop, float(getattr(sh, prop)) + target - box[pos])
    return {
        "slide_index": int(slide_index),
        "action": act,
        "shapes": [{"name": str(sh.Name), "box": _box(sh)} for sh in items],
    }


# --- Diagrams --------------------------------------------------------------------------------------------

PAD_X, PAD_Y = 7.0, 4.0
MAX_FONT, MIN_FONT = 18, 10
SITE = {"top": 1, "left": 2, "bottom": 3, "right": 4}  # rectangles
OVAL_SITE = {"top": 1, "left": 3, "bottom": 5, "right": 7}


class _Node:
    def __init__(self, raw: Any, depth: int = 0) -> None:
        if isinstance(raw, (str, int, float)) and not isinstance(raw, bool):
            raw = {"title": raw}
        if not isinstance(raw, dict) or not str(raw.get("title", "")).strip():
            raise ValueError("each item needs a non-empty title")
        self.title = " ".join(str(raw["title"]).split())
        self.detail = str(raw.get("detail") or "").strip()
        self.depth = depth
        children = raw.get("children") or []
        if not isinstance(children, list):
            raise ValueError("children must be a list")
        self.children = [_Node(c, depth + 1) for c in children]
        self.box = (0.0, 0.0, 0.0, 0.0)
        self.color: Color = ("theme", 5, 0.0)
        self.shape: Any = None

    def walk(self) -> list[_Node]:
        return [self, *(n for c in self.children for n in c.walk())]


def _is_wide(ch: str) -> bool:
    return ord(ch) >= 0x2E80


def _ems(text: str) -> float:
    return sum(1.0 if _is_wide(c) else 0.66 if c.isupper() else 0.32 if c in " .,:;'il|()" else 0.54 for c in text)


def _longest_word(text: str) -> float:
    """Width in ems of the longest run that must not be broken."""
    return max((_ems(w) for w in re.findall(r"[^\s\u2e80-\uffff]+", text)), default=0.0)


def _detail_size(size: float) -> float:
    return max(MIN_FONT, round(size * 0.8))


def _breaks_badly(node: _Node, width: float, size: float) -> bool:
    inner = width - 2 * PAD_X
    if _longest_word(node.title) * size * 1.08 > inner or _longest_word(node.detail) * _detail_size(size) > inner:
        return True
    if size <= 12:
        return False
    ems = _ems(node.title)  # keep a short label on one line, and never leave a single character on the last one
    lines = ems * size * 1.05 / inner
    return lines > 1 and (ems <= 7 or (lines % 1) * inner <= size * 1.2)


def _needed_height(node: _Node, width: float, size: float) -> float:
    inner = max(1.0, width - 2 * PAD_X)
    total = math.ceil(_ems(node.title) * size * 1.06 / inner) * size * 1.25
    for line in node.detail.splitlines():
        s = _detail_size(size)
        total += max(1, math.ceil(_ems(line) * s * 1.06 / inner)) * s * 1.25
    return total


def _pad_y(height: float) -> float:
    return PAD_Y if height >= 32 else 1.5


def _estimate_font(nodes: list[_Node], width: float, height: float) -> int:
    """Largest font size at which every text should fit; 0 if none does."""
    for size in range(MAX_FONT, MIN_FONT - 1, -1):
        if all(not _breaks_badly(n, width, size) and _needed_height(n, width, size) <= height - 2 * _pad_y(height) for n in nodes):
            return size
    return 0


def _too_small(what: str) -> ValueError:
    return ValueError(f"The text does not fit: {what}. Shorten the texts, use fewer items, or give a larger box")


def _check_diagram(kind: Any, raw: dict[str, Any], width: float, height: float) -> dict[str, Any]:
    kind = _choice(kind, DIAGRAMS, "diagram")
    items = raw.get("items")
    if not isinstance(items, list) or not items:
        raise ValueError("items must be a non-empty list")
    nodes = [_Node(i) for i in items]
    if kind != "hierarchy" and any(n.children for n in nodes):
        raise ValueError("children are only for a hierarchy")
    total = sum(len(n.walk()) for n in nodes)
    low, high = {"cycle": (3, 10), "matrix": (4, 4), "timeline": (2, 12), "hierarchy": (2, 60)}.get(kind, (2, 30))
    if not low <= total <= high:
        raise ValueError(f"A {kind} diagram takes {low if low == high else f'{low} to {high}'} items, got {total}")
    given = [raw.get(k) for k in ("left", "top", "width", "height")]
    box = None
    if any(v is not None for v in given):
        if any(v is None for v in given):
            raise ValueError("Give all of left, top, width and height, or none of them")
        box = tuple(_num(v, "box", 0) for v in given)
        if box[2] < 120 or box[3] < 60 or box[0] + box[2] > width + 0.5 or box[1] + box[3] > height + 0.5:
            raise ValueError(f"The box must be at least 120 x 60 pt and inside the {width:g} x {height:g} slide")
    colors = raw.get("colors")
    if colors is not None and (not isinstance(colors, list) or not colors):
        raise ValueError("colors must be a non-empty list")
    return {
        "kind": kind,
        "nodes": nodes,
        "box": box,
        "colors": [_parse_color(c) for c in colors] if colors else None,
        "x_axis": raw.get("x_axis") if kind == "matrix" else None,
        "y_axis": raw.get("y_axis") if kind == "matrix" else None,
        "name": raw.get("name"),
    }


def _free_box(pres: Any, slide: Any) -> tuple[tuple[float, float, float, float], list[Any]]:
    """The largest free area below the title, and the empty placeholders lying in it."""
    width, height = float(pres.PageSetup.SlideWidth), float(pres.PageSetup.SlideHeight)
    left, top, right, bottom = width * 0.05, height * 0.07, width * 0.95, height * 0.94
    obstacles, empty = [], []
    for i in range(1, int(slide.Shapes.Count) + 1):
        sh = slide.Shapes(i)
        x, y, w, h = _bounds(sh)
        kind = int(sh.PlaceholderFormat.Type) if int(sh.Type) == MSO_PLACEHOLDER else 0
        if kind in (1, 3):
            top = max(top, y + h + 6)
            left, right = max(0.0, x), min(width, x + w)
        elif kind in FOOTER_TYPES:
            bottom = min(bottom, y - 4) if y > height / 2 else bottom
        elif kind and int(sh.PlaceholderFormat.ContainedType) == 1 and not (sh.HasTextFrame and sh.TextFrame.HasText):
            empty.append(sh)
        elif sh.Visible:
            obstacles.append((x - 10, y - 10, x + w + 10, y + h + 10))
    # Stay clear of the layout's footer area even when this slide shows no footer.
    shapes = slide.CustomLayout.Shapes
    for i in range(1, int(shapes.Placeholders.Count) + 1):
        ph = shapes.Placeholders(i)
        if int(ph.PlaceholderFormat.Type) in FOOTER_TYPES and float(ph.Top) > height * 0.8:
            bottom = min(bottom, float(ph.Top) - 4)

    best, area = None, 0.0
    xs = sorted({left, right, *(v for o in obstacles for v in (o[0], o[2]) if left < v < right)})
    ys = sorted({top, bottom, *(v for o in obstacles for v in (o[1], o[3]) if top < v < bottom)})
    for x1 in xs:
        for x2 in xs:
            for y1 in ys:
                for y2 in ys:
                    size = (x2 - x1) * (y2 - y1)
                    if x2 <= x1 or y2 <= y1 or size <= area:
                        continue
                    if not any(o[0] < x2 and o[2] > x1 and o[1] < y2 and o[3] > y1 for o in obstacles):
                        best, area = (x1, y1, x2 - x1, y2 - y1), size
    if best is None or best[2] < 200 or best[3] < 90:
        raise ValueError("This slide has no free area large enough for a diagram; pass left, top, width and height")
    inside = [
        sh for sh in empty
        if float(sh.Left) < best[0] + best[2] and float(sh.Left) + float(sh.Width) > best[0]
        and float(sh.Top) < best[1] + best[3] and float(sh.Top) + float(sh.Height) > best[1]
    ]
    return best, inside


# Each layout sets node.box and returns connectors: (kind, from node, side, to node, side).
Link = tuple[str, _Node, str, _Node, str]


def _layout_process(nodes: list[_Node], box: tuple[float, ...]) -> list[Link]:
    x, y, w, h = box
    n = len(nodes)
    gap, row_gap = max(26.0, min(40.0, w * 0.045)), 34.0
    best = None
    for rows in range(1, n + 1):
        cols = math.ceil(n / rows)
        if best and cols == best[2]:
            continue
        node_w = min(230.0, (w - (cols - 1) * gap) / cols)
        max_h = (h - (rows - 1) * row_gap) / rows
        if node_w < 50 or max_h < 24:
            continue
        size = _estimate_font(nodes, node_w, max_h)
        if size and (best is None or size > best[0]):
            best = (size, rows, cols, node_w, max_h)
            if size >= 14:
                break  # readable: fewer rows matter more than larger text
    if best is None:
        raise _too_small(f"{n} steps in {w:.0f} x {h:.0f} pt")
    size, rows, cols, node_w, max_h = best
    rows = math.ceil(n / cols)
    text_h = max(_needed_height(node, node_w, size) for node in nodes)
    node_h = min(max_h, max(text_h * 1.12 + 2 * PAD_Y, min(node_w * 0.5, 90.0)))
    x0 = x + (w - cols * node_w - (cols - 1) * gap) / 2
    y0 = y + (h - rows * node_h - (rows - 1) * row_gap) / 2
    for i, node in enumerate(nodes):
        node.box = (x0 + i % cols * (node_w + gap), y0 + i // cols * (node_h + row_gap), node_w, node_h)
    return [
        ("elbow", a, "bottom", b, "top") if (i + 1) % cols == 0 and cols > 1
        else ("straight", a, "right", b, "left") if cols > 1
        else ("straight", a, "bottom", b, "top")
        for i, (a, b) in enumerate(zip(nodes, nodes[1:]))
    ]


def _layout_vertical(nodes: list[_Node], box: tuple[float, ...]) -> list[Link]:
    x, y, w, h = box
    n = len(nodes)
    gap = max(16.0, min(28.0, h * 0.06))
    max_h = (h - (n - 1) * gap) / n
    best = None
    for node_w in (260.0, 340.0, 440.0, 560.0, 700.0, w):
        size = _estimate_font(nodes, min(node_w, w), max_h) if max_h >= 20 else 0
        if size and (best is None or size > best[0]):
            best = (size, min(node_w, w))
    if best is None:
        raise _too_small(f"{n} steps on top of each other in {h:.0f} pt of height (a process diagram wraps into rows)")
    size, node_w = best
    node_h = min(max_h, max(44.0, max(_needed_height(node, node_w, size) for node in nodes) * 1.12 + 2 * PAD_Y))
    y0 = y + (h - n * node_h - (n - 1) * gap) / 2
    for i, node in enumerate(nodes):
        node.box = (x + (w - node_w) / 2, y0 + i * (node_h + gap), node_w, node_h)
    return [("straight", a, "bottom", b, "top") for a, b in zip(nodes, nodes[1:])]


def _side_points(node: _Node) -> dict[str, tuple[float, float, float, float]]:
    x, y, w, h = node.box
    return {s: (x + w / 2 + ux * w / 2, y + h / 2 + uy * h / 2, ux, uy) for s, (ux, uy) in SIDES.items()}


def _layout_cycle(nodes: list[_Node], box: tuple[float, ...]) -> list[Link]:
    x, y, w, h = box
    n = len(nodes)

    def place(node_w: float, node_h: float) -> list[tuple[float, float, float, float]]:
        ry = (h - node_h) / 2
        rx = min((w - node_w) / 2, ry * 1.8)
        points = [(math.sin(2 * math.pi * i / n), -math.cos(2 * math.pi * i / n)) for i in range(n)]
        low = min(p[1] for p in points)
        high = max(p[1] for p in points)
        scale = (h - node_h) / (high - low)  # odd counts do not reach the bottom of the circle
        return [(x + w / 2 + px * rx - node_w / 2, y + (py - low) * scale, node_w, node_h) for px, py in points]

    best = None
    for node_w in range(230, 55, -6):
        for ratio in (0.3, 0.4, 0.5, 0.65, 0.8):
            node_h = node_w * ratio
            if node_h < 26 or node_h > h * 0.4 or node_w > w * 0.45:
                continue
            boxes = place(node_w, node_h)
            if any(
                max(abs(a[0] - b[0]) - node_w, abs(a[1] - b[1]) - node_h) < 24
                for i, a in enumerate(boxes) for b in boxes[i + 1:]
            ):
                continue
            size = _estimate_font(nodes, node_w, node_h / 1.08)
            if size and (best is None or size > best[0]):
                best = (size, boxes)
    if best is None:
        raise _too_small(f"{n} steps around a cycle in {w:.0f} x {h:.0f} pt")
    for node, node_box in zip(nodes, best[1]):
        node.box = node_box

    cx, cy = x + w / 2, y + h / 2

    def bend(site: tuple[float, ...], node: _Node) -> float:
        """Penalty for sites on the inner side of the ring, so that the arrows run around the outside."""
        ox, oy = node.box[0] + node.box[2] / 2 - cx, node.box[1] + node.box[3] / 2 - cy
        size = math.hypot(ox, oy) or 1
        return max(0.0, -(site[2] * ox + site[3] * oy) / size) * 45

    links: list[Link] = []
    for a, b in zip(nodes, nodes[1:] + nodes[:1]):
        options = [
            (_site_cost(pa, pb) + bend(pa, a) + bend(pb, b), sa, sb)
            for sa, pa in _side_points(a).items() for sb, pb in _side_points(b).items()
        ]
        _, sa, sb = min(options)
        opposite = SIDES[sa][0] == -SIDES[sb][0] and SIDES[sa][1] == -SIDES[sb][1]
        links.append(("straight" if opposite else "curved", a, sa, b, sb))  # a curve between those would be an S
    return links


def _layout_hierarchy(roots: list[_Node], box: tuple[float, ...]) -> list[Link]:
    x, y, w, h = box
    nodes = [n for r in roots for n in r.walk()]
    levels = max(n.depth for n in nodes) + 1
    leaves = sum(not n.children for n in nodes)

    # Top-down: leaves side by side. Left-to-right: leaves on top of each other, better for many or long labels.
    slot_w = min(w / leaves, 214.0)
    down_gap = max(26.0, min(48.0, h * 0.12))
    down = (slot_w - 14, min(76.0, (h - (levels - 1) * down_gap) / levels))
    slot_h = min(h / leaves, 74.0)
    side_gap = max(28.0, min(52.0, w * 0.06))
    side = (min(240.0, (w - (levels - 1) * side_gap) / levels), slot_h - min(10.0, slot_h * 0.18))
    font_down = _estimate_font(nodes, *down) if min(down) > 20 else 0
    font_side = _estimate_font(nodes, *side) if min(side) > 14 else 0
    if not font_down and not font_side:
        raise _too_small(f"{len(nodes)} boxes on {levels} levels in {w:.0f} x {h:.0f} pt")
    vertical = font_down >= min(font_side, 14)

    node_w, node_h = down if vertical else side
    slot = slot_w if vertical else slot_h
    start = (x + (w - slot * leaves) / 2) if vertical else (y + (h - slot * leaves) / 2)
    step = node_h + down_gap if vertical else node_w + side_gap
    depth_size = levels * step - (down_gap if vertical else side_gap)
    origin = (y + (h - depth_size) / 2) if vertical else (x + (w - depth_size) / 2)
    cursor = 0

    def place(node: _Node) -> float:
        nonlocal cursor
        if node.children:
            centres = [place(c) for c in node.children]
            centre = (centres[0] + centres[-1]) / 2
            middle = centres[len(centres) // 2]
            if len(centres) % 2 and abs(middle - centre) < (node_w if vertical else node_h):
                centre = middle  # a straight line to the middle child instead of a small jog
        else:
            centre = start + (cursor + 0.5) * slot
            cursor += 1
        along = origin + node.depth * step
        if vertical:
            node.box = (centre - node_w / 2, along, node_w, node_h)
        else:
            node.box = (along, centre - node_h / 2, node_w, node_h)
        return centre

    for root in roots:
        place(root)
    ends = ("bottom", "top") if vertical else ("right", "left")
    across = 0 if vertical else 1
    return [
        ("straight" if abs(n.box[across] - c.box[across]) < 0.5 else "elbow", n, ends[0], c, ends[1])
        for n in nodes for c in n.children
    ]


def _layout_matrix(nodes: list[_Node], box: tuple[float, ...], x_axis: Any, y_axis: Any) -> list[Link]:
    x, y, w, h = box
    gap = 8.0
    left, below = (34.0 if y_axis else 0.0), (32.0 if x_axis else 0.0)
    tile_w, tile_h = (w - left - gap) / 2, (h - below - gap) / 2
    if not _estimate_font(nodes, tile_w, tile_h):
        raise _too_small(f"four quadrants of {tile_w:.0f} x {tile_h:.0f} pt")
    for i, node in enumerate(nodes):
        node.box = (x + left + i % 2 * (tile_w + gap), y + i // 2 * (tile_h + gap), tile_w, tile_h)
    return []


def _layout_timeline(nodes: list[_Node], box: tuple[float, ...]) -> tuple[list[tuple[float, float]], float]:
    """Sets the cards' boxes; returns marker centres and the marker size."""
    x, y, w, h = box
    n, gap, marker, stem = len(nodes), 12.0, 14.0, 16.0
    options = []
    for alternate in (False, True):
        card_w = (2 * w - gap * (n - 1)) / (n + 1) if alternate and n > 2 else (w - gap * (n - 1)) / n
        card_w = min(card_w, 230.0)
        max_h = (h - marker) / 2 - stem if alternate else h - marker - stem
        size = _estimate_font(nodes, card_w, max_h) if card_w > 40 and max_h > 20 else 0
        options.append((size, alternate, card_w, max_h))
    below, both = options
    use_below = below[0] >= min(both[0], 14) and (below[2] >= 95 or not both[0])
    size, alternate, card_w, max_h = below if use_below else both
    if not size:
        raise _too_small(f"{n} events in {w:.0f} x {h:.0f} pt")
    card_h = min(max_h, max(_needed_height(node, card_w, size) for node in nodes) * 1.12 + 2 * PAD_Y)
    step = (w - card_w) / (n - 1)
    total = marker + (2 if alternate else 1) * (stem + card_h)
    axis = y + (h - total) / 2 + (stem + card_h if alternate else 0) + marker / 2
    centres = []
    for i, node in enumerate(nodes):
        cx = x + card_w / 2 + i * step
        above = alternate and i % 2 == 0
        top = axis - marker / 2 - stem - card_h if above else axis + marker / 2 + stem
        node.box = (cx - card_w / 2, top, card_w, card_h)
        centres.append((cx, axis))
    return centres, marker


def _write_node(node: _Node, left_aligned: bool) -> None:
    frame = node.shape.TextFrame
    frame.WordWrap = MSO_TRUE
    frame.AutoSize = 0
    frame.MarginLeft = frame.MarginRight = PAD_X
    frame.MarginTop = frame.MarginBottom = _pad_y(node.box[3])
    frame.VerticalAnchor = 1 if left_aligned else 3
    text_range = frame.TextRange
    text_range.Text = "\r".join([node.title, *node.detail.splitlines()])
    text_range.ParagraphFormat.Alignment = 1 if left_aligned else 2
    text_range.ParagraphFormat.SpaceBefore = text_range.ParagraphFormat.SpaceAfter = 0
    text_range.Paragraphs(1).Font.Bold = MSO_TRUE


def _size_node(node: _Node, size: float) -> None:
    text_range = node.shape.TextFrame.TextRange
    if node.detail:
        text_range.Font.Size = _detail_size(size)
        text_range.Paragraphs(1).Font.Size = size
    else:
        text_range.Font.Size = size


def _fit_text(nodes: list[_Node]) -> int:
    """One font size for all nodes, checked against PowerPoint's own text measurements."""
    size = MAX_FONT
    for node in nodes:
        while True:
            _size_node(node, size)
            text_range = node.shape.TextFrame.TextRange
            fits = (
                float(text_range.BoundHeight) <= node.box[3] - 2 * _pad_y(node.box[3]) + 1
                and float(text_range.BoundWidth) <= node.box[2] - 2 * PAD_X + 2
            )
            title = text_range.Paragraphs(1)
            count = int(title.Lines().Count)
            if fits and size > 12 and count > 1 and len(str(title.Lines(count).Text).strip()) == 1:
                fits = False
            if fits and not _breaks_badly(node, node.box[2], size):
                break
            size -= 1
            if size < MIN_FONT:
                raise _too_small(f"'{node.title[:30]}' in {node.box[2]:.0f} x {node.box[3]:.0f} pt")
    for node in nodes:
        _size_node(node, size)
    return size


def _build_diagram(pres: Any, slide: Any, spec: dict[str, Any]) -> dict[str, Any]:
    kind, roots = spec["kind"], spec["nodes"]
    nodes = [n for r in roots for n in r.walk()]
    replaced: list[Any] = []
    box = spec["box"]
    if box is None:
        box, replaced = _free_box(pres, slide)

    links: list[Link] = []
    markers: tuple[list[tuple[float, float]], float] | None = None
    if kind == "process":
        links = _layout_process(nodes, box)
    elif kind == "vertical_process":
        links = _layout_vertical(nodes, box)
    elif kind == "cycle":
        links = _layout_cycle(nodes, box)
    elif kind == "hierarchy":
        links = _layout_hierarchy(roots, box)
    elif kind == "matrix":
        links = _layout_matrix(nodes, box, spec["x_axis"], spec["y_axis"])
    else:
        markers = _layout_timeline(nodes, box)

    colors = spec["colors"] or [("theme", 5, 0.0)]
    for i, node in enumerate(nodes):
        node.color = colors[i % len(colors)]
    if kind == "hierarchy":
        branches = roots[0].children if len(roots) == 1 else roots
        for root in roots:
            root.color = _shaded(colors[0], -0.25)
        for b, branch in enumerate(branches):
            for node in branch.walk():
                shade = {0: -0.25, 1: 0.0, 2: 0.6}.get(node.depth, 0.8)
                node.color = _shaded(colors[b % len(colors)], shade)
    elif kind == "matrix" and not spec["colors"]:
        for node, shade in zip(nodes, (0.6, 0.0, 0.8, 0.6)):  # top right is the "high, high" quadrant
            node.color = _shaded(node.color, shade)
    elif kind == "timeline":
        for node in nodes:
            node.color = _shaded(node.color, 0.8)

    existing = {str(sh.Name) for _p, sh in _iter_shapes_recursive(slide.Shapes)}
    base = str(spec["name"] or "Diagram").strip()
    name, n = (base if spec["name"] else "Diagram 1"), 2
    while name in existing:
        name, n = f"{base} {n}", n + 1

    made: list[Any] = []
    line_color: Color = ("theme", THEME_ROLES["text1"], 0.35)

    def add_shape(shape_type: int, geometry: tuple[float, ...], color: Color, label: str) -> Any:
        sh = slide.Shapes.AddShape(shape_type, *geometry)
        made.append(sh)
        sh.Name = f"{name} - {label}"
        sh.Shadow.Visible = MSO_FALSE
        _set_fill(sh, color)
        sh.Line.Visible = MSO_FALSE
        return sh

    def add_line(*args: Any, **kwargs: Any) -> None:
        made.append(_connect(slide, *args, **kwargs))
        made[-1].Name = f"{name} - connector {len(made)}"

    def add_axis(text: Any, geometry: tuple[float, ...], upright: bool) -> None:
        orientation = 1 if not upright else 4 if all(_is_wide(c) for c in str(text)) else 2
        sh = slide.Shapes.AddTextbox(orientation, *geometry)
        made.append(sh)
        sh.Name = f"{name} - {'y' if upright else 'x'} axis"
        frame = sh.TextFrame
        frame.AutoSize = 0
        frame.WordWrap = MSO_TRUE
        frame.MarginLeft = frame.MarginRight = frame.MarginTop = frame.MarginBottom = 0
        frame.VerticalAnchor = 3
        frame.TextRange.Text = str(text)
        frame.TextRange.Font.Size = 14
        frame.TextRange.ParagraphFormat.Alignment = 2
        sh.Left, sh.Top, sh.Width, sh.Height = geometry
        if max(float(frame.TextRange.BoundHeight), float(frame.TextRange.BoundWidth)) > max(geometry[2:]):
            raise _too_small(f"the axis label '{text}'")

    try:
        left_aligned = kind == "matrix" and any(node.detail for node in nodes)
        for i, node in enumerate(nodes, 1):
            node.shape = add_shape(1 if kind == "matrix" else 5, node.box, node.color, f"node {i}")
            if kind != "matrix":  # the same small corner radius whatever the shape's size
                node.shape.Adjustments[1] = min(0.5, 6 / min(node.box[2:]))
            _write_node(node, left_aligned)
            _set_color(node.shape.TextFrame.TextRange.Font.Color, _readable_text(slide, node.shape))
            node.shape.AlternativeText = node.title
        size = _fit_text(nodes)
        for link_kind, a, side_a, b, side_b in links:
            add_line(link_kind, a.shape, SITE[side_a], b.shape, SITE[side_b], line_color)
        if markers:
            centres, d = markers
            dots = [
                add_shape(9, (cx - d / 2, cy - d / 2, d, d), colors[i % len(colors)], f"marker {i + 1}")
                for i, (cx, cy) in enumerate(centres)
            ]
            for a, b in zip(dots, dots[1:]):
                add_line("straight", a, OVAL_SITE["right"], b, OVAL_SITE["left"], line_color, 2.25, "none")
            for dot, node in zip(dots, nodes):
                above = node.box[1] < centres[0][1]
                a_site, b_site = ("top", "bottom") if above else ("bottom", "top")
                add_line("straight", dot, OVAL_SITE[a_site], node.shape, SITE[b_site], line_color, 1.25, "none")
        if kind == "matrix":
            x, y, w, h = box
            left, below = nodes[0].box[0], nodes[2].box[1] + nodes[2].box[3]
            for text, line in (
                (spec["x_axis"], (left, below + 7, x + w, below + 7)),
                (spec["y_axis"], (left - 7, below, left - 7, y)),
            ):
                if text:
                    axis = slide.Shapes.AddConnector(1, *line)
                    made.append(axis)
                    axis.Name = f"{name} - axis line {len(made)}"
                    _set_line(axis, {"color": line_color, "width": 1.75})
                    axis.Line.EndArrowheadStyle = 2
            if spec["x_axis"]:
                add_axis(spec["x_axis"], (left, below + 11, x + w - left, 21.0), False)
            if spec["y_axis"]:
                add_axis(spec["y_axis"], (x, y, 22.0, below - y), True)

        wanted = {int(sh.Id) for sh in made}
        indices = [i for i in range(1, int(slide.Shapes.Count) + 1) if int(slide.Shapes(i).Id) in wanted]
        group = slide.Shapes.Range(indices).Group()
        made = [group]
        group.Name = name
        group.AlternativeText = f"{kind.replace('_', ' ')}: " + " / ".join(node.title for node in nodes)
    except Exception:
        for sh in reversed(made):
            try:
                sh.Delete()
            except Exception:
                pass
        raise
    for ph in replaced:
        ph.Delete()
    return {"shape": group, "font_size": size, "replaced": len(replaced), "nodes": len(nodes)}


def _ppt_diagram_sync(
    slide_index: int, diagram: str, pres_name: str | None = None, **options: Any
) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    slide = _slide(pres, slide_index)
    spec = _check_diagram(diagram, options, float(pres.PageSetup.SlideWidth), float(pres.PageSetup.SlideHeight))
    built = _build_diagram(pres, slide, spec)
    group = built["shape"]
    out = {
        "slide_index": int(slide_index),
        "name": str(group.Name),
        "index": _index_of(slide, group),
        "box": _box(group),
        "nodes": built["nodes"],
        "font_size": built["font_size"],
    }
    if built["replaced"]:
        out["removed_empty_placeholders"] = built["replaced"]
    return out


# --- Showing a slide (used by the server, not a tool) ----------------------------------------------------


def _goto_sync(slide_index: int, pres_name: str | None = None) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    _slide(pres, slide_index)
    if int(pres.Windows.Count) < 1:
        raise RuntimeError(f"{pres.Name} has no window to show the slide in")
    window = pres.Windows(1)
    if int(window.WindowState) == 2:  # minimized
        window.WindowState = 1
    window.Activate()
    try:
        window.View.GotoSlide(int(slide_index) + 1)
    except Exception:  # a master or notes view cannot go to a slide
        window.ViewType = 9  # normal
        window.View.GotoSlide(int(slide_index) + 1)
    try:
        import win32gui

        win32gui.SetForegroundWindow(win32gui.FindWindow("PPTFrameClass", None))  # the topmost, so the one just activated
    except Exception:
        pass  # Windows may refuse focus changes; the slide is shown all the same
    return {"name": str(pres.Name), "slide_index": int(slide_index)}


def goto(slide_index: int, pres_name: str | None = None) -> dict[str, Any]:
    return run_com(_goto_sync, slide_index, pres_name)


# --- Public wrappers and schemas -------------------------------------------------------------------------


def ppt_read_template(pres_name: str | None = None) -> dict[str, Any]:
    return run_com(_ppt_read_template_sync, pres_name)


def ppt_add_elements(elements: list[Any], **kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_add_elements_sync, elements, **kwargs)


def ppt_add_slides(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_add_slides_sync, **kwargs)


def ppt_set_shape(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_set_shape_sync, **kwargs)


def ppt_connect(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_connect_sync, **kwargs)


def ppt_arrange(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_arrange_sync, **kwargs)


def ppt_diagram(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_diagram_sync, **kwargs)


def _p(kind: str, *options: str) -> dict[str, Any]:
    return {"type": kind, "enum": list(options)} if options else {"type": kind}


_STR, _NUM, _INT, _BOOL = _p("string"), _p("number"), _p("integer"), _p("boolean")
_BOX = {"left": _NUM, "top": _NUM, "width": _NUM, "height": _NUM}
_REFS = {"type": "array", "items": {}, "description": "Names, 0-based indices, or paths like '2.0' inside a group."}
_PARAGRAPHS = {"type": "array", "items": {"type": "object", "properties": {"text": _STR, "level": _INT}}}
_TABLE = {"type": "array", "items": {"type": "array", "items": {}}}
_CHART = {
    "chart_type": _p("string", *XL_CHART_TYPES),
    "categories": {"type": "array", "items": {}},
    "series": {
        "type": "array",
        "items": {"type": "object", "properties": {"name": _STR, "values": {"type": "array", "items": _NUM}}},
    },
}
_ITEMS = {
    "type": "array",
    "items": {
        "type": "object",
        "properties": {"title": _STR, "detail": _STR, "children": {"type": "array", "items": {"type": "object"}}},
        "required": ["title"],
    },
}
_DIAGRAM_KIND = _p("string", *DIAGRAMS)

SCHEMAS: list[dict[str, Any]] = [
    tool(
        "ppt_read_template",
        "Read the deck's template: theme colours and fonts, and each layout's placeholders. Call before adding slides.",
        {"pres_name": _STR},
    ),
    tool(
        "ppt_add_slides",
        "Add slides from the deck's own layouts and fill their placeholders, keeping the template's formatting. "
        "All are checked first; one error adds none.",
        {
            "slides": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "layout": {"description": "Name or index from ppt_read_template."},
                        "placeholders": {
                            "type": "array",
                            "description": "Address by index or type; give text, paragraphs, image, data (table) or a chart (text is its title).",
                            "items": {
                                "type": "object",
                                "properties": {
                                    "index": _INT,
                                    "type": _p("string", *TYPE_MATCHES),
                                    "text": _STR,
                                    "paragraphs": _PARAGRAPHS,
                                    "image": {"type": "string", "description": "Path of the picture."},
                                    "alt_text": _STR,
                                    "data": _TABLE,
                                    **_CHART,
                                },
                            },
                        },
                        "elements": {
                            "type": "array",
                            "description": "Extras. All but diagram need left, top, width, height.",
                            "items": {
                                "type": "object",
                                "properties": {
                                    "type": _p("string", *ELEMENT_TYPES),
                                    **_BOX,
                                    "text": _STR,
                                    "paragraphs": _PARAGRAPHS,
                                    "shape": _p("string", *SHAPES),
                                    "fill": _STR,
                                    "text_color": _STR,
                                    "font_size": _NUM,
                                    "bold": _BOOL,
                                    "alignment": _p("string", "left", "center", "right"),
                                    "image": _STR,
                                    "alt_text": _STR,
                                    "data": _TABLE,
                                    **_CHART,
                                    "diagram": _DIAGRAM_KIND,
                                    "items": {"type": "array", "items": {}, "description": "As in ppt_diagram."},
                                },
                                "required": ["type"],
                            },
                        },
                        "notes": _STR,
                    },
                    "required": ["layout"],
                },
            },
            "position": {"type": "integer", "description": "0-based index of the first new slide; default: at the end."},
            "remove_empty": {"type": "boolean", "default": True},
            "pres_name": _STR,
        },
        ["slides"],
    ),
    tool(
        "ppt_set_shape",
        "Change position, size, rotation, colours, line, z-order, name or alt text of shapes. "
        "Colours: hex, theme role (accent1, text1, ...), lighter/darker as accent1+40 / accent1-25, or none.",
        {
            "slide_index": _INT,
            "edits": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "shapes": _REFS,
                        **_BOX,
                        "rotation": _NUM,
                        "fill": _STR,
                        "line_color": _STR,
                        "line_width": _NUM,
                        "line_dash": _p("string", *DASHES),
                        "text_color": _STR,
                        "z_order": _p("string", *Z_ORDER),
                        "name": _STR,
                        "alt_text": _STR,
                    },
                    "required": ["shapes"],
                },
            },
            "pres_name": _STR,
        },
        ["slide_index", "edits"],
    ),
    tool(
        "ppt_connect",
        "Draw a connector glued to two shapes (it follows when they move). Sides are chosen automatically unless given.",
        {
            "slide_index": _INT,
            "from_shape": {"description": "Name, index or path."},
            "to_shape": {"description": "Name, index or path."},
            "connector": {**_p("string", *CONNECTORS), "default": "elbow"},
            "arrow": {**_p("string", "none", "begin", "end", "both"), "default": "end"},
            "from_side": _p("string", *SIDES),
            "to_side": _p("string", *SIDES),
            "line_color": {"type": "string", "default": "text1"},
            "line_width": {"type": "number", "default": 1.5},
            "line_dash": {**_p("string", *DASHES), "default": "solid"},
            "label": _STR,
            "name": _STR,
            "pres_name": _STR,
        },
        ["slide_index", "from_shape", "to_shape"],
    ),
    tool(
        "ppt_arrange",
        "Align, distribute, make the same size as the first shape, group or ungroup shapes.",
        {
            "slide_index": _INT,
            "action": _p("string", *ARRANGE_HOW, "group", "ungroup"),
            "shapes": _REFS,
            "how": {
                **_p("string", *(h for hows in ARRANGE_HOW.values() for h in hows)),
                "description": "align: left..bottom; distribute: horizontal/vertical; same_size: both/width/height.",
            },
            "relative_to": {**_p("string", "shapes", "slide"), "default": "shapes"},
            "name": {"type": "string", "description": "Name for the new group."},
            "pres_name": _STR,
        },
        ["slide_index", "action", "shapes"],
    ),
    tool(
        "ppt_diagram",
        "Draw an editable diagram from native shapes and glued connectors in theme colours. "
        "Default place: the free area below the title.",
        {
            "slide_index": _INT,
            "diagram": _DIAGRAM_KIND,
            "items": {
                **_ITEMS,
                "description": "Keep titles short. children: hierarchy only. matrix: top-left, top-right, bottom-left, bottom-right.",
            },
            **_BOX,
            "colors": {"type": "array", "items": _STR, "description": "Cycled over the items; default accent1."},
            "x_axis": {"type": "string", "description": "Matrix axis label."},
            "y_axis": _STR,
            "name": _STR,
            "pres_name": _STR,
        },
        ["slide_index", "diagram", "items"],
    ),
]

HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {
    "ppt_read_template": ppt_read_template,
    "ppt_add_slides": ppt_add_slides,
    "ppt_set_shape": ppt_set_shape,
    "ppt_connect": ppt_connect,
    "ppt_arrange": ppt_arrange,
    "ppt_diagram": ppt_diagram,
}
READ_ONLY: set[str] = {"ppt_read_template"}
