"""Write a whole .pptx from one JSON description, without PowerPoint: fast, repeatable, and safe to run in parallel."""

from __future__ import annotations

import difflib
import io
import json
import os
import re
import tempfile
import time
from pathlib import Path
from typing import Any, Callable

from lxml import etree
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Pt

from ..com_worker import run_com
from ..config import safe_resolve_path
from . import powerpoint
from .common import get_active_app
from .files import user_path
from .ppt_design import SHAPES, _luminance, _num
from .schema import tool

MADE_HERE = "ppt_create_deck"  # "last modified by" until someone saves the file in PowerPoint
SIZES = {"16:9": (960.0, 540.0), "4:3": (720.0, 540.0), "a4": (780.0, 540.0)}
THEME = {
    "text1": "#1F2937", "background1": "#FFFFFF", "text2": "#475569", "background2": "#F1F5F9",
    "accent1": "#2563EB", "accent2": "#0D9488", "accent3": "#D97706", "accent4": "#7C3AED", "accent5": "#DB2777",
    "accent6": "#65A30D",
}  # fmt: skip
_SLOTS = {"text1": "dk1", "background1": "lt1", "text2": "dk2", "background2": "lt2"}
_SCHEME = {"text1": "tx1", "background1": "bg1", "text2": "tx2", "background2": "bg2"}
ALIGN = {"left": "l", "center": "ctr", "right": "r", "justify": "just"}
VALIGN = {"top": "t", "middle": "ctr", "bottom": "b"}
DASH = {"solid": "solid", "dot": "sysDot", "dash": "dash", "dash_dot": "dashDot", "long_dash": "lgDash"}
CHARTS = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED, "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED, "stacked_bar": XL_CHART_TYPE.BAR_STACKED, "line": XL_CHART_TYPE.LINE_MARKERS,
    "area": XL_CHART_TYPE.AREA, "pie": XL_CHART_TYPE.PIE, "doughnut": XL_CHART_TYPE.DOUGHNUT,
}  # fmt: skip
MAX_PIXELS = 2600
PLAIN_TABLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"

FONT = {"font_size", "bold", "italic", "underline", "color", "font_zh", "font_en", "link"}
PARAGRAPH = {"alignment", "bullet", "level", "space_before", "space_after", "line_spacing"}
WORDS = {"text", "runs", "paragraphs"}
BODY = {"valign", "margin"}
BOX = {"left", "top", "width", "height"}
COMMON = {"type", "name", "alt_text", "style", "rotation"}
LINE = {"line_color", "line_width", "line_dash"}
LOOK = LINE | {"fill", "opacity", "radius", "shadow"}
STYLE = FONT | PARAGRAPH | BODY | LOOK
CARD = {"title", "fill", "accent"} | WORDS
KEYS = {
    "text": COMMON | BOX | WORDS | STYLE,
    "shape": COMMON | BOX | WORDS | STYLE | {"shape"},
    "line": COMMON | BOX | LINE | {"arrow"},
    "image": COMMON | BOX | {"image", "fit", "radius", "shape", "shadow", "line_color", "line_width"},
    "table": COMMON | BOX | FONT | {"data", "col_widths", "header", "header_fill", "header_color", "zebra", "line_color", "alignment", "margin"},
    "chart": COMMON | BOX | {"chart_type", "categories", "series", "title", "colors", "legend", "labels", "axis", "number_format", "font_size", "color"},
    "cards": COMMON | BOX | STYLE | {"items", "columns", "gap", "accent", "title_style"},
}
CELL = {"text", "runs", "paragraphs", "fill", "colspan", "rowspan", "valign", "alignment"} | FONT
SPEC = {"size", "fonts", "colors", "styles", "repeat", "slides"}
SLIDE = {"title", "background", "elements", "notes", "repeat"}


def _known(raw: Any, allowed: set[str], what: str) -> dict[str, Any]:
    if not isinstance(raw, dict):
        raise ValueError(f"{what} must be an object, got {raw!r:.60}")
    for key in raw:
        if key not in allowed:
            near = difflib.get_close_matches(str(key), allowed, 1)
            hint = f"; did you mean {near[0]!r}?" if near else f"; it takes: {', '.join(sorted(allowed))}"
            raise ValueError(f"{what} has no {key!r}{hint}")
    return raw


def _pick(value: Any, options: Any, label: str) -> Any:
    key = str(value).strip().lower()
    if key not in options:
        raise ValueError(f"{label} must be one of: {', '.join(options)}; got {value!r}")
    return options[key] if isinstance(options, dict) else key


def _sub(parent: Any, tag: str, **attrs: Any) -> Any:
    return etree.SubElement(parent, qn(tag), {k: str(v) for k, v in attrs.items()})


def _emu(points: float) -> int:
    return int(round(points * 12700))


class _Look:
    """The deck's colours, fonts and named styles."""

    def __init__(self, spec: dict[str, Any]) -> None:
        self.theme = dict(THEME)
        self.names: dict[str, str] = {}
        for name, value in _known(spec.get("colors") or {}, set(spec.get("colors") or {}), "colors").items():
            key = str(name).strip().lower()
            if not re.fullmatch(r"#?[0-9a-f]{6}|#?[0-9a-f]{3}", str(value).strip().lower()):
                raise ValueError(f"colors.{name}: {value!r} is not a hex colour such as #2563EB")
            (self.theme if key in THEME else self.names)[key] = self._hex(str(value))
        fonts = _known(spec.get("fonts") or {}, {"zh", "en"}, "fonts")
        self.zh, self.en = str(fonts.get("zh") or "Microsoft JhengHei"), str(fonts.get("en") or fonts.get("zh") or "Segoe UI")
        self.styles = {}
        for name, style in (spec.get("styles") or {}).items():
            self.styles[str(name)] = _known(style, STYLE, f"styles.{name}")

    @staticmethod
    def _hex(text: str) -> str:
        digits = text.strip().lstrip("#").upper()
        return "#" + (digits if len(digits) == 6 else "".join(c * 2 for c in digits))

    def parse(self, value: Any) -> tuple[str, str, int]:
        """("scheme", role, shade) or ("rgb", hex, 0)"""
        text = str(value).strip().lower()
        if m := re.fullmatch(r"([a-z_]\w*?)\s*(?:([+-])\s*(\d{1,3})%?)?", text):
            role, sign, amount = m.groups()
            if role in self.theme:
                return "scheme", role, min(100, int(amount or 0)) * (-1 if sign == "-" else 1)
            if role in self.names and not amount:
                return "rgb", self.names[role], 0
        if re.fullmatch(r"#?([0-9a-f]{6}|[0-9a-f]{3})", text):
            return "rgb", self._hex(text), 0
        raise ValueError(
            f"Invalid colour {value!r}. Use hex like #2563EB, a name from `colors`, or {', '.join(self.theme)} "
            "(accent1+40 is lighter, accent1-25 darker)"
        )

    def bgr(self, value: Any) -> int:
        kind, colour, shade = self.parse(value)
        digits = (self.theme[colour] if kind == "scheme" else colour)[1:]
        parts = [int(digits[i : i + 2], 16) for i in (0, 2, 4)]
        parts = [round(c + (255 - c) * shade / 100) if shade > 0 else round(c * (1 + shade / 100)) for c in parts]
        return parts[0] | parts[1] << 8 | parts[2] << 16

    def put(self, parent: Any, value: Any, opacity: float | None = None) -> None:
        kind, colour, shade = self.parse(value)
        if kind == "scheme":
            node = _sub(parent, "a:schemeClr", val=_SCHEME.get(colour, colour))
            if shade > 0:
                _sub(node, "a:lumMod", val=(100 - shade) * 1000)
                _sub(node, "a:lumOff", val=shade * 1000)
            elif shade:
                _sub(node, "a:lumMod", val=(100 + shade) * 1000)
        else:
            node = _sub(parent, "a:srgbClr", val=colour[1:])
        if opacity is not None and opacity < 100:
            _sub(node, "a:alpha", val=int(opacity * 1000))

    def fill(self, parent: Any, value: Any, opacity: float | None = None) -> None:
        if str(value).lower() == "none":
            _sub(parent, "a:noFill")
        elif isinstance(value, dict):
            _known(value, {"from", "to", "angle"}, "fill")
            node = _sub(parent, "a:gradFill", rotWithShape=1)
            stops = _sub(node, "a:gsLst")
            for place, key in ((0, "from"), (100000, "to")):
                self.put(_sub(stops, "a:gs", pos=place), value.get(key), opacity)
            _sub(node, "a:lin", ang=int(_num(value.get("angle", 90), "angle", 0, 360) * 60000), scaled=0)
        else:
            self.put(_sub(parent, "a:solidFill"), value, opacity)

    def on(self, fill: Any) -> str:
        """White or the text colour, whichever reads better on this fill."""
        if isinstance(fill, dict):
            fill = fill.get("from")
        under = _luminance(self.bgr(fill))
        light, dark = _luminance(self.bgr("background1")), _luminance(self.bgr("text1"))
        ratio = lambda c: (max(under, c) + 0.05) / (min(under, c) + 0.05)  # noqa: E731
        return "background1" if ratio(light) >= 3.5 or ratio(light) >= ratio(dark) else "text1"

    def styled(self, raw: dict[str, Any], *under: str) -> dict[str, Any]:
        out: dict[str, Any] = dict(self.styles.get("default", {}))
        for name in under:
            out.update(self.styles.get(name, {}))
        if raw.get("style"):
            if raw["style"] not in self.styles:
                raise ValueError(f"style {raw['style']!r} is not in `styles` ({', '.join(self.styles) or 'none'})")
            out.update(self.styles[raw["style"]])
        return {**out, **raw}


# --- Text ------------------------------------------------------------------------------------------------


def _font(parent: Any, tag: str, props: dict[str, Any], look: _Look, part: Any) -> None:
    node = _sub(parent, tag, lang="zh-TW", altLang="en-US")
    if props.get("font_size") is not None:
        node.set("sz", str(int(round(_num(props["font_size"], "font_size", 1, 400) * 100))))
    for key, name, on in (("bold", "b", "1"), ("italic", "i", "1"), ("underline", "u", "sng")):
        if props.get(key) is not None:
            node.set(name, on if props[key] else ("none" if key == "underline" else "0"))
    if props.get("color") is not None:
        look.fill(node, props["color"])
    if props.get("font_en"):
        _sub(node, "a:latin", typeface=props["font_en"])
    if props.get("font_zh"):
        _sub(node, "a:ea", typeface=props["font_zh"])
    if props.get("link"):
        link = str(props["link"])
        if not re.match(r"(https?://|mailto:)\S+$", link):
            raise ValueError(f"link must start with http://, https:// or mailto:, got {link!r}")
        if tag == "a:rPr":
            _sub(node, "a:hlinkClick", **{qn("r:id"): part.relate_to(link, RT.HYPERLINK, is_external=True)})


def _paragraphs(props: dict[str, Any]) -> list[dict[str, Any]]:
    given = [k for k in ("text", "runs", "paragraphs") if props.get(k) is not None]
    if len(given) > 1:
        raise ValueError(f"Give only one of text, runs, paragraphs (got {', '.join(given)})")
    if not given:
        return []
    if given[0] == "runs":
        return [{"runs": props["runs"]}]
    if given[0] == "text":
        return [{"text": line} for line in re.split(r"\r\n|\r|\n", str(props["text"]))]
    if not isinstance(props["paragraphs"], list):
        raise ValueError("paragraphs must be a list")
    out = []
    for n, p in enumerate(props["paragraphs"]):
        p = p if isinstance(p, dict) else {"text": str(p)}
        out.append(_known(p, {"text", "runs"} | FONT | PARAGRAPH, f"paragraphs[{n}]"))
    return out


def _write_text(body: Any, props: dict[str, Any], look: _Look, part: Any, paragraphs: list[dict[str, Any]] | None = None) -> None:
    """Fill a txBody element. `props` are the defaults of every paragraph."""
    for old in body.findall(qn("a:p")):
        body.remove(old)
    for p in (_paragraphs(props) if paragraphs is None else paragraphs) or [{"text": ""}]:
        now = {**props, **p}
        node = _sub(body, "a:p")
        ppr = _sub(node, "a:pPr")
        level = int(_num(now.get("level", 1), "level", 1, 5))
        if now.get("alignment") is not None:
            ppr.set("algn", _pick(now["alignment"], ALIGN, "alignment"))
        if now.get("line_spacing") is not None:
            _sub(_sub(ppr, "a:lnSpc"), "a:spcPct", val=int(_num(now["line_spacing"], "line_spacing (a multiple such as 1.2)", 0.5, 4) * 100000))
        for key, tag in (("space_before", "a:spcBef"), ("space_after", "a:spcAft")):
            if now.get(key) is not None:
                _sub(_sub(ppr, tag), "a:spcPts", val=int(_num(now[key], key, 0, 200) * 100))
        bullet = now.get("bullet")
        if bullet:
            indent = float(now.get("font_size") or 18) * 1.1
            ppr.set("marL", str(_emu(indent * level)))
            ppr.set("indent", str(-_emu(indent)))
            if bullet == "number":
                _sub(ppr, "a:buAutoNum", type="arabicPeriod")
            else:
                _sub(ppr, "a:buFont", typeface="Arial")
                _sub(ppr, "a:buChar", char="•" if bullet is True else str(bullet)[:1])
        else:
            ppr.set("marL", str(_emu(18 * (level - 1))))
            ppr.set("indent", "0")
            _sub(ppr, "a:buNone")
        runs = now["runs"] if p.get("runs") is not None else [{"text": p.get("text", "")}]
        if not isinstance(runs, list):
            raise ValueError("runs must be a list")
        for r in runs:
            r = _known(r if isinstance(r, dict) else {"text": str(r)}, {"text"} | FONT, "a run")
            for piece in re.split(r"(\{page\})", str(r.get("text", ""))):
                if piece == "{page}":  # a real slide number, so it stays right when slides move
                    run = _sub(node, "a:fld", id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}", type="slidenum")
                elif piece:
                    run = _sub(node, "a:r")
                else:
                    continue
                _font(run, "a:rPr", {**now, **r}, look, part)
                _sub(run, "a:t").text = "‹#›" if piece == "{page}" else piece.replace("\n", " ")
        _font(node, "a:endParaRPr", now, look, part)


def _set_body(body: Any, props: dict[str, Any], margin: Any, valign: str) -> None:
    node = body.find(qn("a:bodyPr"))
    for child in list(node):
        node.remove(child)
    margin = props.get("margin", margin)
    sides = margin if isinstance(margin, list) else [margin] * 4
    if len(sides) != 4:
        raise ValueError("margin must be a number or [left, top, right, bottom]")
    for name, value in zip(("lIns", "tIns", "rIns", "bIns"), sides):
        node.set(name, str(_emu(_num(value, "margin", 0, 500))))
    node.set("wrap", "square")
    node.set("anchor", _pick(props.get("valign", valign), VALIGN, "valign"))
    _sub(node, "a:noAutofit")


# --- Elements --------------------------------------------------------------------------------------------


def _box(raw: dict[str, Any], negative: bool = False) -> list[float]:
    missing = [k for k in ("left", "top", "width", "height") if raw.get(k) is None]
    if missing:
        raise ValueError(f"needs {', '.join(missing)} (points)")
    low = None if negative else 0.1
    return [_num(raw["left"], "left"), _num(raw["top"], "top"), _num(raw["width"], "width", low), _num(raw["height"], "height", low)]


def _outline(parent: Any, tag: str, props: dict[str, Any], look: _Look, width: float = 1.0) -> Any:
    colour = props.get("line_color")
    node = _sub(parent, tag, w=_emu(_num(props.get("line_width", width), "line_width", 0, 100)))
    if colour is None or str(colour).lower() == "none":
        _sub(node, "a:noFill")
        return node
    look.fill(node, colour)
    if props.get("line_dash"):
        _sub(node, "a:prstDash", val=_pick(props["line_dash"], DASH, "line_dash"))
    return node


def _shadow(parent: Any, value: Any) -> None:
    if not value:
        return
    spec = _known(value if isinstance(value, dict) else {}, {"blur", "offset", "opacity"}, "shadow")
    node = _sub(
        _sub(parent, "a:effectLst"), "a:outerShdw",
        blurRad=_emu(_num(spec.get("blur", 8), "blur", 0, 100)), dist=_emu(_num(spec.get("offset", 2), "offset", 0, 100)),
        dir=5400000, algn="t", rotWithShape=0,
    )  # fmt: skip
    _sub(_sub(node, "a:srgbClr", val="000000"), "a:alpha", val=int(_num(spec.get("opacity", 18), "opacity", 0, 100) * 1000))


def _bare(sh: Any) -> Any:
    """The shape's spPr with its geometry only; the library's own style adds a shadow and an outline."""
    style = sh._element.find(qn("p:style"))
    if style is not None:
        sh._element.remove(style)
    props = sh._element.spPr
    for child in list(props):
        if child.tag not in (qn("a:xfrm"), qn("a:prstGeom")):
            props.remove(child)
    return props


def _round(sh: Any, radius: Any, width: float, height: float) -> None:
    if radius is not None:
        sh.adjustments[0] = min(0.5, _num(radius, "radius", 0, 1000) / min(width, height))


class _Slide:
    def __init__(self, slide: Any, look: _Look, base: Path) -> None:
        self.slide, self.look, self.base, self.part = slide, look, base, slide.part

    def add(self, raw: Any) -> None:
        if not isinstance(raw, dict) or raw.get("type") not in KEYS:
            raise ValueError(f"needs a `type`: {', '.join(KEYS)}")
        kind = raw["type"]
        _known(raw, KEYS[kind], f"a {kind} element")
        sh = getattr(self, "_" + kind)(raw)
        if sh is None:
            return
        if raw.get("name"):
            sh.name = str(raw["name"])
        if raw.get("alt_text"):
            sh._element.xpath(".//p:cNvPr")[0].set("descr", str(raw["alt_text"]))
        if raw.get("rotation"):
            sh.rotation = _num(raw["rotation"], "rotation", -360, 360)

    def _drawn(self, props: dict[str, Any], box: list[float], shape: int, fill: Any) -> Any:
        sh = self.slide.shapes.add_shape(MSO_SHAPE(shape), *(_emu(v) for v in box))
        if shape == SHAPES["rounded_rectangle"]:
            _round(sh, props.get("radius", 10), box[2], box[3])
        spare = _bare(sh)
        opacity = _num(props["opacity"], "opacity", 0, 100) if props.get("opacity") is not None else None
        self.look.fill(spare, fill, opacity)
        _outline(spare, "a:ln", props, self.look)
        _shadow(spare, props.get("shadow"))
        return sh

    def _shape_number(self, props: dict[str, Any]) -> int:
        if props.get("shape"):
            return _pick(props["shape"], SHAPES, "shape")
        return SHAPES["rounded_rectangle" if props.get("radius") else "rectangle"]

    def _text(self, raw: dict[str, Any]) -> Any:
        props = self.look.styled(raw)
        box = _box(props)
        if not _paragraphs(props):
            raise ValueError("a text element needs text, runs or paragraphs")
        plain = not (props.get("fill") or props.get("line_color") or props.get("shadow"))
        if plain:
            sh = self.slide.shapes.add_textbox(*(_emu(v) for v in box))
        else:
            sh = self._drawn(props, box, self._shape_number(props), props.get("fill") or "none")
        self._write(sh, props, 0 if plain else 8, "top", "left")
        return sh

    def _shape(self, raw: dict[str, Any]) -> Any:
        props = self.look.styled(raw)
        box = _box(props)
        sh = self._drawn(props, box, self._shape_number(props), props.get("fill") or "accent1")
        self._write(sh, {"fill": "accent1", **props}, 8, "middle", "center")
        return sh

    def _write(self, sh: Any, props: dict[str, Any], margin: float, valign: str, alignment: str, paragraphs: Any = None) -> None:
        fill = props.get("fill")
        colour = self.look.on(fill) if fill and str(fill).lower() != "none" else "text1"
        body = sh._element.txBody
        _set_body(body, props, margin, valign)
        _write_text(body, {"font_size": 16, "color": colour, "alignment": alignment, **props}, self.look, self.part, paragraphs)

    def _line(self, raw: dict[str, Any]) -> Any:
        x, y, w, h = _box(raw, negative=True)
        sh = self.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, _emu(x), _emu(y), _emu(x + w), _emu(y + h))
        node = _outline(_bare(sh), "a:ln", {"line_color": "text2", **raw}, self.look, 1.5)
        ends = {"none": (), "end": ("a:tailEnd",), "begin": ("a:headEnd",), "both": ("a:headEnd", "a:tailEnd")}
        for tag in _pick(raw.get("arrow", "none"), ends, "arrow"):
            _sub(node, tag, type="triangle")
        return sh

    def _picture_source(self, value: Any) -> tuple[Any, float, float]:
        """(file or bytes, width, height), turned upright and in a format and size fit for a slide."""
        text = str(value or "").strip()
        near = (self.base / text).resolve() if text and not Path(text).is_absolute() else None
        if near and not near.is_file() and Path(text).parts[0].lower() not in ("uploads", "workspace"):
            raise FileNotFoundError(f"There is no {near}. A relative path starts at the folder of the .json, or else of the .pptx")
        file = safe_resolve_path(str(near) if near and near.is_file() else text, must_exist=True)
        try:
            with Image.open(file) as picture:
                turned = picture.getexif().get(0x0112, 1) != 1
                if picture.format in ("PNG", "JPEG", "GIF", "BMP") and not turned and max(picture.size) <= MAX_PIXELS:
                    return str(file), *picture.size
                jpeg = picture.format == "JPEG"
                picture = ImageOps.exif_transpose(picture)
                picture.thumbnail((MAX_PIXELS, MAX_PIXELS))
                out = io.BytesIO()
                if jpeg:
                    picture.convert("RGB").save(out, "JPEG", quality=88)
                else:
                    picture.save(out, "PNG")
                out.seek(0)
                return out, *picture.size
        except OSError as exc:
            raise ValueError(f"{file.name} is not a picture that can be used here (PNG, JPG, GIF, BMP, TIFF, WebP)") from exc

    def _image(self, raw: dict[str, Any]) -> Any:
        x, y, w, h = _box(raw)
        source, wide, high = self._picture_source(raw.get("image"))
        fit = _pick(raw.get("fit", "cover"), ("cover", "contain", "stretch"), "fit")
        crop = (0.0, 0.0)
        if fit == "contain":
            scale = min(w / wide, h / high)
            x, y, w, h = x + (w - wide * scale) / 2, y + (h - high * scale) / 2, wide * scale, high * scale
        elif fit == "cover":
            scale = max(w / wide, h / high)
            crop = ((1 - w / (wide * scale)) / 2, (1 - h / (high * scale)) / 2)
        sh = self.slide.shapes.add_picture(source, *(_emu(v) for v in (x, y, w, h)))
        sh.crop_left = sh.crop_right = max(0.0, crop[0])
        sh.crop_top = sh.crop_bottom = max(0.0, crop[1])
        shape = _pick(raw["shape"], SHAPES, "shape") if raw.get("shape") else SHAPES["rounded_rectangle"] if raw.get("radius") else 1
        if shape != 1:
            sh.auto_shape_type = MSO_SHAPE(shape)
            if shape == SHAPES["rounded_rectangle"]:
                guides = sh._element.spPr.find(qn("a:prstGeom")).get_or_add_avLst()
                amount = min(0.5, _num(raw.get("radius", 10), "radius", 0, 1000) / min(w, h))
                _sub(guides, "a:gd", name="adj", fmla=f"val {int(amount * 100000)}")
        spare = sh._element.spPr
        if raw.get("line_color"):
            _outline(spare, "a:ln", raw, self.look)
        _shadow(spare, raw.get("shadow"))
        return sh

    def _table(self, raw: dict[str, Any]) -> Any:
        props = self.look.styled(raw)
        x, y, w, h = _box(props)
        data = props.get("data")
        if not isinstance(data, list) or not data or not all(isinstance(r, list) and r for r in data):
            raise ValueError("a table needs `data`: a list of rows, each a list of cells")
        rows, cols = len(data), max(sum(int(c.get("colspan", 1)) if isinstance(c, dict) else 1 for c in r) for r in data)
        frame = self.slide.shapes.add_table(rows, cols, *(_emu(v) for v in (x, y, w, h)))
        table = frame.table
        marks = table._tbl.tblPr
        for name in ("firstRow", "bandRow"):
            marks.attrib.pop(name, None)
        header = props.get("header", True)
        if header:
            marks.set("firstRow", "1")
        marks.find(qn("a:tableStyleId")).text = PLAIN_TABLE
        weights = props.get("col_widths") or [1] * cols
        if not isinstance(weights, list) or len(weights) != cols:
            raise ValueError(f"col_widths needs {cols} numbers, one for each column")
        weights = [_num(v, "col_widths", 0.01) for v in weights]
        for column, weight in zip(table.columns, weights):
            column.width = _emu(w * weight / sum(weights))
        for row in table.rows:
            row.height = _emu(h / rows)
        header_fill = props.get("header_fill", "accent1")
        taken: set[tuple[int, int]] = set()
        for r, cells in enumerate(data):
            c = 0
            for raw_cell in cells:
                while (r, c) in taken:
                    c += 1
                cell = _known(raw_cell if isinstance(raw_cell, dict) else {"text": "" if raw_cell is None else str(raw_cell)}, CELL, f"cell [{r}][{c}]")
                down, across = int(_num(cell.get("rowspan", 1), "rowspan", 1)), int(_num(cell.get("colspan", 1), "colspan", 1))
                if r + down > rows or c + across > cols:
                    raise ValueError(f"cell [{r}][{c}] reaches outside the table")
                spot = table.cell(r, c)
                if down > 1 or across > 1:
                    spot.merge(table.cell(r + down - 1, c + across - 1))
                taken |= {(i, j) for i in range(r, r + down) for j in range(c, c + across)}
                top = bool(header) and r == 0
                fill = cell.get("fill") or (header_fill if top else props.get("zebra") if (r - bool(header)) % 2 else None) or "none"
                self._cell(spot._tc, cell, props, fill, top)
                c += across
        return frame

    def _cell(self, tc: Any, cell: dict[str, Any], props: dict[str, Any], fill: Any, top: bool) -> None:
        look = self.look
        colour = props.get("header_color") if top else props.get("color")
        if colour is None:
            colour = look.on(fill) if str(fill).lower() != "none" else "text1"
        base = {k: v for k, v in props.items() if k in FONT or k == "alignment"}
        base = {"font_size": 14, **base, "color": colour, **({"bold": True} if top else {})}
        _write_text(tc.get_or_add_txBody(), {**base, **cell}, look, self.part)
        node = tc.get_or_add_tcPr()
        for child in list(node):
            node.remove(child)
        margin = props.get("margin", 6)
        for name, value in zip(("marL", "marT", "marR", "marB"), margin if isinstance(margin, list) else [margin, 3, margin, 3]):
            node.set(name, str(_emu(_num(value, "margin", 0, 200))))
        node.set("anchor", _pick(cell.get("valign", "middle"), VALIGN, "valign"))
        for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
            colour = props.get("line_color", "background1-15") if tag in ("a:lnT", "a:lnB") else "none"
            _outline(node, tag, {"line_color": colour}, look, 0.75)
        look.fill(node, fill)

    def _chart(self, raw: dict[str, Any]) -> Any:
        kind = _pick(raw.get("chart_type", "column"), CHARTS, "chart_type")
        names, series = raw.get("categories"), raw.get("series")
        if not isinstance(names, list) or not names or not isinstance(series, list) or not series:
            raise ValueError("a chart needs `categories` and `series`: [{name, values}]")
        data = CategoryChartData(number_format=str(raw.get("number_format") or "General"))
        data.categories = [str(n) for n in names]
        for n, s in enumerate(series):
            _known(s, {"name", "values"}, f"series[{n}]")
            values = s.get("values")
            if not isinstance(values, list) or len(values) != len(names):
                raise ValueError(f"series[{n}] needs {len(names)} values, one for each category")
            data.add_series(str(s.get("name", f"Series {n + 1}")), [None if v is None else _num(v, "value") for v in values])
        frame = self.slide.shapes.add_chart(kind, *(_emu(v) for v in _box(raw)), data)
        chart = frame.chart
        round_one = kind in (XL_CHART_TYPE.PIE, XL_CHART_TYPE.DOUGHNUT)
        chart.font.size = Pt(_num(raw.get("font_size", 12), "font_size", 4, 100))
        self._ink(chart.font._rPr, raw.get("color", "text2"))
        chart.has_title = bool(raw.get("title"))
        if raw.get("title"):
            chart.chart_title.text_frame.text = str(raw["title"])
        chart.has_legend = bool(raw.get("legend", len(series) > 1 or round_one))
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
        colours = raw.get("colors") or [f"accent{n}" for n in range(1, 7)]
        plot = chart.plots[0]
        if raw.get("labels", round_one):
            plot.has_data_labels = True
            plot.data_labels.show_value = True
            plot.data_labels.number_format = str(raw.get("number_format") or "General")
            plot.data_labels.number_format_is_linked = False
            if kind == XL_CHART_TYPE.PIE:
                plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
            elif round_one:  # the numbers stand on the ring
                self._ink(plot.data_labels.font._rPr, self.look.on(colours[0]))
        for n, s in enumerate(plot.series):
            parts = [s.points[i] for i in range(len(names))] if round_one else [s]
            for i, part in enumerate(parts):
                colour = colours[(i if round_one else n) % len(colours)]
                node = part.format.fill._xPr if kind != XL_CHART_TYPE.LINE_MARKERS else None
                if node is not None:
                    part.format.fill.solid()
                    self._ink(node, colour)
                else:
                    s.format.line.width = Pt(2.5)
                    self._ink(s.format.line._ln, colour)
                    s.marker.format.fill.solid()
                    self._ink(s.marker.format.fill._xPr, colour)
                    s.smooth = False
        if not round_one:
            axis, across = chart.value_axis, chart.category_axis
            plot_gap = kind not in (XL_CHART_TYPE.LINE_MARKERS, XL_CHART_TYPE.AREA)
            if plot_gap:
                plot.gap_width = 60
            across.format.line.width = Pt(0.75)
            self._ink(across.format.line._ln, "background1-25")
            across.has_major_gridlines = False
            axis.visible = bool(raw.get("axis", True))
            axis.has_major_gridlines = axis.visible
            if axis.visible:
                axis.format.line.fill.background()
                axis.major_gridlines.format.line.width = Pt(0.5)
                self._ink(axis.major_gridlines.format.line._ln, "background1-15")
        return frame

    def _ink(self, node: Any, colour: Any) -> None:
        """Replace the fill of a run or line properties element, in its proper first place."""
        for tag in ("a:noFill", "a:solidFill", "a:gradFill"):
            for old in node.findall(qn(tag)):
                node.remove(old)
        self.look.fill(node, colour)
        new = node[-1]
        after = node.find(qn("a:ln"))  # chart text keeps an outline before its fill
        node.remove(new)
        node.insert(0 if after is None or node.tag == qn("c:spPr") else list(node).index(after) + 1, new)

    def _cards(self, raw: dict[str, Any]) -> None:
        props = {k: v for k, v in self.look.styled(raw).items() if k not in COMMON}
        x, y, w, h = _box(props)
        items = props.get("items")
        if not isinstance(items, list) or not items:
            raise ValueError("cards need `items`: [{title, text}]")
        columns = int(_num(props.get("columns") or min(len(items), 4 if len(items) % 3 else 3), "columns", 1, 12))
        gap = _num(props.get("gap", 16), "gap", 0, 200)
        rows = -(-len(items) // columns)
        wide, high = (w - gap * (columns - 1)) / columns, (h - gap * (rows - 1)) / rows
        if wide < 20 or high < 20:
            raise ValueError("these cards do not fit into that space")
        head = {"font_size": 18, "bold": True, "space_after": 6, **self.look.styles.get("card_title", {}), **_known(props.get("title_style") or {}, FONT | PARAGRAPH, "title_style")}
        shared = {k: v for k, v in props.items() if k in STYLE}
        shared = {"radius": 10, "font_size": 14, "line_spacing": 1.15, "margin": 16, **shared}
        for n, item in enumerate(items):
            _known(item, CARD, f"items[{n}]")
            box = [x + n % columns * (wide + gap), y + n // columns * (high + gap), wide, high]
            fill = item.get("fill") or props.get("fill") or "background2"
            words = [{**head, "text": str(item["title"])}] if item.get("title") else []
            words += _paragraphs({k: item[k] for k in WORDS if k in item})
            sh = self._drawn({"shadow": None, **shared}, box, SHAPES["rounded_rectangle"], fill)
            sh.name = f"Card {n + 1}" + (f": {item['title']}" if item.get("title") else "")
            accent = item.get("accent") or props.get("accent")
            margin = shared["margin"]
            sides = list(margin) if isinstance(margin, list) and len(margin) == 4 else [margin] * 4
            if accent and str(accent).lower() != "none":
                bar = self._drawn({}, [box[0] + sides[0], box[1] + sides[1], 32, 4], 1, accent)
                bar.name = f"Card {n + 1} accent"
                sides[1] += 14
            self._write(sh, {**shared, "fill": fill, "margin": sides}, 16, "top", "left", words)


# --- The deck --------------------------------------------------------------------------------------------


def _blank(look: _Look, width: float, height: float) -> Any:
    """An empty presentation of this size whose theme carries the deck's colours and fonts."""
    deck = Presentation()
    across, down = _emu(width) / deck.slide_width, _emu(height) / deck.slide_height
    deck.slide_width, deck.slide_height = _emu(width), _emu(height)
    master = deck.slide_master
    for shapes in (master.shapes, *(layout.shapes for layout in master.slide_layouts)):
        for sh in shapes:
            if sh._element.xpath("./p:spPr/a:xfrm"):
                sh.left, sh.top, sh.width, sh.height = int(sh.left * across), int(sh.top * down), int(sh.width * across), int(sh.height * down)
    part = master.part.part_related_by(RT.THEME)
    theme = etree.fromstring(part.blob)
    for role, value in look.theme.items():
        slot = theme.find(f".//{qn('a:clrScheme')}/{qn('a:' + _SLOTS.get(role, role))}")
        for child in list(slot):
            slot.remove(child)
        _sub(slot, "a:srgbClr", val=value[1:])
    for font in theme.iter(qn("a:majorFont"), qn("a:minorFont")):
        font.find(qn("a:latin")).set("typeface", look.en)
        font.find(qn("a:ea")).set("typeface", look.zh)
        for script in font.findall(qn("a:font")):  # these would win over the font asked for
            if script.get("script") in ("Hant", "Hans"):
                script.set("typeface", look.zh)
    part._blob = etree.tostring(theme, xml_declaration=True, encoding="UTF-8", standalone=True)
    return deck


def build(spec: Any, base: Path) -> Any:
    """The presentation in memory. All mistakes are collected first, each with its place in the description."""
    _known(spec, SPEC, "The description")
    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        raise ValueError("`slides` must be a non-empty list")
    size = spec.get("size", "16:9")
    width, height = (
        [_num(v, "size", 72, 4000) for v in size] if isinstance(size, list) and len(size) == 2 else _pick(size, SIZES, "size")
    )
    look = _Look(spec)
    deck = _blank(look, width, height)
    problems: list[str] = []

    def attempt(where: str, fn: Callable[[], Any]) -> None:
        try:
            fn()
        except (ValueError, TypeError, FileNotFoundError) as exc:
            problems.append(f"{where}: {exc}")

    def one(n: int, raw: Any) -> None:
        _known(raw, SLIDE, "a slide")
        titled = raw.get("title") is not None
        slide = deck.slides.add_slide(deck.slide_layouts[5 if titled else 6])
        canvas = _Slide(slide, look, base)
        if raw.get("background") is not None:
            attempt(f"slides[{n}].background", lambda: background(canvas, raw["background"]))
        if raw.get("repeat", True):
            for i, element in enumerate(spec.get("repeat") or []):
                attempt(f"repeat[{i}]", lambda e=element: canvas.add(e))
        if titled:
            attempt(f"slides[{n}].title", lambda: title(canvas, raw["title"]))
        for i, element in enumerate(raw.get("elements") or []):
            kind = element.get("type", "?") if isinstance(element, dict) else "?"
            attempt(f"slides[{n}].elements[{i}] ({kind})", lambda e=element: canvas.add(e))
        if raw.get("notes"):
            slide.notes_slide.notes_text_frame.text = str(raw["notes"])

    def background(canvas: _Slide, value: Any) -> None:
        if isinstance(value, str) and re.search(r"\.\w{3,4}$", value):
            canvas.add({"type": "image", "image": value, "left": 0, "top": 0, "width": width, "height": height, "name": "Background"})
            return
        node = canvas.slide._element.cSld.get_or_add_bgPr()
        for child in list(node):
            node.remove(child)
        look.fill(node, value)
        _sub(node, "a:effectLst")

    def title(canvas: _Slide, value: Any) -> None:
        value = value if isinstance(value, dict) else {"text": str(value)}
        _known(value, BOX | WORDS | STYLE | {"style"}, "title")
        props = look.styled(value, "title")
        # `title` in styles cannot hold a place, so a deck with its own sets it on each slide.
        place = {"left": 48, "top": 28, "width": width - 96, "height": 52, **{k: props[k] for k in BOX if props.get(k) is not None}}
        sh = canvas.slide.shapes.title
        sh.left, sh.top, sh.width, sh.height = (_emu(v) for v in _box(place))
        canvas.slide.shapes._spTree.append(sh._element)  # above the repeated elements
        canvas._write(sh, {"font_size": 28, "bold": True, **props}, 0, "middle", "left")

    for n, raw in enumerate(slides):
        attempt(f"slides[{n}]", lambda n=n, raw=raw: one(n, raw))
    if problems:
        unique = list(dict.fromkeys(problems))
        more = f"\n... and {len(unique) - 25} more" if len(unique) > 25 else ""
        raise ValueError(f"{len(unique)} problem(s), nothing was written:\n" + "\n".join(unique[:25]) + more)
    deck.core_properties.last_modified_by = MADE_HERE
    deck.core_properties.author = ""
    deck.core_properties.title = _first_title(slides)
    return deck


def _first_title(slides: list[Any]) -> str:
    title = slides[0].get("title")
    words = title.get("text") if isinstance(title, dict) else title
    return str(words or "").split("\n")[0][:200]


def _load(spec: Any, spec_path: str | None) -> tuple[Any, Path | None]:
    if (spec is None) == (not spec_path):
        raise ValueError("Pass either `spec` or `spec_path`")
    if spec_path:
        file = user_path(spec_path, must_exist=True)
        if file.suffix.lower() != ".json":
            raise ValueError(f"spec_path must be a .json file, got {file.name}")
        spec, source = file.read_text(encoding="utf-8-sig"), file
    else:
        source = None
    if isinstance(spec, str):  # some models send objects as text
        try:
            spec = json.loads(spec)
        except json.JSONDecodeError as exc:
            raise ValueError(f"The description is not valid JSON: {exc}") from None
    return spec, source


def _untouched(file: Path) -> bool:
    """Written here and not saved by anyone since, so writing it again loses nobody's work."""
    try:
        return Presentation(str(file)).core_properties.last_modified_by == MADE_HERE
    except Exception:
        return False


def _find_open(file: Path) -> tuple[Any, Any]:
    app = get_active_app("PowerPoint.Application")
    for pres in app.Presentations if app else ():
        if str(pres.FullName).lower() == str(file).lower():
            return app, pres
    return app, None


def _close_for_update(file: Path) -> int | None:
    """Close the old version if PowerPoint shows it; returns the slide it was on."""
    _app, pres = _find_open(file)
    if pres is None:
        return None
    if not pres.Saved:
        raise PermissionError(f"{file.name} is open in PowerPoint with unsaved changes; nothing was written. Ask the user to save or close it, or write to another name.")
    try:
        slide = int(pres.Windows(1).View.Slide.SlideIndex)
    except Exception:
        slide = 1
    pres.Close()
    return slide


def _show(file: Path, slide: int) -> None:
    from .common import get_or_launch_app

    app, _ = get_or_launch_app("PowerPoint.Application")
    app.Visible = -1
    pres = _find_open(file)[1] or app.Presentations.Open(str(file))
    try:
        pres.Windows(1).View.GotoSlide(min(slide, int(pres.Slides.Count)))
    except Exception:
        pass


def _look_at(path: str) -> dict[str, Any]:
    with powerpoint._deck(path, None):  # both find it open, so PowerPoint starts and loads it once
        report = powerpoint._ppt_verify_slides_sync(path=path)
        picture = powerpoint._ppt_screenshot_sync(path=path, overview=True)
    return {"issues": report["issues"][:40], "issue_count": report["issue_count"], "images": picture["images"]}


def ppt_create_deck(
    path: str,
    spec: Any = None,
    spec_path: str | None = None,
    overwrite: bool = False,
    open: bool = False,  # noqa: A002
    check: bool = True,
) -> dict[str, Any]:
    started = time.monotonic()
    description, source = _load(spec, spec_path)
    if source and not Path(path).is_absolute() and Path(path).parts[0].lower() not in ("uploads", "workspace"):
        path = str(source.parent / path)
    dest = user_path(path)
    if dest.suffix.lower() != ".pptx":
        if dest.suffix.lower() in (".ppt", ".pptm", ".pdf", ".potx"):
            raise ValueError(f"This writes a .pptx file, not {dest.suffix}")
        dest = dest.with_name(dest.name + ".pptx")
    if dest.exists() and not overwrite and not _untouched(dest):
        raise FileExistsError(
            f"{dest} already exists and was not made here, or was edited in PowerPoint since; nothing was written. "
            "Pick another name, or pass overwrite=true if the user agrees to lose that version."
        )
    deck = build(description, source.parent if source else dest.parent)

    dest.parent.mkdir(parents=True, exist_ok=True)
    handle, draft = tempfile.mkstemp(suffix=".pptx", dir=dest.parent, prefix="~")
    os.close(handle)
    try:
        deck.save(draft)
        shown = run_com(_close_for_update, dest) if dest.exists() else None
        try:
            os.replace(draft, dest)
        except PermissionError as exc:
            raise PermissionError(f"{dest} cannot be replaced; it is open in another program") from exc
    finally:
        Path(draft).unlink(missing_ok=True)
    out: dict[str, Any] = {"path": str(dest), "slides": len(deck.slides), "write_seconds": round(time.monotonic() - started, 1)}

    if open or shown:
        run_com(_show, dest, shown or 1, timeout=60.0)
        out["open_in_powerpoint"] = True
    if check:
        try:
            out.update(run_com(_look_at, str(dest), timeout=180.0))
        except Exception as exc:  # the file is written; only the look at it failed
            out["not_checked"] = f"{exc}"[:400]
    return out


_ELEMENTS = """All lengths are points; a 16:9 slide is 960 x 540. Order = z-order. Every element: type, left, top, width, height, name, alt_text, style.
text / shape: text (\\n splits paragraphs) | runs [{text, bold, color, link...}] | paragraphs [string or {text|runs, bullet: true|"number", level, space_after, ...}]; font_size, bold, italic, underline, color, font_zh, font_en, link; alignment, line_spacing (1.2), space_before/after; valign top|middle|bottom, margin (n or [l,t,r,b]); fill (colour, "none" or {from,to,angle}), opacity 0-100, line_color, line_width, line_dash, radius, shadow (true or {blur,offset,opacity}), rotation. shape adds shape: """ + "|".join(SHAPES) + """.
line: width/height may be 0 or negative; line_color, line_width, line_dash, arrow none|end|begin|both.
image: image (path; relative to the .json or the .pptx), fit cover|contain|stretch, radius, shape, shadow.
table: data [[cell]], cell = string or {text, fill, color, bold, alignment, colspan, rowspan}; col_widths (weights), header (true), header_fill, header_color, zebra (colour), line_color, font_size.
chart: chart_type """ + "|".join(CHARTS) + """; categories, series [{name, values}], title, colors, legend, labels, axis, number_format, font_size.
cards: equal boxes in a grid. items [{title, text|paragraphs, fill, accent}], columns, gap, fill, accent (small bar), radius, shadow, font_size, margin, title_style {font_size, color...}."""

SCHEMAS = [
    tool(
        "ppt_create_deck",
        "Make a whole new presentation in one call: writes an editable .pptx from a JSON description in about a second, without "
        "opening PowerPoint, then returns layout problems and one picture of all slides. Best way to a deck of several slides, "
        "above all with cards, tables and exact positions. For more than a few slides write the description to a .json file and pass "
        "spec_path; to change the deck, edit that file and call again. Several agents may do this at the same time. "
        "To edit an existing deck use the other ppt_ tools.",
        {
            "path": {"type": "string", "description": "The .pptx to write: full path, or a name next to spec_path."},
            "spec_path": {"type": "string", "description": "Full path of a .json file with the description."},
            "spec": {
                "type": "object",
                "description": "The description itself, for a short deck.",
                "properties": {
                    "size": {"description": "16:9 (default), 4:3, a4 or [width, height] in points."},
                    "fonts": {"type": "object", "description": "{zh, en}; default Microsoft JhengHei, Segoe UI."},
                    "colors": {
                        "type": "object",
                        "description": "Theme: text1, background1, text2, background2, accent1..accent6, plus names of your own. "
                        "Everywhere a colour is a hex value or one of these; accent1+40 is lighter, accent1-25 darker.",
                    },
                    "styles": {
                        "type": "object",
                        "description": "Named sets of text and shape properties, used as style: name. `default`, `title` and `card_title` apply by themselves.",
                    },
                    "repeat": {"type": "array", "items": {"type": "object"}, "description": "Elements on every slide, behind the rest: bands, logo, footer. {page} in a text is the slide number."},
                    "slides": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "title": {"description": "String, or a text element without type. Default place: top, 48 from the left, 28 from the top, 52 high."},
                                "background": {"description": "Colour, {from,to,angle} or picture path."},
                                "elements": {"type": "array", "items": {"type": "object"}, "description": _ELEMENTS},
                                "notes": {"type": "string"},
                                "repeat": {"type": "boolean", "description": "false: without the repeated elements"},
                            },
                        },
                    },
                },
            },
            "overwrite": {"type": "boolean", "default": False, "description": "Needed only to replace a file that was not made here or was edited since."},
            "open": {"type": "boolean", "default": False, "description": "Show it in PowerPoint. A deck that is already open there is updated by itself."},
            "check": {"type": "boolean", "default": True, "description": "Look for layout problems and return the picture."},
        },
        ["path"],
    )
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {"ppt_create_deck": ppt_create_deck}
READ_ONLY: set[str] = set()
