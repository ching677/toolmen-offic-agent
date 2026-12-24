"""Write a whole .pptx from one JSON description, without PowerPoint: fast, repeatable, and safe to run in parallel."""

from __future__ import annotations

import copy
import difflib
import hashlib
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
from pptx.chart.data import BubbleChartData, CategoryChartData, XyChartData
from pptx.chart.datalabel import DataLabels
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.util import Pt

from ..com_worker import run_com
from ..config import safe_resolve_path
from . import deck_parts, powerpoint, ppt_icons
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
    "percent_column": XL_CHART_TYPE.COLUMN_STACKED_100, "percent_bar": XL_CHART_TYPE.BAR_STACKED_100,
    "stacked_area": XL_CHART_TYPE.AREA_STACKED, "radar": XL_CHART_TYPE.RADAR_MARKERS, "filled_radar": XL_CHART_TYPE.RADAR_FILLED,
    "scatter": XL_CHART_TYPE.XY_SCATTER, "scatter_line": XL_CHART_TYPE.XY_SCATTER_LINES, "bubble": XL_CHART_TYPE.BUBBLE,
}  # fmt: skip
LEGENDS = {
    "bottom": XL_LEGEND_POSITION.BOTTOM, "top": XL_LEGEND_POSITION.TOP, "left": XL_LEGEND_POSITION.LEFT,
    "right": XL_LEGEND_POSITION.RIGHT,
}  # fmt: skip
ALL_SHAPES = {**{m.name.lower(): m.value for m in MSO_SHAPE}, **SHAPES}
# Adjustments that are angles; all others are parts of the shape's size.
_ANGLES = {"arc": {0, 1}, "pie": {0, 1}, "chord": {0, 1}, "block_arc": {0, 1}} | dict.fromkeys(
    ("circular_arrow", "left_circular_arrow", "left_right_circular_arrow"), {1, 2, 3}
)
PATTERNS = (
    "pct5 pct10 pct20 pct25 pct30 pct40 pct50 pct60 pct70 pct75 pct80 pct90 horz vert ltHorz ltVert dkHorz dkVert narHorz narVert "
    "dashHorz dashVert cross dnDiag upDiag ltDnDiag ltUpDiag dkDnDiag dkUpDiag wdDnDiag wdUpDiag dashDnDiag dashUpDiag diagCross "
    "smCheck lgCheck smGrid lgGrid dotGrid smConfetti lgConfetti horzBrick diagBrick solidDmnd openDmnd dotDmnd plaid sphere weave "
    "divot shingle wave trellis zigZag"
).split()
MAX_PIXELS = 2600
PLAIN_TABLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"

FONT = {
    "font_size", "bold", "italic", "underline", "strike", "color", "font_zh", "font_en", "link", "letter_spacing", "baseline",
    "highlight", "text_opacity", "text_outline", "text_shadow", "text_glow",
}  # fmt: skip
PARAGRAPH = {"alignment", "bullet", "bullet_color", "level", "space_before", "space_after", "line_spacing"}
WORDS = {"text", "runs", "paragraphs"}
BODY = {"valign", "margin", "vertical", "text_columns"}
BOX = {"left", "top", "width", "height"}
COMMON = {"type", "name", "alt_text", "style", "rotation", "go"}
LINE = {"line_color", "line_width", "line_dash"}
EFFECTS = {"shadow", "glow", "reflection", "soft_edge"}
FLIP = {"flip_h", "flip_v"}
FORM = {"shape", "adjust"}
ENDS = {"arrow", "arrow_type"}
LOOK = LINE | EFFECTS | {"fill", "opacity", "radius"}
STYLE = FONT | PARAGRAPH | BODY | LOOK
CARD = {"title", "fill", "accent"} | WORDS
KEYS = {
    "text": COMMON | BOX | WORDS | STYLE | FORM | FLIP,
    "shape": COMMON | BOX | WORDS | STYLE | FORM | FLIP,
    "path": COMMON | BOX | WORDS | STYLE | FLIP | {"d", "view"},
    "line": COMMON | BOX | LINE | ENDS | EFFECTS,
    "connector": COMMON | LINE | ENDS | {"from", "to", "from_side", "to_side", "kind"},
    "image": COMMON | BOX | FORM | FLIP | LINE | EFFECTS
    | {"image", "svg", "color", "fit", "crop", "radius", "opacity", "grayscale", "duotone", "brightness", "contrast"},
    "icon": COMMON | EFFECTS | FLIP | {"icon", "left", "top", "size", "color", "filled", "opacity"},
    "table": COMMON | BOX | FONT
    | {"data", "col_widths", "row_heights", "header", "header_fill", "header_color", "zebra", "lines", "line_color", "line_width", "alignment", "margin"},
    "chart": COMMON | BOX
    | {"chart_type", "categories", "series", "title", "colors", "point_colors", "legend", "labels", "label_color", "axis", "axis_min", "axis_max",
       "axis_titles", "axis_format", "grid", "gap", "smooth", "line_width", "hole", "reverse", "number_format", "font_size", "color"},
    "cards": COMMON | BOX | STYLE | {"items", "columns", "gap", "accent", "title_style"},
    "group": COMMON | {"left", "top", "elements"},
    "component": COMMON | {"use", "left", "top", "items", "values", "columns", "gap"},
}  # fmt: skip
COMPONENT = {"width", "height", "values", "elements"}
CELL = {"text", "runs", "paragraphs", "fill", "colspan", "rowspan", "valign", "alignment"} | FONT
SPEC = {"size", "fonts", "colors", "styles", "components", "transition", "repeat", "slides"}
SLIDE = {"title", "background", "elements", "notes", "repeat", "transition"}
MAX_SHAPES = 1500  # on one slide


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


def _shape_number(value: Any) -> int:
    key = re.sub(r"[\s-]+", "_", str(value).strip().lower())
    if key not in ALL_SHAPES:
        near = difflib.get_close_matches(key, ALL_SHAPES, 4, 0.5)
        raise ValueError(f"There is no shape {value!r}; {'close to it: ' + ', '.join(near) if near else 'use the English names of PowerPoint, such as ' + ', '.join(SHAPES)}")
    return ALL_SHAPES[key]


def _percent(value: Any, label: str) -> int:
    return int(_num(value, label, 0, 100) * 1000)


def _emu(points: float) -> int:
    return int(round(points * 12700))


class _Look:
    """The deck's colours, fonts, named styles and components. Each slide has a copy that can place pictures on it."""

    canvas: Any = None

    def __init__(self, spec: dict[str, Any]) -> None:
        self.drawings: dict[str, Any] = {}  # SVG files already in the deck
        self.components = {}
        for name, raw in _known(spec.get("components") or {}, set(spec.get("components") or {}), "components").items():
            part = _known(raw, COMPONENT, f"components.{name}")
            if not isinstance(part.get("elements"), list) or not part["elements"]:
                raise ValueError(f"components.{name} needs `elements`")
            self.components[str(name)] = part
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

    def hex(self, value: Any) -> str:
        bgr = self.bgr(value)
        return f"#{bgr & 255:02X}{bgr >> 8 & 255:02X}{bgr >> 16:02X}"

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

    def fill(self, parent: Any, value: Any, opacity: float | None = None, box: list[float] | None = None) -> None:
        """A colour, "none", a gradient, a pattern or a picture (cut to the proportions of `box`)."""
        if str(value).lower() == "none":
            _sub(parent, "a:noFill")
        elif not isinstance(value, dict):
            self.put(_sub(parent, "a:solidFill"), value, opacity)
        elif "image" in value:
            _known(value, {"image", "opacity"}, "a picture fill")
            if self.canvas is None:
                raise ValueError("a picture cannot be used here")
            self.canvas.picture_fill(parent, value["image"], value.get("opacity", opacity), box)
        elif "pattern" in value:
            _known(value, {"pattern", "color", "background"}, "a pattern fill")
            names = {n.lower(): n for n in PATTERNS}
            node = _sub(parent, "a:pattFill", prst=_pick(value["pattern"], names, "pattern"))
            self.put(_sub(node, "a:fgClr"), value.get("color", "text2"), opacity)
            self.put(_sub(node, "a:bgClr"), value.get("background", "background1"), opacity)
        else:
            self._gradient(parent, value, opacity)

    def _gradient(self, parent: Any, value: dict[str, Any], opacity: float | None) -> None:
        _known(value, {"from", "to", "stops", "angle", "radial"}, "a gradient")
        given = value.get("stops") or [value.get("from"), value.get("to")]
        if not isinstance(given, list) or not 2 <= len(given) <= 10:
            raise ValueError("a gradient needs `from` and `to`, or `stops`: 2 to 10 of {color, at, opacity}")
        stops = []
        for n, one in enumerate(given):
            one = _known(one if isinstance(one, dict) else {"color": one}, {"color", "at", "opacity"}, f"stops[{n}]")
            stops.append((_percent(one.get("at", 100 * n / (len(given) - 1)), "at"), one))
        node = _sub(parent, "a:gradFill", rotWithShape=1)
        holder = _sub(node, "a:gsLst")
        for place, one in sorted(stops, key=lambda s: s[0]):
            clear = one.get("opacity", opacity)
            self.put(_sub(holder, "a:gs", pos=place), one.get("color"), None if clear is None else _num(clear, "opacity", 0, 100))
        if centre := value.get("radial"):
            centre = [50, 50] if centre is True else centre
            if not isinstance(centre, list) or len(centre) != 2:
                raise ValueError("radial must be true or the centre as [x%, y%]")
            x, y = (_percent(v, "radial") for v in centre)
            _sub(_sub(node, "a:path", path="circle"), "a:fillToRect", l=x, t=y, r=100000 - x, b=100000 - y)
        else:
            _sub(node, "a:lin", ang=int(_num(value.get("angle", 90), "angle", 0, 360) * 60000), scaled=0)

    def on(self, fill: Any) -> str:
        """White or the text colour, whichever reads better on this fill."""
        if isinstance(fill, dict):
            if "image" in fill:
                return "background1"
            first = (fill.get("stops") or [fill.get("from")])[0]
            fill = fill.get("background", "background1") if "pattern" in fill else first.get("color") if isinstance(first, dict) else first
        under = _luminance(self.bgr(fill))
        light, dark = _luminance(self.bgr("background1")), _luminance(self.bgr("text1"))
        ratio = lambda c: (max(under, c) + 0.05) / (min(under, c) + 0.05)  # noqa: E731
        return "background1" if ratio(light) >= 3.5 or ratio(light) >= ratio(dark) else "text1"

    def effects(self, parent: Any, props: dict[str, Any], before: str = "") -> None:
        """Glow, shadow, reflection and soft edges, in the order the file format asks for."""
        wanted = {k: props.get(before + k) for k in EFFECTS}
        if not any(wanted.values()):
            return
        node = _sub(parent, "a:effectLst")
        if value := wanted["glow"]:
            spec = _known(value if isinstance(value, dict) else {} if value is True else {"color": value}, {"color", "size", "opacity"}, "glow")
            self.put(_sub(node, "a:glow", rad=_emu(_num(spec.get("size", 10), "size", 0, 150))), spec.get("color", "accent1"), _num(spec.get("opacity", 40), "opacity", 0, 100))
        if value := wanted["shadow"]:
            spec = _known(value if isinstance(value, dict) else {}, {"blur", "offset", "opacity", "angle", "color", "inner"}, "shadow")
            place = {
                "blurRad": _emu(_num(spec.get("blur", 8), "blur", 0, 100)), "dist": _emu(_num(spec.get("offset", 2), "offset", 0, 100)),
                "dir": int(_num(spec.get("angle", 90), "angle", 0, 360) * 60000) % 21600000,
            }  # fmt: skip
            tag, more = ("a:innerShdw", {}) if spec.get("inner") else ("a:outerShdw", {"algn": "ctr", "rotWithShape": 0})
            self.put(_sub(node, tag, **place, **more), spec.get("color", "#000000"), _num(spec.get("opacity", 18), "opacity", 0, 100))
        if value := wanted["reflection"]:
            spec = _known(value if isinstance(value, dict) else {}, {"opacity", "size", "offset"}, "reflection")
            _sub(
                node, "a:reflection", blurRad=6350, stA=_percent(spec.get("opacity", 40), "opacity"), endA=0,
                endPos=_percent(spec.get("size", 40), "size"), dist=_emu(_num(spec.get("offset", 2), "offset", 0, 100)),
                dir=5400000, sy=-100000, algn="bl", rotWithShape=0,
            )  # fmt: skip
        if value := wanted["soft_edge"]:
            _sub(node, "a:softEdge", rad=_emu(_num(value, "soft_edge", 0, 100)))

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


def _link(value: Any) -> str:
    if not re.match(r"(https?://|mailto:)\S+$", str(value)):
        raise ValueError(f"link must start with http://, https:// or mailto:, got {value!r}")
    return str(value)


def _font(parent: Any, tag: str, props: dict[str, Any], look: _Look, part: Any) -> None:
    node = _sub(parent, tag, lang="zh-TW", altLang="en-US")
    if props.get("font_size") is not None:
        node.set("sz", str(int(round(_num(props["font_size"], "font_size", 1, 400) * 100))))
    for key, name, on in (("bold", "b", "1"), ("italic", "i", "1"), ("underline", "u", "sng")):
        if props.get(key) is not None:
            node.set(name, on if props[key] else ("none" if key == "underline" else "0"))
    if props.get("strike") is not None:
        node.set("strike", "sngStrike" if props["strike"] else "noStrike")
    if props.get("letter_spacing") is not None:
        node.set("spc", str(int(_num(props["letter_spacing"], "letter_spacing", -50, 200) * 100)))
    if props.get("baseline"):
        node.set("baseline", _pick(props["baseline"], {"super": "30000", "sub": "-25000"}, "baseline"))
    if props.get("text_outline"):
        edge = props["text_outline"]
        edge = _known(edge if isinstance(edge, dict) else {"color": edge}, {"color", "width"}, "text_outline")
        look.fill(_sub(node, "a:ln", w=_emu(_num(edge.get("width", 1), "width", 0, 50))), edge.get("color"))
    if props.get("color") is not None:
        clear = props.get("text_opacity")
        look.fill(node, props["color"], None if clear is None else _num(clear, "text_opacity", 0, 100))
    look.effects(node, props, "text_")
    if props.get("highlight"):
        look.put(_sub(node, "a:highlight"), props["highlight"])
    if props.get("font_en"):
        _sub(node, "a:latin", typeface=props["font_en"])
    if props.get("font_zh"):
        _sub(node, "a:ea", typeface=props["font_zh"])
    if props.get("link"):
        link = _link(props["link"])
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
            if now.get("bullet_color"):
                look.put(_sub(ppr, "a:buClr"), now["bullet_color"])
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
    if props.get("vertical"):
        node.set("vert", _pick(props["vertical"], {"stacked": "eaVert", "90": "vert", "270": "vert270"}, "vertical"))
    if props.get("text_columns"):
        node.set("numCol", str(int(_num(props["text_columns"], "text_columns", 1, 16))))
        node.set("spcCol", str(_emu(18)))
    node.set("anchor", _pick(props.get("valign", valign), VALIGN, "valign"))
    _sub(node, "a:noAutofit")


# --- Elements --------------------------------------------------------------------------------------------


def _place(raw: dict[str, Any], negative: bool = False) -> list[float]:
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


def _adjust(sh: Any, name: str, values: Any) -> None:
    """The yellow handles of a shape: angles in degrees, clockwise from 3 o'clock; everything else as a part of its size."""
    if not isinstance(values, list) or len(values) > len(sh.adjustments):
        raise ValueError(f"adjust for {name} must be a list of up to {len(sh.adjustments)} numbers; now {[round(v, 3) for v in sh.adjustments]}")
    for n, value in enumerate(values):
        if value is not None:
            sh.adjustments[n] = _num(value, "adjust") * (0.6 if n in _ANGLES.get(name, ()) else 1)


class _Slide:
    def __init__(self, slide: Any, look: _Look, base: Path) -> None:
        self.slide, self.base, self.part = slide, base, slide.part
        self.look = copy.copy(look)
        self.look.canvas = self
        self.shapes = slide.shapes  # or those of the group being filled
        self.at = (0.0, 0.0)
        self.depth = self.count = 0
        self.where = ""
        self.named: dict[str, Any] = {}
        self.later: list[tuple[str, Callable[[], Any]]] = []  # connectors: their ends may come after them
        self.links: list[tuple[str, Any, Any]] = []

    def add(self, raw: Any) -> None:
        if not isinstance(raw, dict) or raw.get("type") not in KEYS:
            raise ValueError(f"needs a `type`: {', '.join(KEYS)}")
        kind = raw["type"]
        _known(raw, KEYS[kind], f"a {kind} element")
        self.count += 1
        if self.count > MAX_SHAPES:
            raise ValueError(f"this slide has more than {MAX_SHAPES} elements")
        sh = getattr(self, "_" + kind)(raw)
        if sh is not None:
            self._finish(sh, raw)

    def _finish(self, sh: Any, raw: dict[str, Any]) -> None:
        if raw.get("name"):
            sh.name = str(raw["name"])
            self.named[sh.name] = sh
        if raw.get("alt_text"):
            sh._element.xpath(".//p:cNvPr")[0].set("descr", str(raw["alt_text"]))
        if raw.get("rotation"):
            sh.rotation = _num(raw["rotation"], "rotation", -360, 360)
        for key in FLIP:
            if raw.get(key):
                sh._element.spPr.find(qn("a:xfrm")).set("flip" + key[-1].upper(), "1")
        if raw.get("go") is not None:
            self.links.append((self.where, sh, raw["go"]))

    def _box(self, raw: dict[str, Any], negative: bool = False) -> list[float]:
        x, y, w, h = _place(raw, negative)
        return [x + self.at[0], y + self.at[1], w, h]

    def _drawn(self, props: dict[str, Any], box: list[float], shape: int, fill: Any) -> Any:
        sh = self.shapes.add_shape(MSO_SHAPE(shape), *(_emu(v) for v in box))
        if props.get("adjust") is not None:
            _adjust(sh, MSO_SHAPE(shape).name.lower(), props["adjust"])
        elif shape == SHAPES["rounded_rectangle"]:
            sh.adjustments[0] = min(0.5, _num(props.get("radius") or 10, "radius", 0, 1000) / min(box[2], box[3]))
        self._painted(sh, props, box, fill)
        return sh

    def _painted(self, sh: Any, props: dict[str, Any], box: list[float], fill: Any) -> None:
        spare = _bare(sh)
        opacity = _num(props["opacity"], "opacity", 0, 100) if props.get("opacity") is not None else None
        self.look.fill(spare, fill, opacity, box)
        _outline(spare, "a:ln", props, self.look)
        self.look.effects(spare, props)

    def _shape_number(self, props: dict[str, Any]) -> int:
        if props.get("shape"):
            return _shape_number(props["shape"])
        return SHAPES["rounded_rectangle" if props.get("radius") else "rectangle"]

    def _text(self, raw: dict[str, Any]) -> Any:
        props = self.look.styled(raw)
        box = self._box(props)
        if not _paragraphs(props):
            raise ValueError("a text element needs text, runs or paragraphs")
        plain = not any(props.get(k) for k in ("fill", "line_color", "shape", *EFFECTS))
        if plain:
            sh = self.shapes.add_textbox(*(_emu(v) for v in box))
        else:
            sh = self._drawn(props, box, self._shape_number(props), props.get("fill") or "none")
        self._write(sh, props, 0 if plain else 8, "top", "left")
        return sh

    def _shape(self, raw: dict[str, Any]) -> Any:
        props = self.look.styled(raw)
        sh = self._drawn(props, self._box(props), self._shape_number(props), props.get("fill") or "accent1")
        self._write(sh, {"fill": "accent1", **props}, 8, "middle", "center")
        return sh

    def _path(self, raw: dict[str, Any]) -> Any:
        props = self.look.styled(raw)
        box = self._box(props)
        drawing = deck_parts.path_geometry(props.get("d"), props.get("view"))
        fill = props.get("fill") or ("none" if props.get("line_color") else "accent1")
        sh = self._drawn({k: v for k, v in props.items() if k != "adjust"}, box, 1, fill)
        preset = sh._element.spPr.find(qn("a:prstGeom"))
        preset.getparent().replace(preset, drawing)
        self._write(sh, {**props, "fill": fill}, 8, "middle", "center")
        return sh

    def _write(self, sh: Any, props: dict[str, Any], margin: float, valign: str, alignment: str, paragraphs: Any = None) -> None:
        fill = props.get("fill")
        colour = self.look.on(fill) if fill and str(fill).lower() != "none" else "text1"
        body = sh._element.txBody
        _set_body(body, props, margin, valign)
        _write_text(body, {"font_size": 16, "color": colour, "alignment": alignment, **props}, self.look, self.part, paragraphs)

    def _ends(self, node: Any, raw: dict[str, Any], default: str) -> None:
        ends = {"none": (), "end": ("a:tailEnd",), "begin": ("a:headEnd",), "both": ("a:headEnd", "a:tailEnd")}
        kinds = {"triangle": "triangle", "open": "arrow", "stealth": "stealth", "diamond": "diamond", "oval": "oval"}
        for tag in _pick(raw.get("arrow", default), ends, "arrow"):
            _sub(node, tag, type=_pick(raw.get("arrow_type", "triangle"), kinds, "arrow_type"))

    def _line(self, raw: dict[str, Any]) -> Any:
        x, y, w, h = self._box(raw, negative=True)
        sh = self.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, _emu(x), _emu(y), _emu(x + w), _emu(y + h))
        spare = _bare(sh)
        self._ends(_outline(spare, "a:ln", {"line_color": "text2", **raw}, self.look, 1.5), raw, "none")
        self.look.effects(spare, raw)
        return sh

    def _connector(self, raw: dict[str, Any]) -> None:
        """Drawn once the slide is complete, but kept at its own place in the order."""
        shapes, tree = self.shapes, self.shapes._spTree if hasattr(self.shapes, "_spTree") else self.shapes._element
        below = tree[-1]

        def draw() -> None:
            ends = []
            for key in ("from", "to"):
                if str(raw.get(key)) not in self.named:
                    near = difflib.get_close_matches(str(raw.get(key)), self.named, 3, 0.4)
                    raise ValueError(f"{key}: no element on this slide has the name {raw.get(key)!r}" + (f"; there are {', '.join(near)}" if near else ""))
                ends.append(self.named[str(raw[key])])
            boxes = [tuple(v / 12700 for v in (sh.left, sh.top, sh.width, sh.height)) for sh in ends]
            sides = deck_parts.nearest_sides(*boxes)
            sides = [_pick(raw.get(key) or side, deck_parts.SIDES, key) for key, side in zip(("from_side", "to_side"), sides)]
            points = [deck_parts.side_point(box, side) for box, side in zip(boxes, sides)]
            kind = _pick(raw.get("kind", "straight"), ("straight", "elbow", "curved"), "kind")
            way = deck_parts.route(kind, points[0], sides[0], points[1], sides[1])
            sh = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, 0, 0, 1, 1)
            sh.left, sh.top, sh.width, sh.height = (_emu(v) for v in way["box"])
            spare = _bare(sh)
            place, form = spare.find(qn("a:xfrm")), spare.find(qn("a:prstGeom"))
            for name, on in zip(("flipH", "flipV"), way["flip"]):
                place.attrib.pop(name, None)
                if on:
                    place.set(name, "1")
            if way["turn"]:
                place.set("rot", str(way["turn"] * 60000))
            form.set("prst", way["preset"])
            if way["adjust"] is not None:
                _sub(form.get_or_add_avLst(), "a:gd", name="adj1", fmla=f"val {round(way['adjust'] * 100000)}")
            self._ends(_outline(spare, "a:ln", {"line_color": "text2", **raw}, self.look, 1.5), raw, "end")
            holder = sh._element.find(qn("p:nvCxnSpPr")).find(qn("p:cNvCxnSpPr"))
            for tag, end, side in zip(("a:stCxn", "a:endCxn"), ends, sides):
                preset = end._element.xpath("./p:spPr/a:prstGeom/@prst")
                if preset and (number := deck_parts.site(preset[0], side)) is not None:  # it follows when the shape is moved
                    _sub(holder, tag, id=end.shape_id, idx=number)
            below.addnext(sh._element)
            self._finish(sh, raw)

        self.later.append((self.where, draw))

    def _group(self, raw: dict[str, Any], elements: Any = None) -> Any:
        elements = raw.get("elements") if elements is None else elements
        if not isinstance(elements, list) or not elements:
            raise ValueError("a group needs `elements`")
        before = self.shapes, self.at
        group = self.shapes.add_group_shape()
        try:
            self.shapes = group.shapes
            self._inside(raw, elements)
        finally:
            self.shapes, self.at = before
        group._element.recalculate_extents()
        return group

    def _inside(self, raw: dict[str, Any], elements: list[Any]) -> None:
        """Add elements whose places count from the left and top of `raw`."""
        before = self.at
        self.at = (before[0] + _num(raw.get("left", 0), "left"), before[1] + _num(raw.get("top", 0), "top"))
        self.depth += 1
        try:
            if self.depth > 8:
                raise ValueError("components and groups are nested more than 8 deep; does a component use itself?")
            for n, element in enumerate(elements):
                try:
                    self.add(element)
                except (ValueError, TypeError, FileNotFoundError) as exc:
                    raise ValueError(f"elements[{n}]: {exc}") from exc
        finally:
            self.depth -= 1
            self.at = before

    def _component(self, raw: dict[str, Any]) -> None:
        name = str(raw.get("use"))
        part = self.look.components.get(name)
        if part is None:
            raise ValueError(f"use: {name!r} is not in `components` ({', '.join(self.look.components) or 'none'})")
        items = raw.get("items", 1)
        if not isinstance(items, list):
            items = [{}] * int(_num(items, "items (a list, or how many)", 1, deck_parts.MAX_REPEAT))
        if not 1 <= len(items) <= deck_parts.MAX_REPEAT:
            raise ValueError(f"items must have 1 to {deck_parts.MAX_REPEAT} entries")
        wide, high = (_num(part.get(k, 0), k, 0) for k in ("width", "height"))
        gap = raw.get("gap", 16)
        gap = [_num(v, "gap") for v in (gap if isinstance(gap, list) and len(gap) == 2 else [gap, gap])]
        columns = int(_num(raw.get("columns", len(items)), "columns", 1))
        place = {k: raw.get(k, 0) for k in ("left", "top")}
        for n, item in enumerate(items):
            own = item if isinstance(item, dict) else {"item": item}
            values = {**(part.get("values") or {}), **(raw.get("values") or {}), **own}
            values |= {"n": n + 1, "count": len(items), "W": wide, "H": high}
            if missing := sorted(deck_parts.blanks(part["elements"]) - set(values)):
                raise ValueError(f"component {name!r} needs a value for {', '.join(missing)} (item {n + 1} has: {', '.join(own) or 'none'})")
            elements = deck_parts.fill_in(part["elements"], values)
            if not elements:
                continue
            across, down = (n % columns, n // columns) if wide else (0, 0)
            box = {"left": _num(place["left"], "left") + across * (wide + gap[0]), "top": _num(place["top"], "top") + down * (high + gap[1])}
            if self._has_table(elements):
                self._inside(box, elements)
                continue
            group = self._group(box, elements)
            group.name = f"{raw.get('name') or name} {n + 1}" if len(items) > 1 else str(raw.get("name") or name)
            self.named[group.name] = group
            if raw.get("go") is not None or raw.get("alt_text"):
                raise ValueError("put `go` and `alt_text` on an element inside the component")

    def _has_table(self, elements: Any, depth: int = 0) -> bool:
        for one in elements if isinstance(elements, list) and depth < 9 else ():
            if isinstance(one, dict):
                inner = self.look.components.get(str(one.get("use")), {}) if one.get("type") == "component" else one
                if one.get("type") == "table" or self._has_table(inner.get("elements"), depth + 1):
                    return True
        return False

    def _found(self, value: Any) -> Path:
        text = str(value or "").strip()
        near = (self.base / text).resolve() if text and not Path(text).is_absolute() else None
        if near and not near.is_file() and Path(text).parts[0].lower() not in ("uploads", "workspace"):
            raise FileNotFoundError(f"There is no {near}. A relative path starts at the folder of the .json, or else of the .pptx")
        return safe_resolve_path(str(near) if near and near.is_file() else text, must_exist=True)

    def _picture_source(self, file: Path) -> tuple[Any, float, float]:
        """(file or bytes, width, height), turned upright and in a format and size fit for a slide."""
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
            raise ValueError(f"{file.name} is not a picture that can be used here (PNG, JPG, GIF, BMP, TIFF, WebP, SVG)") from exc

    def picture_fill(self, parent: Any, value: Any, opacity: Any, box: list[float] | None) -> None:
        file = self._found(value)
        if file.suffix.lower() == ".svg":
            raise ValueError("a fill takes PNG or JPG; add the SVG as an image element")
        source, wide, high = self._picture_source(file)
        node = _sub(parent, "a:blipFill", rotWithShape=1)
        blip = _sub(node, "a:blip", **{qn("r:embed"): self.part.get_or_add_image_part(source)[1]})
        if opacity is not None:
            _sub(blip, "a:alphaModFix", amt=_percent(opacity, "opacity"))
        if box:
            scale = max(box[2] / wide, box[3] / high)
            sides, ends = (int((1 - a / (b * scale)) * 50000) for a, b in ((box[2], wide), (box[3], high)))
            _sub(node, "a:srcRect", l=sides, r=sides, t=ends, b=ends)
        _sub(_sub(node, "a:stretch"), "a:fillRect")

    def _svg_picture(self, data: bytes, colour: str | None, box: Any, fit: str = "contain", crop: Any = None) -> Any:
        """The drawing itself for PowerPoint 2016 and later, with a PNG of it for everything else."""
        key = hashlib.sha256(data + str(colour).encode()).hexdigest()
        if key not in self.look.drawings:
            clean, png, wide, high = deck_parts.read_svg(data, colour)
            uri = PackURI(f"/ppt/media/drawing{len(self.look.drawings) + 1}.svg")
            self.look.drawings[key] = (Part(uri, "image/svg+xml", self.part.package, clean), png, wide, high)
        part, png, wide, high = self.look.drawings[key]
        sh = self._fitted(io.BytesIO(png), wide, high, box, fit, crop)
        ext = _sub(_sub(sh._element.find(qn("p:blipFill")).find(qn("a:blip")), "a:extLst"), "a:ext", uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}")
        space = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
        node = etree.SubElement(ext, f"{{{space}}}svgBlip", nsmap={"asvg": space})
        node.set(qn("r:embed"), self.part.relate_to(part, RT.IMAGE))
        return sh

    def _fitted(self, source: Any, wide: float, high: float, box: Any, fit: str, crop: Any = None) -> Any:
        x, y, w, h = box
        cut = [0.0] * 4
        if crop is not None:
            if not isinstance(crop, list) or len(crop) != 4:
                raise ValueError("crop must be [left, top, right, bottom] in percent")
            cut = [_num(v, "crop", 0, 99) / 100 for v in crop]
            if cut[0] + cut[2] >= 1 or cut[1] + cut[3] >= 1:
                raise ValueError("crop leaves nothing of the picture")
        seen_w, seen_h = 1 - cut[0] - cut[2], 1 - cut[1] - cut[3]
        wide, high = wide * seen_w, high * seen_h
        if fit == "contain":
            scale = min(w / wide, h / high)
            x, y, w, h = x + (w - wide * scale) / 2, y + (h - high * scale) / 2, wide * scale, high * scale
        elif fit == "cover":
            scale = max(w / wide, h / high)
            sides, ends = max(0.0, (1 - w / (wide * scale)) / 2) * seen_w, max(0.0, (1 - h / (high * scale)) / 2) * seen_h
            cut = [cut[0] + sides, cut[1] + ends, cut[2] + sides, cut[3] + ends]
        sh = self.shapes.add_picture(source, *(_emu(v) for v in (x, y, w, h)))
        sh.crop_left, sh.crop_top, sh.crop_right, sh.crop_bottom = cut
        return sh

    def _image(self, raw: dict[str, Any]) -> Any:
        box = self._box(raw)
        fit = _pick(raw.get("fit", "cover"), ("cover", "contain", "stretch"), "fit")
        if bool(raw.get("image")) == bool(raw.get("svg")):
            raise ValueError("needs either `image` (a path) or `svg` (the drawing itself)")
        file = None if raw.get("svg") else self._found(raw["image"])
        if file is None or file.suffix.lower() == ".svg":
            colour = self.look.hex(raw["color"]) if raw.get("color") else None
            fit = _pick(raw.get("fit", "contain"), ("cover", "contain", "stretch"), "fit")
            sh = self._svg_picture(file.read_bytes() if file else str(raw["svg"]).encode(), colour, box, fit, raw.get("crop"))
        else:
            sh = self._fitted(*self._picture_source(file), box, fit, raw.get("crop"))
        self._tinted(sh, raw)
        shape = _shape_number(raw["shape"]) if raw.get("shape") else SHAPES["rounded_rectangle"] if raw.get("radius") else 1
        if shape != 1:
            # python-pptx has no handles on pictures, so take the outline from a shape made for the moment.
            model = self.shapes.add_shape(MSO_SHAPE(shape), sh.left, sh.top, sh.width, sh.height)
            if raw.get("adjust") is not None:
                _adjust(model, MSO_SHAPE(shape).name.lower(), raw["adjust"])
            elif shape == SHAPES["rounded_rectangle"]:
                model.adjustments[0] = min(0.5, _num(raw.get("radius", 10), "radius", 0, 1000) * 12700 / min(sh.width, sh.height))
            old = sh._element.spPr.find(qn("a:prstGeom"))
            old.getparent().replace(old, model._element.spPr.find(qn("a:prstGeom")))
            model._element.getparent().remove(model._element)
        spare = sh._element.spPr
        if raw.get("line_color"):
            _outline(spare, "a:ln", raw, self.look)
        self.look.effects(spare, raw)
        return sh

    def _tinted(self, sh: Any, raw: dict[str, Any]) -> None:
        blip = sh._element.find(qn("p:blipFill")).find(qn("a:blip"))
        extra = blip.find(qn("a:extLst"))
        if raw.get("opacity") is not None:
            _sub(blip, "a:alphaModFix", amt=_percent(raw["opacity"], "opacity"))
        if raw.get("grayscale"):
            _sub(blip, "a:grayscl")
        if pair := raw.get("duotone"):
            if not isinstance(pair, list) or len(pair) != 2:
                raise ValueError("duotone must be [dark colour, light colour]")
            node = _sub(blip, "a:duotone")
            for colour in pair:
                self.look.put(node, colour)
        if raw.get("brightness") is not None or raw.get("contrast") is not None:
            amounts = {k: int(_num(raw.get(name, 0), name, -100, 100) * 1000) for k, name in (("bright", "brightness"), ("contrast", "contrast"))}
            _sub(blip, "a:lum", **amounts)
        if extra is not None:
            blip.append(extra)  # must stay last

    def _icon(self, raw: dict[str, Any]) -> Any:
        size = _num(raw.get("size", 32), "size", 1, 2000)
        name, data = ppt_icons.find(" ".join(str(raw.get("icon") or "").lower().split()), "filled" if raw.get("filled") else "regular")
        sh = self._svg_picture(data, self.look.hex(raw.get("color", "accent1")), self._box({**raw, "width": size, "height": size}))
        sh.name = f"Icon {name}"
        self._tinted(sh, raw)
        self.look.effects(sh._element.spPr, raw)
        return sh

    def _table(self, raw: dict[str, Any]) -> Any:
        props = self.look.styled(raw)
        x, y, w, h = self._box(props)
        data = props.get("data")
        if not isinstance(data, list) or not data or not all(isinstance(r, list) and r for r in data):
            raise ValueError("a table needs `data`: a list of rows, each a list of cells")
        rows, cols = len(data), max(sum(int(c.get("colspan", 1)) if isinstance(c, dict) else 1 for c in r) for r in data)
        if self.shapes is not self.slide.shapes:
            raise ValueError("PowerPoint allows no table inside a group; put it on the slide itself")
        frame = self.shapes.add_table(rows, cols, *(_emu(v) for v in (x, y, w, h)))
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
        heights = props.get("row_heights") or [1] * rows
        if not isinstance(heights, list) or len(heights) != rows:
            raise ValueError(f"row_heights needs {rows} numbers, one for each row")
        heights = [_num(v, "row_heights", 0.01) for v in heights]
        for row, weight in zip(table.rows, heights):
            row.height = _emu(h * weight / sum(heights))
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
        drawn = {"horizontal": ("a:lnT", "a:lnB"), "all": ("a:lnL", "a:lnR", "a:lnT", "a:lnB"), "none": ()}
        drawn = _pick(props.get("lines", "horizontal"), drawn, "lines")
        for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
            colour = props.get("line_color", "background1-15") if tag in drawn else "none"
            _outline(node, tag, {"line_color": colour, "line_width": props.get("line_width", 0.75)}, look)
        look.fill(node, fill)

    def _chart_data(self, raw: dict[str, Any], kind: Any) -> tuple[Any, list[int], list[int]]:
        """(data, numbers of the series drawn as lines, and of those on an axis at the right)"""
        names, series = raw.get("categories"), raw.get("series")
        form = str(raw.get("number_format") or "General")
        if not isinstance(series, list) or not series:
            raise ValueError("a chart needs `series`: [{name, values}]")
        if kind in (XL_CHART_TYPE.XY_SCATTER, XL_CHART_TYPE.XY_SCATTER_LINES, XL_CHART_TYPE.BUBBLE):
            size = 3 if kind == XL_CHART_TYPE.BUBBLE else 2
            data = (BubbleChartData if size == 3 else XyChartData)(number_format=form)
            for n, s in enumerate(series):
                points = _known(s, {"name", "points"}, f"series[{n}]").get("points")
                if not isinstance(points, list) or not points or not all(isinstance(p, list) and len(p) == size for p in points):
                    raise ValueError(f"series[{n}] needs `points`: [[x, y{', size' if size == 3 else ''}], ...]")
                one = data.add_series(str(s.get("name", f"Series {n + 1}")))
                for p in points:
                    one.add_data_point(*(_num(v, "points") for v in p))
            return data, [], []
        if not isinstance(names, list) or not names:
            raise ValueError("a chart needs `categories` and `series`: [{name, values}]")
        data = CategoryChartData(number_format=form)
        data.categories = [str(n) for n in names]
        lines, second = [], []
        for n, s in enumerate(series):
            _known(s, {"name", "values", "chart", "axis2"}, f"series[{n}]")
            values = s.get("values")
            if not isinstance(values, list) or len(values) != len(names):
                raise ValueError(f"series[{n}] needs {len(names)} values, one for each category")
            data.add_series(str(s.get("name", f"Series {n + 1}")), [None if v is None else _num(v, "value") for v in values])
            if s.get("chart") and _pick(s["chart"], ("line", "column"), "chart") == "line":
                lines.append(n)
            if s.get("axis2"):
                second.append(n)
        if (lines or second) and kind not in (XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.COLUMN_STACKED):
            raise ValueError('series with chart: "line" or axis2 need chart_type column or stacked_column')
        if set(second) - set(lines):
            raise ValueError('axis2 is for series with chart: "line"')
        if lines and len(lines) == len(series):
            raise ValueError("all series are lines; use chart_type line")
        return data, lines, second

    def _chart(self, raw: dict[str, Any]) -> Any:
        kind = _pick(raw.get("chart_type", "column"), CHARTS, "chart_type")
        data, lines, second = self._chart_data(raw, kind)
        series = raw["series"]
        frame = self.shapes.add_chart(kind, *(_emu(v) for v in self._box(raw)), data)
        chart = frame.chart
        round_one = kind in (XL_CHART_TYPE.PIE, XL_CHART_TYPE.DOUGHNUT)
        chart.font.size = Pt(_num(raw.get("font_size", 12), "font_size", 4, 100))
        self._ink(chart.font._rPr, raw.get("color", "text2"))
        chart.has_title = bool(raw.get("title"))
        if raw.get("title"):
            self._caption(chart.chart_title.text_frame, raw["title"], raw, 1.2)
        legend = raw.get("legend", len(series) > 1 or round_one)
        chart.has_legend = bool(legend)
        if chart.has_legend:
            chart.legend.position = LEGENDS["bottom"] if legend is True else _pick(legend, LEGENDS, "legend")
            chart.legend.include_in_layout = False
        if not round_one:
            self._axes(chart, raw, kind)
        if lines:
            deck_parts.split_chart(chart, lines, second)
        for plot in chart.plots:
            self._plot(plot, raw, kind, round_one)
        return frame

    def _caption(self, frame: Any, words: Any, raw: dict[str, Any], scale: float) -> None:
        frame.text = str(words)
        font = frame.paragraphs[0].runs[0].font
        font.size, font.bold = Pt(round(_num(raw.get("font_size", 12), "font_size", 4, 100) * scale)), scale > 1
        self._ink(font._rPr, raw.get("color", "text2"))

    def _axes(self, chart: Any, raw: dict[str, Any], kind: Any) -> None:
        plot, axis, across = chart.plots[0], chart.value_axis, chart.category_axis
        if hasattr(plot, "gap_width") and plot._element.tag == qn("c:barChart"):
            plot.gap_width = int(_num(raw.get("gap", 60), "gap", 0, 500))
        across.format.line.width = Pt(0.75)
        self._ink(across.format.line._ln, "background1-25")
        across.has_major_gridlines = False
        across.reverse_order = bool(raw.get("reverse"))
        axis.visible = bool(raw.get("axis", True))
        axis.has_major_gridlines = bool(raw.get("grid", axis.visible))
        if axis.visible:
            axis.format.line.fill.background()
            if raw.get("axis_format"):
                axis.tick_labels.number_format = str(raw["axis_format"])
                axis.tick_labels.number_format_is_linked = False
        if axis.has_major_gridlines:
            axis.major_gridlines.format.line.width = Pt(0.5)
            self._ink(axis.major_gridlines.format.line._ln, "background1-15")
        for key, name in (("axis_min", "minimum_scale"), ("axis_max", "maximum_scale")):
            if raw.get(key) is not None:
                setattr(axis, name, _num(raw[key], key))
        titles = raw.get("axis_titles") or []
        if not isinstance(titles, list) or len(titles) > 2:
            raise ValueError("axis_titles must be [for the categories, for the values]")
        for one, words in zip((across, axis), titles):
            if words:
                self._caption(one.axis_title.text_frame, words, raw, 1)

    def _plot(self, plot: Any, raw: dict[str, Any], kind: Any, round_one: bool) -> None:
        colours = raw.get("colors") or [f"accent{n}" for n in range(1, 7)]
        points = raw.get("point_colors")
        if not isinstance(colours, list) or not isinstance(points or [], list):
            raise ValueError("colors and point_colors must be lists")
        lines = plot._element.tag in (qn("c:lineChart"), qn("c:scatterChart")) or kind == XL_CHART_TYPE.RADAR_MARKERS
        if raw.get("labels", round_one):
            if "categories" in raw:
                plot.has_data_labels = True
                groups = [plot.data_labels]
            else:  # scatter and bubble charts keep them with each series
                groups = [DataLabels(s._element.get_or_add_dLbls()) for s in plot.series]
            for labels in groups:
                labels.show_value = True
                labels.number_format = str(raw.get("number_format") or "General")
                labels.number_format_is_linked = False
                if kind == XL_CHART_TYPE.PIE:
                    labels.position = XL_LABEL_POSITION.OUTSIDE_END
                elif plot._element.tag in (qn("c:lineChart"), qn("c:scatterChart")):
                    labels.position = XL_LABEL_POSITION.ABOVE
                if raw.get("label_color") or kind == XL_CHART_TYPE.DOUGHNUT:  # the numbers stand on the ring
                    self._ink(labels.font._rPr, raw.get("label_color") or self.look.on(colours[0]))
        if raw.get("hole") is not None and kind == XL_CHART_TYPE.DOUGHNUT:
            plot._element.find(qn("c:holeSize")).set("val", str(int(_num(raw["hole"], "hole", 10, 90))))
        thick = Pt(_num(raw.get("line_width", 2.5), "line_width", 0, 50))
        for s in plot.series:
            n = int(s._element.find(qn("c:idx")).get("val"))
            colour = colours[n % len(colours)]
            if round_one or (points and not lines):
                for i in range(len(raw.get("categories") or raw["series"][n].get("points"))):
                    fill = s.points[i].format.fill
                    fill.solid()
                    self._ink(fill._xPr, (points or colours)[i % len(points or colours)])
            elif not lines:
                s.format.fill.solid()
                see_through = kind in (XL_CHART_TYPE.RADAR_FILLED, XL_CHART_TYPE.BUBBLE)
                self._ink(s.format.fill._xPr, colour, 55 if see_through else None)
                if see_through:
                    _sub(s._element.spPr, "a:effectLst")
            else:
                if kind == XL_CHART_TYPE.XY_SCATTER:
                    s.format.line.fill.background()
                else:
                    s.format.line.width = thick
                    self._ink(s.format.line._ln, colour)
                s.marker.style, s.marker.size = XL_MARKER_STYLE.CIRCLE, 7
                s.marker.format.fill.solid()
                self._ink(s.marker.format.fill._xPr, colour)
                s.marker.format.line.fill.background()
                if kind == XL_CHART_TYPE.RADAR_MARKERS:
                    _sub(s._element.spPr, "a:effectLst")  # or Office gives it a shadow
                elif hasattr(type(s), "smooth"):
                    s.smooth = bool(raw.get("smooth"))

    def _ink(self, node: Any, colour: Any, opacity: float | None = None) -> None:
        """Replace the fill of a run or line properties element, in its proper first place."""
        if isinstance(colour, dict) and "image" in colour:
            raise ValueError("a chart cannot be filled with a picture")
        for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill"):
            for old in node.findall(qn(tag)):
                node.remove(old)
        self.look.fill(node, colour, opacity)
        new = node[-1]
        after = node.find(qn("a:ln"))  # chart text keeps an outline before its fill
        node.remove(new)
        node.insert(0 if after is None or node.tag == qn("c:spPr") else list(node).index(after) + 1, new)

    def _cards(self, raw: dict[str, Any]) -> None:
        props = {k: v for k, v in self.look.styled(raw).items() if k not in COMMON}
        x, y, w, h = self._box(props)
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
            self.named[sh.name] = self.named[f"Card {n + 1}"] = sh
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
    made: dict[int, Any] = {}
    links: list[tuple[str, Any, Any]] = []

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
        made[n] = slide
        if raw.get("background") is not None:
            attempt(f"slides[{n}].background", lambda: background(canvas, raw["background"]))
        if raw.get("repeat", True):
            for i, element in enumerate(spec.get("repeat") or []):
                canvas.where = f"repeat[{i}]"
                attempt(canvas.where, lambda e=element: canvas.add(e))
        if titled:
            attempt(f"slides[{n}].title", lambda: title(canvas, raw["title"]))
        for i, element in enumerate(raw.get("elements") or []):
            kind = element.get("type", "?") if isinstance(element, dict) else "?"
            canvas.where = f"slides[{n}].elements[{i}] ({kind})"
            attempt(canvas.where, lambda e=element: canvas.add(e))
        for where, connect in canvas.later:
            attempt(where, connect)
        links.extend(canvas.links)
        if (change := raw.get("transition", spec.get("transition"))) and str(change).lower() != "none":
            attempt(f"slides[{n}].transition", lambda: deck_parts.add_transition(slide, _pick(change, list(deck_parts.TRANSITIONS), "transition")))
        if raw.get("notes"):
            slide.notes_slide.notes_text_frame.text = str(raw["notes"])

    def background(canvas: _Slide, value: Any) -> None:
        if isinstance(value, str) and re.search(r"\.\w{3,4}$", value):
            canvas.add({"type": "image", "image": value, "left": 0, "top": 0, "width": width, "height": height, "name": "Background"})
            return
        node = canvas.slide._element.cSld.get_or_add_bgPr()
        for child in list(node):
            node.remove(child)
        canvas.look.fill(node, value, box=[0, 0, width, height])
        _sub(node, "a:effectLst")

    def title(canvas: _Slide, value: Any) -> None:
        value = value if isinstance(value, dict) else {"text": str(value)}
        _known(value, BOX | WORDS | STYLE | {"style"}, "title")
        props = look.styled(value, "title")
        # `title` in styles cannot hold a place, so a deck with its own sets it on each slide.
        place = {"left": 48, "top": 28, "width": width - 96, "height": 52, **{k: props[k] for k in BOX if props.get(k) is not None}}
        sh = canvas.slide.shapes.title
        sh.left, sh.top, sh.width, sh.height = (_emu(v) for v in _place(place))
        canvas.slide.shapes._spTree.append(sh._element)  # above the repeated elements
        canvas._write(sh, {"font_size": 28, "bold": True, **props}, 0, "middle", "left")

    def go(sh: Any, target: Any) -> None:
        if isinstance(target, str) and not target.isdigit():
            sh.click_action.hyperlink.address = _link(target)
            return
        number = int(_num(target, "go"))
        if number - 1 not in made:
            raise ValueError(f"go: there is no slide {target}; give a slide number from 1 to {len(slides)}, or a web address")
        sh.click_action.target_slide = made[number - 1]

    for n, raw in enumerate(slides):
        attempt(f"slides[{n}]", lambda n=n, raw=raw: one(n, raw))
    for where, sh, target in links:
        attempt(where, lambda sh=sh, target=target: go(sh, target))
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


_ELEMENTS = """All lengths are points; a 16:9 slide is 960 x 540. Order = z-order. Every element: type, name, alt_text, rotation, style, go (click: slide number or URL); all but icon, connector, group and component need left, top, width, height.
text | shape: text (\\n splits paragraphs) | runs [{text, bold, color, link...}] | paragraphs [string or {text|runs, bullet: true|"number"|char, bullet_color, level, space_after...}]. Letters: font_size, bold, italic, underline, strike, color (gradient too), text_opacity, letter_spacing, baseline super|sub, highlight, font_zh, font_en, link, text_outline {color,width}, text_glow, text_shadow. Block: alignment, line_spacing (1.2), space_before/after, valign top|middle|bottom, margin (n or [l,t,r,b]), vertical stacked (直書)|90|270, text_columns. Look: fill, opacity 0-100, line_color, line_width, line_dash, radius, shadow (true or {blur,offset,opacity,angle,color,inner}), glow {color,size,opacity}, reflection, soft_edge (n), flip_h, flip_v. shape: any PowerPoint shape by English name (oval, chevron, donut, block_arc, star_5_point, trapezoid, round_2_same_rectangle...); adjust: list of its yellow handles as parts of its size, angles in degrees clockwise from 3 o'clock (progress ring at 60%: block_arc, adjust [270, 126, 0.12]).
fill = colour | "none" | {from,to,angle} | {stops:[{color,at,opacity}], angle or radial: true} | {image, opacity} | {pattern: wdUpDiag|dotGrid|pct20..., color, background}.
path: free form. d (SVG path, all commands), view [width,height] of its coordinates, and the properties of shape.
line: width/height may be 0 or negative; arrow none|end|begin|both, arrow_type triangle|open|stealth|oval|diamond.
connector: from, to (names of elements), kind straight|elbow|curved, from_side/to_side top|left|bottom|right, line_*, arrow. Stays attached.
image: image (path, also .svg) or svg (inline "<svg xmlns=... viewBox=...>"; color replaces currentColor); fit cover|contain|stretch, crop [l,t,r,b] in %, shape, radius, opacity, grayscale, duotone [dark,light], brightness, contrast, line_*, effects.
icon: icon (one English word, or any Iconify name such as "mdi:rocket-launch"), left, top, size, color, filled.
table: data [[cell]], cell = string or {text, fill, color, bold, alignment, colspan, rowspan}; col_widths and row_heights (weights), header (true), header_fill, header_color, zebra (colour), lines horizontal|all|none, line_color, font_size.
chart: chart_type """ + "|".join(CHARTS) + """; categories, series [{name, values}] (scatter: points [[x,y]], bubble [[x,y,size]]); in a column chart a series with chart: "line" is drawn as a line, axis2: true gives it an axis at the right. title, colors, point_colors, legend true|false|top|bottom|left|right, labels, label_color, axis, axis_min, axis_max, axis_titles [x,y], axis_format, grid, gap, smooth, line_width, hole (doughnut), reverse, number_format, font_size, color.
cards: equal boxes in a grid. items [{title, text|paragraphs, fill, accent}], columns, gap, fill, accent (small bar), radius, shadow, font_size, margin, title_style {font_size, color...}.
group: left, top, elements (placed from the group's corner); no tables.
component: use (a name in `components`), left, top, items (list of {name: value}, or a number of times), values (for all), columns, gap (n or [x,y])."""

SCHEMAS = [
    tool(
        "ppt_create_deck",
        "The first choice for every new presentation, also when you have a pptx skill: use this instead of a pptxgenjs, python-pptx "
        "or other script. Makes the whole deck in one call: writes an editable .pptx from a JSON description in about a second, without "
        "opening PowerPoint, then returns layout problems and one picture of all slides. "
        "Takes any design: free shapes, gradients, icons, SVG, charts, and blocks repeated by formula. For more than a few slides "
        "write the description to a .json file and pass spec_path; to change the deck, edit that file and call again. Several agents may do this at the same time. "
        "To edit an existing deck or start from a template use the other ppt_ tools.",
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
                    "components": {
                        "type": "object",
                        "description": "Your own building blocks, instead of a loop in a script: name: {width, height, values: {defaults}, elements}. "
                        "Inside, places count from its corner; {name} is a value of the item and {=n*10} a formula in any text; number fields take "
                        '"=W-20" or "=200+90*cos(n*360/count)" (degrees). Known: n (1, 2...), count, W, H, and each value. when: "n<count" leaves an element out. '
                        "Without width all items stay at one place, for formulas that spread them.",
                    },
                    "transition": {"description": "For all slides, or in one slide: " + "|".join(deck_parts.TRANSITIONS) + ". morph moves elements with the same name on two slides."},
                    "repeat": {"type": "array", "items": {"type": "object"}, "description": "Elements on every slide, behind the rest: bands, logo, footer. {page} in a text is the slide number."},
                    "slides": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "title": {"description": "String, or a text element without type. Default place: top, 48 from the left, 28 from the top, 52 high."},
                                "background": {"description": "Any fill, or a picture path."},
                                "elements": {"type": "array", "items": {"type": "object"}, "description": _ELEMENTS},
                                "notes": {"type": "string"},
                                "transition": {"type": "string"},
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
