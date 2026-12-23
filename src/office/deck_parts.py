"""Parts of ppt_create_deck that stand on their own: formulas and components, SVG paths, transitions, combined charts."""

from __future__ import annotations

import ast
import copy
import math
import operator
import re
from typing import Any

import pymupdf
from lxml import etree
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement

# --- Formulas and components -----------------------------------------------------------------------------

NUMBERS = {
    "left", "top", "width", "height", "size", "font_size", "rotation", "radius", "opacity", "gap", "columns", "margin",
    "line_width", "angle", "blur", "offset", "letter_spacing", "space_before", "space_after", "line_spacing", "soft_edge",
    "adjust", "values", "points", "text_opacity", "at", "view", "crop", "items", "level", "hole", "axis_min", "axis_max",
}  # fmt: skip
_OPERATORS: dict[type, Any] = {
    ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv,
    ast.FloorDiv: operator.floordiv, ast.Mod: operator.mod, ast.USub: operator.neg, ast.UAdd: operator.pos,
}  # fmt: skip
_FUNCTIONS: dict[str, Any] = {
    "min": min, "max": max, "abs": abs, "round": round, "sqrt": math.sqrt,
    "sin": lambda d: math.sin(math.radians(d)), "cos": lambda d: math.cos(math.radians(d)),
}  # fmt: skip
_COMPARE: dict[type, Any] = {
    ast.Lt: operator.lt, ast.LtE: operator.le, ast.Gt: operator.gt, ast.GtE: operator.ge,
    ast.Eq: operator.eq, ast.NotEq: operator.ne,
}  # fmt: skip
MAX_REPEAT = 400


def calculate(text: str, names: dict[str, Any]) -> float:
    """The value of a formula such as `=480+200*cos(n*30)`: arithmetic only, angles in degrees."""

    def value(node: ast.AST) -> float:
        if isinstance(node, ast.Constant) and type(node.value) in (int, float):
            return node.value
        if isinstance(node, ast.Name) and isinstance(names.get(node.id), (int, float)):
            return names[node.id]
        if isinstance(node, ast.BinOp) and type(node.op) in _OPERATORS:
            return _OPERATORS[type(node.op)](value(node.left), value(node.right))
        if isinstance(node, ast.UnaryOp) and type(node.op) in _OPERATORS:
            return _OPERATORS[type(node.op)](value(node.operand))
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id in _FUNCTIONS and not node.keywords:
            return _FUNCTIONS[node.func.id](*(value(a) for a in node.args))
        if isinstance(node, ast.Compare) and len(node.ops) == 1 and type(node.ops[0]) in _COMPARE:
            return _COMPARE[type(node.ops[0])](value(node.left), value(node.comparators[0]))
        known = ", ".join([k for k, v in names.items() if isinstance(v, (int, float))] + list(_FUNCTIONS))
        raise ValueError(f"{ast.unparse(node)!r} is not allowed; use numbers, + - * / // % < > == and {known}")

    try:
        if len(text) > 300:
            raise ValueError("it is too long")
        return float(value(ast.parse(text.lstrip("= "), mode="eval").body))
    except (SyntaxError, ValueError, ArithmeticError, TypeError) as exc:
        raise ValueError(f"The formula {text!r} does not work: {exc}") from None


def fill_in(raw: Any, values: dict[str, Any], numeric: bool = False) -> Any:
    """A copy with every {name} and {=formula} replaced, and every "=formula" in a number field worked out."""
    if isinstance(raw, dict):
        return {k: fill_in(v, values, numeric or k in NUMBERS) for k, v in raw.items() if k != "when"}
    if isinstance(raw, list):  # an element whose `when` does not hold is left out
        kept = [v for v in raw if not isinstance(v, dict) or "when" not in v or calculate(str(v["when"]), values)]
        return [fill_in(v, values, numeric) for v in kept]
    if not isinstance(raw, str):
        return raw
    if (whole := re.fullmatch(r"\{(\w+)\}", raw)) and whole[1] in values:
        return values[whole[1]]
    out = re.sub(r"\{=([^{}]+)\}", lambda m: f"{calculate(m[1], values):.10g}", raw)
    out = re.sub(r"\{(\w+)\}", lambda m: str(values[m[1]]) if m[1] in values else m[0], out)
    return calculate(out, values) if numeric and out.startswith("=") else out


def blanks(raw: Any) -> set[str]:
    """Every {name} in a component."""
    if isinstance(raw, dict):
        return set().union(*map(blanks, raw.values())) if raw else set()
    if isinstance(raw, list):
        return set().union(*map(blanks, raw)) if raw else set()
    return set(re.findall(r"\{(\w+)\}", raw)) - {"page"} if isinstance(raw, str) else set()


# --- SVG paths -------------------------------------------------------------------------------------------

_COUNTS = {"m": 2, "l": 2, "h": 1, "v": 1, "c": 6, "s": 4, "q": 4, "t": 2, "a": 7, "z": 0}
_PART = re.compile(r"([MmLlHhVvCcSsQqTtAaZz])|([-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?)")


def _arc(x1: float, y1: float, rx: float, ry: float, turn: float, large: bool, sweep: bool, x2: float, y2: float) -> list[tuple[float, ...]]:
    """An SVG arc as cubic curves (the conversion of the SVG standard, appendix F.6)."""
    if not rx or not ry or (x1, y1) == (x2, y2):
        return [(x1, y1, x2, y2, x2, y2)]
    rx, ry, phi = abs(rx), abs(ry), math.radians(turn)
    cos, sin = math.cos(phi), math.sin(phi)
    dx, dy = (x1 - x2) / 2, (y1 - y2) / 2
    px, py = cos * dx + sin * dy, -sin * dx + cos * dy
    grow = (px / rx) ** 2 + (py / ry) ** 2
    if grow > 1:
        rx, ry = rx * math.sqrt(grow), ry * math.sqrt(grow)
    down = (rx * py) ** 2 + (ry * px) ** 2
    factor = math.sqrt(max(0.0, ((rx * ry) ** 2 - down) / down)) * (-1 if large == sweep else 1)
    cx, cy = factor * rx * py / ry, -factor * ry * px / rx
    start = math.atan2((py - cy) / ry, (px - cx) / rx)
    sweep_by = math.atan2((-py - cy) / ry, (-px - cx) / rx) - start
    if sweep and sweep_by < 0:
        sweep_by += 2 * math.pi
    elif not sweep and sweep_by > 0:
        sweep_by -= 2 * math.pi
    mx, my = cos * cx - sin * cy + (x1 + x2) / 2, sin * cx + cos * cy + (y1 + y2) / 2
    pieces = max(1, math.ceil(abs(sweep_by) / (math.pi / 2) - 1e-9))
    step = sweep_by / pieces
    reach = 4 / 3 * math.tan(step / 4)

    def place(u: float, v: float) -> tuple[float, float]:
        return cos * rx * u - sin * ry * v + mx, sin * rx * u + cos * ry * v + my

    out = []
    for n in range(pieces):
        a, b = start + n * step, start + (n + 1) * step
        first = place(math.cos(a) - reach * math.sin(a), math.sin(a) + reach * math.cos(a))
        second = place(math.cos(b) + reach * math.sin(b), math.sin(b) - reach * math.cos(b))
        out.append((*first, *second, *place(math.cos(b), math.sin(b))))
    return out


def read_path(d: Any) -> list[tuple[str, tuple[float, ...]]]:
    """[("M"|"L"|"C"|"Z", absolute coordinates)] from the `d` of an SVG path."""
    text = str(d or "")
    if re.sub(r"[\s,]", "", _PART.sub("", text)):
        raise ValueError(f"d is not an SVG path: {text[:60]!r}")
    # Arc flags may be written without a space between them: "a5 5 0 01 10 0".
    tokens: list[Any] = []
    command, count = "", 0
    at = 0
    while m := _PART.search(text, at):
        if m[1]:
            command, count, at = m[1].lower(), 0, m.end()
            tokens.append(m[1])
        elif command == "a" and count % 7 in (3, 4):
            digit = m[2].lstrip("+")[0]
            if digit not in "01":
                raise ValueError(f"d has a wrong arc flag near {text[at : at + 20]!r}")
            tokens.append(float(digit))
            at, count = m.start() + m[2].index(digit) + 1, count + 1
        else:
            tokens.append(float(m[2]))
            at, count = m.end(), count + 1
    if not tokens or tokens[0] not in ("M", "m"):
        raise ValueError("d must start with M")

    out: list[tuple[str, tuple[float, ...]]] = []
    x = y = start_x = start_y = 0.0
    last, bend = "", (0.0, 0.0)
    i = 0
    while i < len(tokens):
        if isinstance(tokens[i], str):
            command, i = tokens[i], i + 1
        elif command in "Zz":
            raise ValueError("d has numbers after Z")
        kind = command.lower()
        need = _COUNTS[kind]
        args = tokens[i : i + need]
        if len(args) < need or any(isinstance(a, str) for a in args):
            raise ValueError(f"d: {command} needs {need} numbers")
        i += need
        ox, oy = (x, y) if command.islower() else (0.0, 0.0)
        if kind == "z":
            out.append(("Z", ()))
            x, y = start_x, start_y
        elif kind == "a":
            ex, ey = args[5] + ox, args[6] + oy
            out += [("C", c) for c in _arc(x, y, args[0], args[1], args[2], bool(args[3]), bool(args[4]), ex, ey)]
            x, y = ex, ey
        elif kind in "hv":
            x, y = (args[0] + ox, y) if kind == "h" else (x, args[0] + oy)
            out.append(("L", (x, y)))
        else:
            points = [(args[n] + ox, args[n + 1] + oy) for n in range(0, need, 2)]
            mirrored = (2 * x - bend[0], 2 * y - bend[1])
            if kind == "s":
                points.insert(0, mirrored if last in "cs" and last else (x, y))
            elif kind == "t":
                points.insert(0, mirrored if last in "qt" and last else (x, y))
            if kind in "qt":
                (qx, qy), end = points
                bend = (qx, qy)
                points = [(x + 2 / 3 * (qx - x), y + 2 / 3 * (qy - y)), (end[0] + 2 / 3 * (qx - end[0]), end[1] + 2 / 3 * (qy - end[1])), end]
            elif kind in "cs":
                bend = points[1]
            x, y = points[-1]
            out.append(("M" if kind == "m" else "L" if kind == "l" else "C", tuple(v for p in points for v in p)))
            if kind == "m":
                start_x, start_y = x, y
                command = "l" if command == "m" else "L"  # more pairs are lines
        last = kind
    return out


def path_geometry(d: Any, view: Any) -> Any:
    """The custGeom element for an SVG path. `view` is the drawing's [width, height] or [x, y, width, height]."""
    steps = read_path(d)
    xs = [v for _, c in steps for v in c[::2]]
    ys = [v for _, c in steps for v in c[1::2]]
    if view is None:
        view = [min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys)]
    if not isinstance(view, list) or len(view) not in (2, 4) or not all(isinstance(v, (int, float)) for v in view):
        raise ValueError("view must be [width, height] or [x, y, width, height]")
    x, y, w, h = view if len(view) == 4 else (0, 0, *view)
    scale = 100000 / max(w, h, 1e-9)

    def point(px: float, py: float) -> str:
        return f'<a:pt x="{round((px - x) * scale)}" y="{round((py - y) * scale)}"/>'

    body = ""
    for kind, c in steps:
        points = "".join(point(c[n], c[n + 1]) for n in range(0, len(c), 2))
        body += {"M": f"<a:moveTo>{points}</a:moveTo>", "L": f"<a:lnTo>{points}</a:lnTo>", "C": f"<a:cubicBezTo>{points}</a:cubicBezTo>", "Z": "<a:close/>"}[kind]
    return parse_xml(
        '<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>'
        f'<a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="{max(1, round(w * scale))}" h="{max(1, round(h * scale))}">{body}</a:path>'
        "</a:pathLst></a:custGeom>"
    )


# --- Transitions -----------------------------------------------------------------------------------------

_P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
TRANSITIONS = {
    "fade": "<p:fade/>", "push": '<p:push dir="l"/>', "wipe": '<p:wipe dir="l"/>', "cover": '<p:cover dir="l"/>',
    "split": '<p:split orient="vert" dir="out"/>', "morph": "",
}  # fmt: skip


def add_transition(slide: Any, kind: str) -> None:
    if kind == "morph":  # PowerPoint 2019 and later; older ones fade
        xml = (
            f'<mc:AlternateContent {_P} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            '<mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">'
            '<p:transition spd="slow"><p159:morph option="byObject"/></p:transition></mc:Choice>'
            '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>'
        )
    else:
        xml = f'<p:transition {_P} spd="med">{TRANSITIONS[kind]}</p:transition>'
    root = slide._element
    after = root.find(qn("p:clrMapOvr"))
    (after if after is not None else root.find(qn("p:cSld"))).addnext(parse_xml(xml))


# --- Charts of two kinds ---------------------------------------------------------------------------------


def _child(parent: Any, tag: str, value: Any) -> Any:
    return etree.SubElement(parent, qn(tag), {"val": str(value)})


def split_chart(chart: Any, lines: list[int], second: list[int]) -> None:
    """Turn these series of a column chart into lines, and put those in `second` on an axis of their own at the right."""
    plot = chart._chartSpace.find(f".//{qn('c:plotArea')}")
    bars = plot.find(qn("c:barChart"))
    series = {int(s.find(qn("c:idx")).get("val")): s for s in bars.findall(qn("c:ser"))}
    axis_ids = [a.get("val") for a in bars.findall(qn("c:axId"))]
    after = bars
    for own_axis in (False, True):
        members = [n for n in lines if (n in second) == own_axis]
        if not members:
            continue
        ids = axis_ids
        if own_axis:
            ids = ["50010", "50020"]
            axes = [plot.find(qn("c:catAx")), plot.find(qn("c:valAx"))]
            for axis, own, crossed in zip(axes, ids, reversed(ids)):
                extra = copy.deepcopy(axis)
                extra.find(qn("c:axId")).set("val", own)
                extra.find(qn("c:crossAx")).set("val", crossed)
                for grid in extra.findall(qn("c:majorGridlines")):
                    extra.remove(grid)
                if axis is axes[0]:
                    extra.find(qn("c:delete")).set("val", "1")
                else:
                    extra.find(qn("c:axPos")).set("val", "r")
                    extra.find(qn("c:crosses")).set("val", "max")
                plot.findall(qn("c:valAx"))[-1].addnext(extra)
        group = OxmlElement("c:lineChart")
        _child(group, "c:grouping", "standard")
        _child(group, "c:varyColors", 0)
        for n in members:
            one = series[n]
            for extra in one.findall(qn("c:invertIfNegative")):
                one.remove(extra)
            group.append(one)
            _child(one, "c:smooth", 0)
        _child(group, "c:marker", 1)
        for value in ids:
            _child(group, "c:axId", value)
        after.addnext(group)
        after = group


# --- SVG pictures ----------------------------------------------------------------------------------------


def read_svg(data: bytes, color: str | None = None) -> tuple[bytes, bytes, float, float]:
    """(svg, the same as png for programs that cannot show svg, width, height). Refuses anything that runs or loads something."""
    if len(data) > 3_000_000:
        raise ValueError("this SVG is larger than 3 MB")
    if color:
        data = data.replace(b"currentColor", color.encode())
    try:
        root = etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True, remove_comments=True))
    except etree.XMLSyntaxError as exc:
        raise ValueError(f"this SVG is not valid XML: {exc}") from None
    if etree.QName(root).localname != "svg" or etree.QName(root).namespace != "http://www.w3.org/2000/svg":
        raise ValueError('an SVG must start with <svg xmlns="http://www.w3.org/2000/svg" viewBox="...">')
    if root.getroottree().docinfo.internalDTD is not None and b"<!ENTITY" in data:
        raise ValueError("this SVG defines entities; they are not allowed")
    for node in root.iter():
        name = etree.QName(node).localname.lower() if isinstance(node.tag, str) else "?"
        if name in ("script", "foreignobject", "?"):
            raise ValueError(f"this SVG has a <{name}> part, which is not allowed")
        for key, value in node.attrib.items():
            key = etree.QName(key).localname.lower()
            outside = key == "href" and not re.match(r"\s*(#|data:image/)", value)
            if outside or key.startswith("on") or re.search(r"url\(\s*['\"]?(?!\s|#|['\"])", value):
                raise ValueError(f"this SVG loads or runs something from outside ({key}={value[:60]!r}), which is not allowed")
        if name == "style" and re.search(r"@import|url\(\s*['\"]?(?!\s|#|['\"])", node.text or ""):
            raise ValueError("the style sheet in this SVG loads something from outside, which is not allowed")
    view = [float(v) for v in re.findall(r"-?[\d.]+", root.get("viewBox", ""))]
    if len(view) == 4 and view[2] > 0 and view[3] > 0:
        root.set("width", f"{view[2]:g}")
        root.set("height", f"{view[3]:g}")
    clean = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
    try:
        with pymupdf.open(stream=clean, filetype="svg") as drawing:
            page = drawing[0]
            wide, high = page.rect.width, page.rect.height
            scale = min(1200 / max(wide, high), 40)
            png = page.get_pixmap(matrix=pymupdf.Matrix(scale, scale), alpha=True).tobytes("png")
    except Exception as exc:
        raise ValueError(f"this SVG cannot be drawn: {exc}") from None
    return clean, png, wide, high


# --- Connectors ------------------------------------------------------------------------------------------

Box = tuple[float, float, float, float]
SIDES = ("top", "left", "bottom", "right")
# Which connection point of a shape is the middle of its top, left, bottom and right ("-": none), measured in PowerPoint.
_SITES = {
    "0123": "rect roundRect diamond plus bracePair bracketPair downArrow upArrow flowChartAlternateProcess flowChartPunchedCard "
    "flowChartDecision flowChartDelay flowChartDisplay flowChartInternalStorage flowChartOffpageConnector flowChartPredefinedProcess "
    "flowChartPreparation flowChartProcess flowChartSort flowChartTerminator foldedCorner frame plaque quadArrow wedgeRectCallout "
    "wedgeRoundRectCallout round1Rect star4 star24 star32 sun",
    "3210": "round2DiagRect round2SameRect snip1Rect snip2DiagRect snip2SameRect snipRoundRect pie",
    "0246": "ellipse donut flowChartConnector flowChartOr flowChartSummingJunction noSmoking wedgeEllipseCallout smileyFace",
    "6420": "bevel star8 teardrop",
    "1234": "can flowChartMagneticDisk",
    "-1-3": "homePlate rightArrow leftArrow stripedRightArrow wave doubleWave horizontalScroll flowChartMultidocument flowChartPunchedTape",
    "0-2-": "trapezoid downArrowCallout upArrowCallout verticalScroll flowChartManualOperation flowChartMerge flowChartExtract",
    "0-3-": "triangle pentagon", "0-4-": "parallelogram", "1-4-": "flowChartInputOutput", "-3-0": "hexagon", "---3": "chevron",
    "01-3": "flowChartDocument", "-123": "flowChartManualInput", "--10": "cloud", "0---": "star5",
}  # fmt: skip


def site(preset: str, side: str) -> int | None:
    for places, names in _SITES.items():
        if preset in names.split():
            place = places[SIDES.index(side)]
            return None if place == "-" else int(place)
    return None


def nearest_sides(a: Box, b: Box) -> tuple[str, str]:
    """The sides through which two boxes see each other, in the direction with the most room between them."""
    across = max(b[0] - a[0] - a[2], a[0] - b[0] - b[2])
    down = max(b[1] - a[1] - a[3], a[1] - b[1] - b[3])
    if across >= down:
        return ("right", "left") if b[0] + b[2] / 2 >= a[0] + a[2] / 2 else ("left", "right")
    return ("bottom", "top") if b[1] + b[3] / 2 >= a[1] + a[3] / 2 else ("top", "bottom")


def side_point(box: Box, side: str) -> tuple[float, float]:
    x, y, w, h = box
    return {"top": (x + w / 2, y), "left": (x, y + h / 2), "bottom": (x + w / 2, y + h), "right": (x + w, y + h / 2)}[side]


def route(kind: str, start: tuple[float, float], out: str, end: tuple[float, float], into: str) -> dict[str, Any]:
    """The preset, place, turn and flips of a connector that leaves `start` by the side `out` and enters `end` by `into`."""
    dx, dy = end[0] - start[0], end[1] - start[1]
    x, y, w, h = min(start[0], end[0]), min(start[1], end[1]), abs(dx), abs(dy)
    if kind == "straight":
        return {"preset": "line", "box": (x, y, w, h), "turn": 0, "flip": (dx < 0, dy < 0), "adjust": None}
    flat, level = out in ("left", "right"), into in ("left", "right")
    preset = f"{'bent' if kind == 'elbow' else 'curved'}Connector{3 if flat == level else 2}"
    # These presets leave sideways. A connector that leaves up or down is that same one turned by 90 degrees.
    flip = (dx < 0, dy < 0) if flat else (dy < 0, dx > 0)
    adjust = None
    if out == into:  # both by the same side: around the outermost of the two
        length = max(w if flat else h, 1.0)
        far = (max if out in ("right", "bottom") else min)(0.0, dx if flat else dy) + (24 if out in ("right", "bottom") else -24)
        adjust = far / length * (-1 if (dx if flat else dy) < 0 else 1)
        w, h = (length, h) if flat else (w, length)
    box = (x, y, w, h) if flat else (x + w / 2 - h / 2, y + h / 2 - w / 2, h, w)
    return {"preset": preset, "box": box, "turn": 0 if flat else 90, "flip": flip, "adjust": adjust}
