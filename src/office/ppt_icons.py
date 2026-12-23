"""Puts icons on slides from Microsoft's open Fluent set (MIT), found through the Iconify service."""

from __future__ import annotations

import re
import uuid
from functools import lru_cache
from pathlib import Path
from typing import Any, Callable

import httpx
import pymupdf

from ..com_worker import run_com
from ..config import DATA_DIR
from .powerpoint import MSO_FALSE, MSO_TRUE, _get_ppt_and_pres
from .schema import tool

API = "https://api.iconify.design"
_NAME = re.compile(r"fluent:([a-z0-9-]+?)-(\d+)-(regular|filled)")


def search(keyword: str, style: str) -> list[str]:
    """Names of matching icons, best first, each in its most detailed drawing."""
    reply = httpx.get(f"{API}/search", params={"query": keyword, "prefix": "fluent", "limit": 200}, timeout=15.0)
    reply.raise_for_status()
    best: dict[str, int] = {}
    for full in reply.json().get("icons", []):
        if (m := _NAME.fullmatch(full)) and m[3] == style:
            best[m[1]] = max(best.get(m[1], 0), int(m[2]))
    words = keyword.lower().split()

    def rank(name: str) -> tuple[bool, bool, bool, int]:  # for "chart": "chart-multiple", then "gantt-chart", then "flowchart"
        parts = name.split("-")
        return name != "-".join(words), parts[0] != words[0], not set(words) <= set(parts), len(name)

    names = sorted(best, key=rank)
    return [f"{n}-{best[n]}-{style}" for n in names]


@lru_cache(maxsize=400)
def find(keyword: str, style: str) -> tuple[str, bytes]:
    """(name, SVG drawn in currentColor) of the best icon for a word, or of exactly the icon named, as in "mdi:rocket-launch"."""
    try:
        if exact := re.fullmatch(r"([a-z0-9-]+):([a-z0-9-]+)", keyword):
            family, name = exact.groups()
        else:
            names = [keyword] if _NAME.fullmatch(f"fluent:{keyword}") else search(keyword, style)
            if not names:
                raise ValueError(f"No icon found for {keyword!r}. Try one common English word, such as 'people', 'money' or 'clock'.")
            family, name = "fluent", names[0]
        reply = httpx.get(f"{API}/{family}/{name}.svg", params={"height": 96}, timeout=15.0)
        if reply.status_code == 404:
            raise ValueError(f"No icon named {keyword!r}")
        reply.raise_for_status()
    except httpx.HTTPError as exc:
        raise ValueError(f"The icon service cannot be reached ({type(exc).__name__}); icons need an internet connection") from exc
    return name, reply.content


def _insert_sync(files: list[str], name: str, keyword: str, slide_index: int, box: tuple[float, ...], pres_name: str | None) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    slide = pres.Slides(int(slide_index) + 1)
    error: Exception | None = None
    for file in files:  # SVG stays sharp and can be recoloured; versions that cannot read it get the PNG
        try:
            shape = slide.Shapes.AddPicture(file, MSO_FALSE, MSO_TRUE, *box)
            break
        except Exception as exc:
            error = exc
    else:
        raise RuntimeError(f"PowerPoint could not insert the icon: {error}")
    shape.Name = f"Icon {name}"
    shape.AlternativeText = keyword
    return {"slide_index": int(slide_index), "shape_path": str(int(slide.Shapes.Count) - 1), "format": Path(file).suffix[1:]}


def ppt_add_icon(
    slide_index: int,
    keyword: str,
    left: float,
    top: float,
    size: float = 48,
    color: str = "#404040",
    style: str = "regular",
    pres_name: str | None = None,
) -> dict[str, Any]:
    if style not in ("regular", "filled"):
        raise ValueError("style must be regular or filled")
    if not re.fullmatch(r"#?[0-9A-Fa-f]{6}", str(color)):
        raise ValueError("color must look like #1F4E79")
    keyword = " ".join(str(keyword or "").split())
    exact = _NAME.fullmatch(f"fluent:{keyword}")
    names = [keyword] if exact else search(keyword, style)
    if not names:
        raise ValueError(f"No icon found for {keyword!r}. Try one common English word, such as 'people', 'money' or 'clock'.")
    reply = httpx.get(f"{API}/fluent/{names[0]}.svg", params={"color": "#" + str(color).lstrip("#"), "height": 96}, timeout=15.0)
    if reply.status_code == 404:
        raise ValueError(f"No icon named {names[0]!r}")
    reply.raise_for_status()
    folder = DATA_DIR / "icons"
    folder.mkdir(parents=True, exist_ok=True)
    svg = folder / f"{uuid.uuid4().hex}.svg"
    png = svg.with_suffix(".png")
    try:
        svg.write_bytes(reply.content)
        with pymupdf.open(svg) as drawing:
            drawing[0].get_pixmap(matrix=pymupdf.Matrix(5, 5), alpha=True).save(png)
        box = (float(left), float(top), float(size), float(size))
        done = run_com(_insert_sync, [str(svg), str(png)], names[0], keyword, slide_index, box, pres_name)
    finally:
        svg.unlink(missing_ok=True)
        png.unlink(missing_ok=True)
    return {**done, "icon": names[0], "other_icons": names[1:9]}


SCHEMAS = [
    tool(
        "ppt_add_icon",
        "Find an icon and put it on a slide. Use one style and colour for all icons in a deck.",
        {
            "slide_index": {"type": "integer", "description": "0-based"},
            "keyword": {"type": "string", "description": "One common English word, or an exact name from other_icons"},
            "left": {"type": "number", "description": "Points"},
            "top": {"type": "number"},
            "size": {"type": "number", "default": 48},
            "color": {"type": "string", "description": "#RRGGBB; prefer a theme colour"},
            "style": {"type": "string", "enum": ["regular", "filled"], "default": "regular"},
            "pres_name": {"type": "string"},
        },
        ["slide_index", "keyword", "left", "top"],
    )
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {"ppt_add_icon": ppt_add_icon}
READ_ONLY: set[str] = set()
