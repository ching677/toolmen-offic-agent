"""Colour scales, data bars, icon sets, sparklines, and how a sheet prints."""

from __future__ import annotations

from typing import Any, Callable

from ..com_worker import run_com
from .common import bgr_to_hex, hex_to_bgr
from .excel import _addr, _get_excel_and_wb, _get_sheet
from .schema import tool

ICONS = {"arrows": 1, "flags": 3, "traffic_lights": 4, "symbols": 7, "arrows_5": 14, "quarters": 17}
SPARKLINES = {"line": 1, "column": 2, "win_loss": 3}
KINDS = {3: "color_scale", 4: "data_bar", 6: "icon_set"}  # XlFormatConditionType
PAPERS = {"A3": 8, "A4": 9, "B4": 12, "B5": 13, "Letter": 1, "Legal": 5}
CM = 72 / 2.54
MARGINS = {"top": "TopMargin", "bottom": "BottomMargin", "left": "LeftMargin", "right": "RightMargin"}
RED, YELLOW, GREEN = "#F8696B", "#FFEB84", "#63BE7B"


def _looks(ws: Any, rng: Any) -> dict[str, Any]:
    formats, lines = [], []
    conditions = rng.FormatConditions
    for i in range(1, int(conditions.Count) + 1):
        c = conditions(i)
        if int(c.Type) in KINDS:
            formats.append({"kind": KINDS[int(c.Type)], "range": _addr(c.AppliesTo)})
    groups = rng.SparklineGroups
    for i in range(1, int(groups.Count) + 1):
        g = groups(i)
        kind = {v: k for k, v in SPARKLINES.items()}.get(int(g.Type), "other")
        lines.append({"kind": kind, "range": _addr(g.Location), "data": str(g.SourceData).replace("$", "")})
    return {"sheet": str(ws.Name), "formats": formats, "sparklines": lines}


def _excel_visual_format_sync(
    action: str = "list",
    sheet: Any = None,
    range_addr: str | None = None,
    colors: list[str] | None = None,
    icons: str = "arrows",
    reverse: bool = False,
    data_range: str | None = None,
    sparkline: str = "line",
    workbook_name: str | None = None,
) -> dict[str, Any]:
    act = str(action).strip().lower()
    _, wb = _get_excel_and_wb(workbook_name)
    ws = _get_sheet(wb, sheet)
    if act == "list":
        return _looks(ws, ws.Range(range_addr) if range_addr else ws.Cells)
    if act not in ("color_scale", "data_bar", "icon_set", "sparkline", "clear"):
        raise ValueError(f"Unsupported action: {action}")
    if not range_addr:
        raise ValueError("range_addr is required")
    rng = ws.Range(range_addr)
    shades = [hex_to_bgr(c) for c in colors or []]

    if act == "color_scale":
        shades = shades or [hex_to_bgr(c) for c in (RED, YELLOW, GREEN)]
        if len(shades) not in (2, 3):
            raise ValueError("colors needs 2 or 3 colours, from the lowest value to the highest")
        if reverse:
            shades.reverse()
        scale = rng.FormatConditions.AddColorScale(len(shades))
        for i, shade in enumerate(shades, 1):
            scale.ColorScaleCriteria(i).FormatColor.Color = shade
    elif act == "data_bar":
        bar = rng.FormatConditions.AddDatabar()
        bar.BarColor.Color = shades[0] if shades else hex_to_bgr("#638EC6")
        bar.BarFillType = 0
    elif act == "icon_set":
        if icons not in ICONS:
            raise ValueError(f"icons must be one of: {', '.join(ICONS)}")
        rule = rng.FormatConditions.AddIconSetCondition()
        rule.IconSet = wb.IconSets(ICONS[icons])
        rule.ReverseOrder = bool(reverse)
    elif act == "sparkline":
        if sparkline not in SPARKLINES:
            raise ValueError(f"sparkline must be one of: {', '.join(SPARKLINES)}")
        if not data_range:
            raise ValueError("data_range is required: the numbers to draw, e.g. B2:M10 for sparklines in N2:N10")
        name, _, address = data_range.rpartition("!")
        source_sheet = _get_sheet(wb, name.strip("'").replace("''", "'")) if name else ws
        source = source_sheet.Range(address)
        cells, rows, cols = int(rng.Count), int(source.Rows.Count), int(source.Columns.Count)
        if min(int(rng.Rows.Count), int(rng.Columns.Count)) != 1 or cells not in (rows, cols) and cells != 1:
            raise ValueError(f"{range_addr} has {cells} cells but the data has {rows} rows and {cols} columns; each cell draws one row or one column")
        if cells == 1 and min(rows, cols) != 1:
            raise ValueError("One cell can draw only one row or one column")
        taken = [_addr(c) for c in rng.Cells if c.Value is not None]
        if taken:
            raise ValueError(f"These cells are not empty: {', '.join(taken[:5])}. Nothing was changed.")
        quoted = str(source_sheet.Name).replace("'", "''")
        group = rng.SparklineGroups.Add(SPARKLINES[sparkline], f"'{quoted}'!{_addr(source)}")
        if shades:
            group.SeriesColor.Color = shades[0]
    else:
        conditions = rng.FormatConditions
        for i in range(int(conditions.Count), 0, -1):  # ordinary rules stay; excel_manage_cells clears those
            if int(conditions(i).Type) in KINDS:
                conditions(i).Delete()
        rng.SparklineGroups.Clear()
    return _looks(ws, rng)


def _page(ws: Any) -> dict[str, Any]:
    ps = ws.PageSetup
    out = {
        "sheet": str(ws.Name),
        "print_area": str(ps.PrintArea or "").replace("$", ""),
        "title_rows": str(ps.PrintTitleRows or "").replace("$", ""),
        "title_columns": str(ps.PrintTitleColumns or "").replace("$", ""),
        "orientation": "landscape" if int(ps.Orientation) == 2 else "portrait",
        "paper": next((k for k, v in PAPERS.items() if v == int(ps.PaperSize)), str(ps.PaperSize)),
        "margins_cm": {k: round(float(getattr(ps, v)) / CM, 2) for k, v in MARGINS.items()},
        "center_horizontally": bool(ps.CenterHorizontally),
        "header": str(ps.CenterHeader or ""),
        "footer": str(ps.CenterFooter or ""),
    }
    if ps.Zoom is False:
        out.update(fit_wide=int(ps.FitToPagesWide or 0), fit_tall=int(ps.FitToPagesTall or 0))
    else:
        out["scale"] = int(ps.Zoom)
    out["pages"] = int(ps.Pages.Count)
    return out


def _excel_page_setup_sync(
    action: str = "read",
    sheet: Any = None,
    print_area: str | None = None,
    title_rows: str | None = None,
    title_columns: str | None = None,
    orientation: str | None = None,
    paper: str | None = None,
    fit_wide: int | None = None,
    fit_tall: int | None = None,
    scale: int | None = None,
    margins_cm: dict[str, float] | None = None,
    center_horizontally: bool | None = None,
    header: str | None = None,
    footer: str | None = None,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    act = str(action).strip().lower()
    _, wb = _get_excel_and_wb(workbook_name)
    ws = _get_sheet(wb, sheet)
    if act == "read":
        return _page(ws)
    if act != "set":
        raise ValueError(f"Unsupported action: {action}. Use read or set.")
    # Everything is checked first, so that a mistake changes nothing.
    if orientation is not None and orientation not in ("portrait", "landscape"):
        raise ValueError("orientation must be portrait or landscape")
    if paper is not None and paper not in PAPERS:
        raise ValueError(f"paper must be one of: {', '.join(PAPERS)}")
    if scale is not None and (fit_wide is not None or fit_tall is not None):
        raise ValueError("Use either scale or fit_wide/fit_tall")
    if scale is not None and not 10 <= int(scale) <= 400:
        raise ValueError("scale must be 10 to 400")
    if unknown := set(margins_cm or {}) - set(MARGINS):
        raise ValueError(f"Unknown margins: {', '.join(unknown)}. Use {', '.join(MARGINS)}.")
    wanted = {"PrintArea": print_area, "PrintTitleRows": title_rows, "PrintTitleColumns": title_columns}
    ranges = {k: str(ws.Range(v).Address) if v else "" for k, v in wanted.items() if v is not None}
    ps = ws.PageSetup
    for prop, address in ranges.items():
        setattr(ps, prop, address)
    if orientation:
        ps.Orientation = 2 if orientation == "landscape" else 1
    if paper:
        ps.PaperSize = PAPERS[paper]
    if scale is not None:
        ps.Zoom = int(scale)
    if fit_wide is not None or fit_tall is not None:
        ps.Zoom = False
        ps.FitToPagesWide = int(fit_wide) if fit_wide else False
        ps.FitToPagesTall = int(fit_tall) if fit_tall else False  # False: as many as needed
    for side, cm in (margins_cm or {}).items():
        setattr(ps, MARGINS[side], float(cm) * CM)
    if center_horizontally is not None:
        ps.CenterHorizontally = bool(center_horizontally)
    if header is not None:
        ps.CenterHeader = _codes(header)
    if footer is not None:
        ps.CenterFooter = _codes(footer)
    return _page(ws)


def _codes(text: str) -> str:
    """{page}, {pages}, {date}, {file}, {sheet} become Excel's codes; a plain & is kept as text."""
    text = text.replace("&", "&&")
    for name, code in (("{page}", "&P"), ("{pages}", "&N"), ("{date}", "&D"), ("{file}", "&F"), ("{sheet}", "&A")):
        text = text.replace(name, code)
    return text


def excel_visual_format(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_visual_format_sync, **kwargs)


def excel_page_setup(**kwargs: Any) -> dict[str, Any]:
    return run_com(_excel_page_setup_sync, timeout=120.0, **kwargs)


SCHEMAS = [
    tool(
        "excel_visual_format",
        "Show numbers at a glance: colour scale, data bars, icons, or sparklines (small charts inside cells). Also lists or clears them.",
        {
            "action": {"type": "string", "enum": ["list", "color_scale", "data_bar", "icon_set", "sparkline", "clear"], "default": "list"},
            "sheet": {},
            "range_addr": {"type": "string", "description": "Cells to format; for sparkline the empty cells to draw in"},
            "colors": {"type": "array", "items": {"type": "string"}, "description": "Hex. color_scale: 2 or 3, lowest to highest; default red, yellow, green"},
            "icons": {"type": "string", "enum": list(ICONS), "default": "arrows"},
            "reverse": {"type": "boolean", "default": False, "description": "For numbers where low is good"},
            "data_range": {"type": "string", "description": "sparkline: the numbers, one row or column per cell"},
            "sparkline": {"type": "string", "enum": list(SPARKLINES), "default": "line"},
            "workbook_name": {"type": "string"},
        },
    ),
    tool(
        "excel_page_setup",
        "Read or set how a sheet prints and exports to PDF: print area, rows repeated on each page, orientation, paper, fit to pages, "
        "margins, header and footer. An empty string removes a setting.",
        {
            "action": {"type": "string", "enum": ["read", "set"], "default": "read"},
            "sheet": {},
            "print_area": {"type": "string", "description": "e.g. A1:H40"},
            "title_rows": {"type": "string", "description": "Rows repeated on every page, e.g. 1:2"},
            "title_columns": {"type": "string", "description": "e.g. A:A"},
            "orientation": {"type": "string", "enum": ["portrait", "landscape"]},
            "paper": {"type": "string", "enum": list(PAPERS)},
            "fit_wide": {"type": "integer", "description": "Pages across; 1 keeps all columns on one page. 0 = as needed"},
            "fit_tall": {"type": "integer", "description": "Pages down; 0 = as needed"},
            "scale": {"type": "integer", "description": "Percent, instead of fitting"},
            "margins_cm": {"type": "object", "properties": {k: {"type": "number"} for k in MARGINS}},
            "center_horizontally": {"type": "boolean"},
            "header": {"type": "string", "description": "Centre text; may use {page} {pages} {date} {file} {sheet}"},
            "footer": {"type": "string", "description": "e.g. 第 {page} 頁，共 {pages} 頁"},
            "workbook_name": {"type": "string"},
        },
    ),
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {"excel_visual_format": excel_visual_format, "excel_page_setup": excel_page_setup}
READ_ONLY: set[str] = set()
