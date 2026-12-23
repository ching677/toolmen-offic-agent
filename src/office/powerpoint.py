from __future__ import annotations

import base64
import math
import os
import uuid
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator

from PIL import Image, ImageDraw, ImageFont

from ..com_worker import run_com
from ..config import SCREENSHOTS_DIR, ensure_dirs, safe_resolve_path
from .common import bgr_to_hex, get_active_app, get_or_launch_app, hex_to_bgr, win32com

# PowerPoint COM explicit integer constants
PP_ALIGN = {
    "left": 1,
    "center": 2,
    "centered": 2,
    "right": 3,
    "justify": 4,
    "justified": 4,
}
PP_ALIGN_NAMES = {1: "left", 2: "center", 3: "right", 4: "justify"}

PP_LAYOUT_BLANK = 12
MSO_TRUE = -1
MSO_PLACEHOLDER = 14
MSO_FALSE = 0
MSO_TEXT_ORIENTATION_HORIZONTAL = 1
MSO_SHAPE_RECTANGLE = 1
MSO_GROUP = 6
PP_BULLET_UNNUMBERED = 1
PP_BULLET_NONE = 0

XL_CHART_TYPES = {
    "column": 51,
    "bar": 57,
    "line": 4,
    "pie": 5,
    "area": 1,
    "scatter": -4169,
}


# PowerPoint renames an unsaved presentation after its first title. For each such name: what was open when it was last seen.
_unsaved: dict[str, set[str]] = {}


def _get_ppt_and_pres(pres_name: str | None = None) -> tuple[Any, Any]:
    app = get_active_app("PowerPoint.Application")
    if app is None:
        raise RuntimeError(
            "PowerPoint is not running. Open a presentation or call ppt_open_or_new first."
        )
    if app.Presentations.Count == 0:
        raise RuntimeError("PowerPoint is running but no presentation is open.")
    if pres_name:
        target = pres_name.strip().lower()
        decks = [app.Presentations(i) for i in range(1, app.Presentations.Count + 1)]
        names = {str(p.Name).lower() for p in decks}
        for p in decks:
            if p.Name.lower() == target or str(getattr(p, "FullName", "")).lower() == target:
                if not p.Path:
                    _unsaved[target] = names
                return app, p
        if target in _unsaved:
            renamed = [p for p in decks if not p.Path and p.Name.lower() not in _unsaved[target]]
            if len(renamed) == 1:
                return app, renamed[0]
        raise FileNotFoundError(f"PowerPoint presentation not open: {pres_name}. Open now: {', '.join(str(p.Name) for p in decks)}")
    return app, app.ActivePresentation


def _apply_ppt_font(
    font_obj: Any,
    font_zh: str | None = None,
    font_en: str | None = None,
    font_size: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color: str | None = None,
) -> None:
    if font_zh:
        font_obj.NameFarEast = font_zh
    if font_en:
        font_obj.NameAscii = font_en
        try:
            font_obj.Name = font_en
        except Exception:
            pass
    if font_size is not None:
        font_obj.Size = float(font_size)
    if bold is not None:
        font_obj.Bold = MSO_TRUE if bold else MSO_FALSE
    if italic is not None:
        font_obj.Italic = MSO_TRUE if italic else MSO_FALSE
    if color:
        font_obj.Color.RGB = hex_to_bgr(color)


def _iter_shapes_recursive(shapes_col: Any, prefix: str = "") -> list[tuple[str, Any]]:
    result: list[tuple[str, Any]] = []
    for i in range(1, int(shapes_col.Count) + 1):
        sh = shapes_col(i)
        path = f"{prefix}{i - 1}" if not prefix else f"{prefix}.{i - 1}"
        result.append((path, sh))
        try:
            if int(sh.Type) == MSO_GROUP:
                result.extend(_iter_shapes_recursive(sh.GroupItems, prefix=path))
        except Exception:
            pass
    return result


def _find_shape(
    slide: Any,
    shape_index: int | None = None,
    shape_name: str | None = None,
    shape_path: str | None = None,
) -> Any:
    if shape_path:
        parts = [int(p) for p in str(shape_path).strip().split(".") if p.strip() != ""]
        if not parts:
            raise ValueError(f"Invalid shape_path: {shape_path}")
        cur = slide.Shapes(parts[0] + 1)
        for p in parts[1:]:
            cur = cur.GroupItems(p + 1)
        return cur
    if shape_index is not None:
        return slide.Shapes(int(shape_index) + 1)
    if shape_name:
        target = shape_name.strip().lower()
        for _path, sh in _iter_shapes_recursive(slide.Shapes):
            if str(sh.Name).lower() == target:
                return sh
        raise ValueError(f"Shape not found: {shape_name}")
    raise ValueError("Provide shape_index, shape_name, or shape_path")


def _is_unused(pres: Any) -> bool:
    """A new presentation with nothing on it yet; asking for a new file twice must not pile up blank ones."""
    if pres.Path or pres.Slides.Count > 1:
        return False
    return all(
        sh.Type == MSO_PLACEHOLDER and sh.HasTextFrame and not sh.TextFrame.HasText
        for slide in pres.Slides
        for sh in slide.Shapes
    )


def _ppt_open_or_new_sync(path: str | None = None) -> dict[str, Any]:
    app, launched = get_or_launch_app("PowerPoint.Application")
    if path:
        abs_path = os.path.abspath(str(safe_resolve_path(path, must_exist=True)))
        pres = app.Presentations.Open(abs_path)
    else:
        try:
            active = app.ActivePresentation
        except Exception:  # no window
            active = None
        pres = active if active is not None and _is_unused(active) else app.Presentations.Add(MSO_TRUE)
    app.Visible = MSO_TRUE
    return {
        "name": pres.Name,
        "path": str(getattr(pres, "FullName", "")),
        "launched_new_app": launched,
        "slide_count": int(pres.Slides.Count),
    }


def _ppt_get_info_sync(pres_name: str | None = None) -> dict[str, Any]:
    app, pres = _get_ppt_and_pres(pres_name)
    layouts: list[dict[str, Any]] = []
    try:
        cl = pres.SlideMaster.CustomLayouts
        for i in range(1, cl.Count + 1):
            layouts.append({"index": i - 1, "name": str(cl(i).Name)})
    except Exception:
        pass

    selected: list[int] = []
    try:
        sel = pres.Windows(1).Selection
        if sel.Type == 2:
            selected = [int(s.SlideIndex) - 1 for s in sel.SlideRange]
    except Exception:
        pass

    return {
        "name": pres.Name,
        "path": str(getattr(pres, "FullName", "")),
        "ppt_version": str(getattr(app, "Version", "")),
        "slide_count": int(pres.Slides.Count),
        "slide_width": round(float(pres.PageSetup.SlideWidth), 1),
        "slide_height": round(float(pres.PageSetup.SlideHeight), 1),
        "layouts": layouts,
        "selected_slide_indices": selected,
    }


def _ppt_list_slide_shapes_sync(slide_index: int, pres_name: str | None = None) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    slide = pres.Slides(int(slide_index) + 1)
    shapes: list[dict[str, Any]] = []
    for spath, sh in _iter_shapes_recursive(slide.Shapes):
        is_group = False
        try:
            is_group = int(sh.Type) == MSO_GROUP
        except Exception:
            pass
        shapes.append(
            {
                "index": int(spath.split(".")[0]),
                "shape_path": spath,
                "is_group": is_group,
                "id": int(getattr(sh, "Id", 0)),
                "name": str(sh.Name),
                "type": int(sh.Type),
                "left": round(float(sh.Left), 1),
                "top": round(float(sh.Top), 1),
                "width": round(float(sh.Width), 1),
                "height": round(float(sh.Height), 1),
                "has_text": bool(getattr(sh, "HasTextFrame", 0) and sh.TextFrame.HasText),
                "has_table": bool(getattr(sh, "HasTable", 0)),
                "has_chart": bool(getattr(sh, "HasChart", 0)),
            }
        )
    return {"slide_index": int(slide_index), "count": len(shapes), "shapes": shapes}


def _ppt_read_slide_sync(slide_index: int, pres_name: str | None = None) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    slide = pres.Slides(int(slide_index) + 1)
    elements: list[dict[str, Any]] = []

    for spath, sh in _iter_shapes_recursive(slide.Shapes):
        is_group = False
        try:
            is_group = int(sh.Type) == MSO_GROUP
        except Exception:
            pass
        item: dict[str, Any] = {
            "index": int(spath.split(".")[0]),
            "shape_path": spath,
            "is_group": is_group,
            "name": str(sh.Name),
            "left": round(float(sh.Left), 1),
            "top": round(float(sh.Top), 1),
            "width": round(float(sh.Width), 1),
            "height": round(float(sh.Height), 1),
        }
        if getattr(sh, "HasTextFrame", 0) and sh.TextFrame.HasText:
            tr = sh.TextFrame.TextRange
            item["text"] = str(tr.Text or "")
            try:
                f = tr.Font
                item["font_zh"] = str(getattr(f, "NameFarEast", "") or "")
                item["font_en"] = str(getattr(f, "NameAscii", "") or "")
                item["font_size"] = round(float(f.Size), 1)
                item["bold"] = bool(f.Bold == MSO_TRUE)
                item["color"] = bgr_to_hex(int(f.Color.RGB))
            except Exception:
                pass
        if getattr(sh, "HasTable", 0):
            tbl = sh.Table
            rows_data: list[list[str]] = []
            for r in range(1, tbl.Rows.Count + 1):
                rows_data.append(
                    [str(tbl.Cell(r, c).Shape.TextFrame.TextRange.Text or "") for c in range(1, tbl.Columns.Count + 1)]
                )
            item["table"] = rows_data
        if getattr(sh, "HasChart", 0):
            item["has_chart"] = True
        elements.append(item)

    notes = ""
    try:
        if slide.HasNotesPage:
            for sh in slide.NotesPage.Shapes:
                if sh.HasTextFrame and sh.PlaceholderFormat.Type == 2:
                    notes = str(sh.TextFrame.TextRange.Text or "")
                    break
    except Exception:
        pass

    return {"slide_index": int(slide_index), "elements": elements, "notes": notes}


def _ppt_edit_slide_text_sync(
    slide_index: int,
    edits: list[dict[str, Any]],
    pres_name: str | None = None,
) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    slide = pres.Slides(int(slide_index) + 1)
    applied = 0
    for ed in edits:
        if (
            ed.get("notes") is not None
            and ed.get("shape_index") is None
            and not ed.get("shape_name")
            and not ed.get("shape_path")
        ):
            _set_notes(slide, str(ed["notes"]))
            applied += 1
            continue

        sh = _find_shape(
            slide,
            shape_index=ed.get("shape_index"),
            shape_name=ed.get("shape_name"),
            shape_path=ed.get("shape_path"),
        )
        if ed.get("row") is not None and ed.get("col") is not None and sh.HasTable:
            tr = sh.Table.Cell(int(ed["row"]) + 1, int(ed["col"]) + 1).Shape.TextFrame.TextRange
        else:
            tr = sh.TextFrame.TextRange

        paragraphs = ed.get("paragraphs")
        if isinstance(paragraphs, list) and paragraphs:
            tr.Text = "\r".join(str(p.get("text", "")) for p in paragraphs)
            for p_idx, p_spec in enumerate(paragraphs):
                pr = tr.Paragraphs(p_idx + 1)
                _apply_ppt_font(
                    pr.Font,
                    font_zh=p_spec.get("font_zh", ed.get("font_zh")),
                    font_en=p_spec.get("font_en", ed.get("font_en")),
                    font_size=p_spec.get("font_size", ed.get("font_size")),
                    bold=p_spec.get("bold", ed.get("bold")),
                    italic=p_spec.get("italic", ed.get("italic")),
                    color=p_spec.get("color", ed.get("color")),
                )
                al = p_spec.get("alignment", ed.get("alignment"))
                if al and str(al).strip().lower() in PP_ALIGN:
                    pr.ParagraphFormat.Alignment = PP_ALIGN[str(al).strip().lower()]
                if p_spec.get("indent_level") is not None:
                    pr.IndentLevel = max(1, min(5, int(p_spec["indent_level"])))
                if p_spec.get("bullet") is not None:
                    pr.ParagraphFormat.Bullet.Type = (
                        PP_BULLET_UNNUMBERED if p_spec["bullet"] else PP_BULLET_NONE
                    )
        else:
            if "text" in ed and ed["text"] is not None:
                tr.Text = str(ed["text"])
            _apply_ppt_font(
                tr.Font,
                font_zh=ed.get("font_zh"),
                font_en=ed.get("font_en"),
                font_size=ed.get("font_size"),
                bold=ed.get("bold"),
                italic=ed.get("italic"),
                color=ed.get("color"),
            )
            if ed.get("alignment"):
                key = str(ed["alignment"]).strip().lower()
                if key in PP_ALIGN:
                    tr.ParagraphFormat.Alignment = PP_ALIGN[key]
        applied += 1

    return {"slide_index": int(slide_index), "applied": applied}


def _ppt_add_element_sync(
    slide_index: int,
    element_type: str,
    left: float = 50,
    top: float = 100,
    width: float = 400,
    height: float = 100,
    text: str | None = None,
    data: list[list[Any]] | None = None,
    image_path: str | None = None,
    shape_type: int = MSO_SHAPE_RECTANGLE,
    font_zh: str | None = None,
    font_en: str | None = None,
    font_size: float = 18,
    bold: bool = False,
    italic: bool = False,
    color: str | None = None,
    fill_color: str | None = None,
    alignment: str = "left",
    pres_name: str | None = None,
) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    slide = pres.Slides(int(slide_index) + 1)
    et = element_type.strip().lower()

    if et == "textbox":
        sh = slide.Shapes.AddTextbox(
            MSO_TEXT_ORIENTATION_HORIZONTAL, float(left), float(top), float(width), float(height)
        )
        tr = sh.TextFrame.TextRange
        if text is not None:
            tr.Text = str(text)
        _apply_ppt_font(tr.Font, font_zh, font_en, font_size, bold, italic, color)
        if alignment and alignment.lower() in PP_ALIGN:
            tr.ParagraphFormat.Alignment = PP_ALIGN[alignment.lower()]
    elif et == "shape":
        sh = slide.Shapes.AddShape(
            int(shape_type), float(left), float(top), float(width), float(height)
        )
        if fill_color:
            sh.Fill.Solid()
            sh.Fill.ForeColor.RGB = hex_to_bgr(fill_color)
        if text is not None:
            tr = sh.TextFrame.TextRange
            tr.Text = str(text)
            _apply_ppt_font(tr.Font, font_zh, font_en, font_size, bold, italic, color)
            if alignment and alignment.lower() in PP_ALIGN:
                tr.ParagraphFormat.Alignment = PP_ALIGN[alignment.lower()]
    elif et == "table":
        if not data:
            raise ValueError("data (2D array) is required for element_type='table'")
        nrows = len(data)
        ncols = max((len(r) for r in data), default=1)
        sh = slide.Shapes.AddTable(
            nrows, ncols, float(left), float(top), float(width), float(height)
        )
        tbl = sh.Table
        for r_i, row in enumerate(data):
            for c_i, val in enumerate(row):
                tr = tbl.Cell(r_i + 1, c_i + 1).Shape.TextFrame.TextRange
                tr.Text = "" if val is None else str(val)
                _apply_ppt_font(
                    tr.Font,
                    font_zh=font_zh,
                    font_en=font_en,
                    font_size=font_size,
                    bold=(True if r_i == 0 else bold),
                    color=color,
                )
    elif et == "image":
        if not image_path:
            raise ValueError("image_path is required for element_type='image'")
        abs_img = os.path.abspath(str(safe_resolve_path(image_path, must_exist=True)))
        sh = slide.Shapes.AddPicture(
            abs_img, MSO_FALSE, MSO_TRUE, float(left), float(top), float(width), float(height)
        )
    else:
        raise ValueError(f"Unsupported element_type: {element_type}")

    return {
        "slide_index": int(slide_index),
        "shape_index": int(slide.Shapes.Count) - 1,
        "name": str(sh.Name),
        "element_type": et,
    }


def _ppt_delete_shape_sync(
    slide_index: int,
    shape_index: int | None = None,
    shape_name: str | None = None,
    pres_name: str | None = None,
) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    slide = pres.Slides(int(slide_index) + 1)
    sh = _find_shape(slide, shape_index, shape_name)
    deleted_name = str(sh.Name)
    sh.Delete()
    return {"slide_index": int(slide_index), "deleted": deleted_name}


def _set_notes(slide: Any, notes: str) -> None:
    np = slide.NotesPage
    for sh in np.Shapes:
        try:
            if sh.HasTextFrame and sh.PlaceholderFormat.Type == 2:
                sh.TextFrame.TextRange.Text = notes
                return
        except Exception:
            continue
    tb = np.Shapes.AddTextbox(MSO_TEXT_ORIENTATION_HORIZONTAL, 36, 400, 468, 250)
    tb.TextFrame.TextRange.Text = notes


def _ppt_manage_slides_sync(
    action: str,
    slide_index: int | None = None,
    layout_index: int | None = None,
    target_index: int | None = None,
    bg_color: str | None = None,
    notes: str | None = None,
    pres_name: str | None = None,
) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    act = action.strip().lower()

    if act == "add":
        insert_pos = int(target_index) + 1 if target_index is not None else int(pres.Slides.Count) + 1
        if layout_index is not None:
            layout = pres.SlideMaster.CustomLayouts(int(layout_index) + 1)
            new_slide = pres.Slides.AddSlide(insert_pos, layout)
        else:
            new_slide = pres.Slides.Add(insert_pos, PP_LAYOUT_BLANK)
        return {"action": act, "slide_index": int(new_slide.SlideIndex) - 1, "slide_count": int(pres.Slides.Count)}

    if slide_index is None:
        raise ValueError(f"slide_index is required for action='{act}'")
    slide = pres.Slides(int(slide_index) + 1)

    if act == "duplicate":
        dup = slide.Duplicate()(1)
        if target_index is not None:
            dup.MoveTo(int(target_index) + 1)
        return {"action": act, "slide_index": int(dup.SlideIndex) - 1, "slide_count": int(pres.Slides.Count)}
    if act == "delete":
        slide.Delete()
        return {"action": act, "slide_count": int(pres.Slides.Count)}
    if act == "move":
        if target_index is None:
            raise ValueError("target_index is required for action='move'")
        slide.MoveTo(int(target_index) + 1)
        return {"action": act, "slide_index": int(target_index)}
    if act == "set_background":
        if not bg_color:
            raise ValueError("bg_color is required for action='set_background'")
        slide.FollowMasterBackground = MSO_FALSE
        slide.Background.Fill.Solid()
        slide.Background.Fill.ForeColor.RGB = hex_to_bgr(bg_color)
        return {"action": act, "slide_index": int(slide_index), "bg_color": bg_color}
    if act == "set_notes":
        _set_notes(slide, notes or "")
        return {"action": act, "slide_index": int(slide_index)}

    raise ValueError(f"Unsupported slide action: {action}")


def _ppt_edit_master_sync(
    font_zh: str | None = None,
    font_en: str | None = None,
    bg_color: str | None = None,
    pres_name: str | None = None,
) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    master = pres.SlideMaster
    updated: list[str] = []

    if bg_color:
        master.Background.Fill.Solid()
        master.Background.Fill.ForeColor.RGB = hex_to_bgr(bg_color)
        updated.append("background")

    if font_zh or font_en:
        try:
            major = master.Theme.ThemeFontScheme.MajorFont
            minor = master.Theme.ThemeFontScheme.MinorFont
            if font_zh:
                major(3).Name = font_zh  # 1 latin, 2 complex script, 3 east asian
                minor(3).Name = font_zh
            if font_en:
                major(1).Name = font_en  # latin
                minor(1).Name = font_en
            updated.append("theme_fonts")
        except Exception:
            pass
        for sh in master.Shapes:
            try:
                if sh.HasTextFrame:
                    _apply_ppt_font(sh.TextFrame.TextRange.Font, font_zh=font_zh, font_en=font_en)
            except Exception:
                continue
        updated.append("master_shapes")

    return {"updated": updated}


def _ppt_edit_chart_sync(
    slide_index: int,
    shape_index: int | None = None,
    action: str = "read",
    chart_type: str = "column",
    categories: list[str] | None = None,
    series: list[dict[str, Any]] | None = None,
    left: float = 80,
    top: float = 120,
    width: float = 560,
    height: float = 340,
    title: str | None = None,
    has_legend: bool | None = None,
    has_data_labels: bool | None = None,
    series_colors: list[str] | None = None,
    pres_name: str | None = None,
) -> dict[str, Any]:
    _, pres = _get_ppt_and_pres(pres_name)
    slide = pres.Slides(int(slide_index) + 1)
    act = action.strip().lower()

    if act == "add":
        ct = XL_CHART_TYPES.get(chart_type.strip().lower(), 51)
        sh = slide.Shapes.AddChart2(-1, ct, float(left), float(top), float(width), float(height))
        chart = sh.Chart
        idx_out = int(slide.Shapes.Count) - 1
    else:
        sh = _find_shape(slide, shape_index=shape_index)
        if not sh.HasChart:
            raise ValueError("Selected shape is not a chart")
        chart = sh.Chart
        idx_out = int(shape_index or 0)

    if act == "read":
        ser_out = []
        sc = chart.SeriesCollection()
        for i in range(1, sc.Count + 1):
            s = sc(i)
            ser_out.append({"name": str(s.Name), "values": list(s.Values or [])})
        return {
            "slide_index": int(slide_index),
            "shape_index": idx_out,
            "has_title": bool(chart.HasTitle),
            "title": str(chart.ChartTitle.Text) if chart.HasTitle else "",
            "series": ser_out,
        }

    if title is not None:
        chart.HasTitle = bool(title)
        if title:
            chart.ChartTitle.Text = str(title)

    if has_legend is not None:
        chart.HasLegend = bool(has_legend)

    if categories is not None and series is not None:
        cd = chart.ChartData
        cd.Activate()
        wb = cd.Workbook
        ws = wb.Worksheets(1)
        try:
            ws.Cells.Clear()
            for r_i, cat in enumerate(categories, start=2):
                ws.Cells(r_i, 1).Value = cat
            for c_i, s in enumerate(series, start=2):
                ws.Cells(1, c_i).Value = str(s.get("name", f"Series {c_i - 1}"))
                for r_i, val in enumerate(s.get("values", []), start=2):
                    ws.Cells(r_i, c_i).Value = val
            last_row = max(2, len(categories) + 1)
            last_col = max(2, len(series) + 1)
            end_addr = ws.Cells(last_row, last_col).Address
            chart.SetSourceData(f"='{ws.Name}'!$A$1:{end_addr}")
        finally:
            try:
                wb.Close(False)
            except Exception:
                pass

    if has_data_labels is not None or series_colors:
        sc = chart.SeriesCollection()
        for i in range(1, sc.Count + 1):
            s = sc(i)
            if has_data_labels is not None:
                try:
                    s.HasDataLabels = bool(has_data_labels)
                except Exception:
                    pass
            if series_colors and (i - 1) < len(series_colors):
                try:
                    bgr = hex_to_bgr(series_colors[i - 1])
                    s.Format.Fill.Solid()
                    s.Format.Fill.ForeColor.RGB = bgr
                    s.Format.Line.ForeColor.RGB = bgr
                except Exception:
                    pass

    return {"action": act, "slide_index": int(slide_index), "shape_index": idx_out}


@contextmanager
def _deck(path: str | None, pres_name: str | None) -> Iterator[Any]:
    """The open presentation, or the file at `path`, opened without a window and closed again."""
    if not path:
        yield _get_ppt_and_pres(pres_name)[1]
        return
    from .files import user_path  # files imports this module

    file = user_path(path, must_exist=True)
    if file.suffix.lower() not in (".pptx", ".potx"):
        raise ValueError(f"Not a .pptx file: {file}")
    app = get_active_app("PowerPoint.Application")
    launched = app is None
    if app is None:
        app = win32com.client.DispatchEx("PowerPoint.Application")
    pres = next((p for p in app.Presentations if str(p.FullName).lower() == str(file).lower()), None)
    opened = pres is None
    try:
        if opened:
            pres = app.Presentations.Open(str(file), MSO_TRUE, MSO_FALSE, MSO_FALSE)  # read-only, no window
        yield pres
    finally:
        if opened and pres is not None:
            pres.Close()
        if launched and app.Presentations.Count == 0:
            app.Quit()


def _slide_numbers(pres: Any, slide_indices: list[int] | None, default: list[int]) -> list[int]:
    total = int(pres.Slides.Count)
    targets = slide_indices if slide_indices is not None else [i for i in default if i < total]
    for idx in targets:
        if not 0 <= idx < total:
            raise ValueError(f"slide_index {idx} out of range (0-{total - 1})")
    return targets


def _check_shape(sh: Any, size: tuple[float, float], texts: list[Any]) -> list[dict[str, Any]]:
    found: list[dict[str, Any]] = []
    name = str(sh.Name)
    if int(sh.Type) == MSO_GROUP:
        return found  # its parts are looked at one by one
    left, top, width, height = float(sh.Left), float(sh.Top), float(sh.Width), float(sh.Height)
    turn = math.radians(float(sh.Rotation))
    half_w = (abs(width * math.cos(turn)) + abs(height * math.sin(turn))) / 2
    half_h = (abs(width * math.sin(turn)) + abs(height * math.cos(turn))) / 2
    x, y = left + width / 2, top + height / 2
    bounds = (x - half_w, y - half_h, x + half_w, y + half_h)
    frame = sh.TextFrame if sh.HasTextFrame else None
    if sh.HasTable or sh.HasChart or (frame is not None and frame.HasText):
        outside = bounds[0] < -2 or bounds[1] < -2 or bounds[2] > size[0] + 2 or bounds[3] > size[1] + 2
    else:  # decoration may run over the edge on purpose, as long as some of it is on the slide
        outside = bounds[2] < 0 or bounds[3] < 0 or bounds[0] > size[0] or bounds[1] > size[1]
    if outside:
        found.append({"type": "overflow", "shape": name, "bounds": [round(v, 1) for v in bounds], "slide_size": [round(v, 1) for v in size]})
    if frame is None:
        return found
    if not frame.HasText:
        # A shape without text is decoration. An empty placeholder shows "Click to add text" while editing.
        if int(sh.Type) == MSO_PLACEHOLDER and int(sh.PlaceholderFormat.ContainedType) == 1:
            found.append({"type": "empty_placeholder", "shape": name})
        return found
    if float(sh.Rotation) or int(frame.Orientation) != 1:
        return found
    # Where the words are, which can be more or much less than the box.
    words = frame.TextRange
    x, y, w, h = float(words.BoundLeft), float(words.BoundTop), float(words.BoundWidth), float(words.BoundHeight)
    if h > height + 2 or w > width + 2:
        found.append({"type": "text_overflow", "shape": name, "text_size": [round(w, 1), round(h, 1)], "box": [round(width, 1), round(height, 1)]})
    try:
        faint = float(sh.TextFrame2.TextRange.Font.Fill.Transparency) >= 0.5  # a large number behind the title, say
    except Exception:
        faint = False
    if not faint:
        texts.append((name, x, y, x + w, y + h))
    return found


def _ppt_verify_slides_sync(
    slide_indices: list[int] | None = None,
    pres_name: str | None = None,
    path: str | None = None,
) -> dict[str, Any]:
    with _deck(path, pres_name) as pres:
        size = (float(pres.PageSetup.SlideWidth), float(pres.PageSetup.SlideHeight))
        targets = _slide_numbers(pres, slide_indices, list(range(int(pres.Slides.Count))))
        issues: list[dict[str, Any]] = []
        for idx in targets:
            texts: list[Any] = []
            found: list[dict[str, Any]] = []
            for _path, sh in _iter_shapes_recursive(pres.Slides(idx + 1).Shapes):
                found += _check_shape(sh, size, texts)
            for i, (n1, l1, t1, r1, b1) in enumerate(texts):
                for n2, l2, t2, r2, b2 in texts[i + 1 :]:
                    across, down = min(r1, r2) - max(l1, l2), min(b1, b2) - max(t1, t2)
                    if across > 6 and down > 6:
                        found.append({"type": "overlap", "shapes": [n1, n2], "overlap_pt": [round(across, 1), round(down, 1)]})
            issues += [{"slide_index": idx, **f} for f in found]
    return {"checked_slides": len(targets), "issue_count": len(issues), "issues": issues}


SHEET_COLUMNS, SHEET_ROWS, SHEET_THUMB = 3, 5, 480


def _contact_sheets(files: list[tuple[int, Path]]) -> list[Path]:
    """The slides in one picture, or several for a long deck, each with its number as the user sees it."""
    out = []
    per_sheet = SHEET_COLUMNS * SHEET_ROWS
    for start in range(0, len(files), per_sheet):
        part = files[start : start + per_sheet]
        thumbs = []
        for idx, file in part:
            with Image.open(file) as picture:
                size = (SHEET_THUMB, round(picture.height * SHEET_THUMB / picture.width))
                thumbs.append((idx, picture.convert("RGB").resize(size, Image.Resampling.LANCZOS)))
        high, gap, label = thumbs[0][1].height, 10, 22
        columns = min(SHEET_COLUMNS, len(thumbs))
        rows = -(-len(thumbs) // SHEET_COLUMNS)
        sheet = Image.new("RGB", (columns * (SHEET_THUMB + gap) + gap, rows * (high + label + gap) + gap), "#6b7280")
        draw = ImageDraw.Draw(sheet)
        for n, (idx, picture) in enumerate(thumbs):
            x = gap + n % SHEET_COLUMNS * (SHEET_THUMB + gap)
            y = gap + n // SHEET_COLUMNS * (high + label + gap)
            draw.text((x, y), f"{idx + 1}  (slide_index {idx})", fill="white", font=ImageFont.load_default(15))
            sheet.paste(picture, (x, y + label))
        out.append(SCREENSHOTS_DIR / f"ppt_{uuid.uuid4().hex[:8]}_overview.png")
        sheet.save(out[-1])
    return out


def _picture(file: Path, **more: Any) -> dict[str, Any]:
    with Image.open(file) as picture:
        width, height = picture.size
    return {
        **more,
        "path": os.path.abspath(str(file)),
        "url": f"/screenshots/{file.name}",
        "width": width,
        "height": height,
        "base64": base64.b64encode(file.read_bytes()).decode("ascii"),
        "mime_type": "image/png",
    }


def _ppt_screenshot_sync(
    slide_indices: list[int] | None = None,
    width: int = 1280,
    height: int | None = None,
    pres_name: str | None = None,
    path: str | None = None,
    overview: bool = False,
) -> dict[str, Any]:
    ensure_dirs()
    with _deck(path, pres_name) as pres:
        total = int(pres.Slides.Count)
        targets = _slide_numbers(pres, slide_indices, list(range(total)) if overview else [0])
        ratio = float(pres.PageSetup.SlideHeight) / float(pres.PageSetup.SlideWidth)
        run_tag = uuid.uuid4().hex[:8]
        if overview:
            width, height = SHEET_THUMB * 2, None  # small text stays readable when scaled down
        files = []
        for idx in targets:
            file = SCREENSHOTS_DIR / f"ppt_{run_tag}_s{idx}.png"
            pres.Slides(idx + 1).Export(os.path.abspath(str(file)), "PNG", int(width), int(height or round(width * ratio)))
            files.append((idx, file))
        name = str(pres.Name)
    if not overview:
        return {"name": name, "total_slides": total, "images": [_picture(f, slide_index=i) for i, f in files]}
    sheets = _contact_sheets(files)
    for _, file in files:
        file.unlink(missing_ok=True)
    return {"name": name, "total_slides": total, "images": [_picture(f) for f in sheets]}


# Public COM-thread-safe wrappers
def ppt_open_or_new(path: str | None = None) -> dict[str, Any]:
    return run_com(_ppt_open_or_new_sync, path=path)


def ppt_get_info(pres_name: str | None = None) -> dict[str, Any]:
    return run_com(_ppt_get_info_sync, pres_name=pres_name)


def ppt_list_slide_shapes(slide_index: int, pres_name: str | None = None) -> dict[str, Any]:
    return run_com(_ppt_list_slide_shapes_sync, slide_index, pres_name)


def ppt_read_slide(slide_index: int, pres_name: str | None = None) -> dict[str, Any]:
    return run_com(_ppt_read_slide_sync, slide_index, pres_name)


def ppt_edit_slide_text(
    slide_index: int,
    edits: list[dict[str, Any]],
    pres_name: str | None = None,
) -> dict[str, Any]:
    return run_com(_ppt_edit_slide_text_sync, slide_index, edits, pres_name)


def ppt_add_element(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_add_element_sync, **kwargs)


def ppt_delete_shape(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_delete_shape_sync, **kwargs)


def ppt_manage_slides(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_manage_slides_sync, **kwargs)


def ppt_edit_master(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_edit_master_sync, **kwargs)


def ppt_edit_chart(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_edit_chart_sync, **kwargs)


def ppt_verify_slides(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_verify_slides_sync, timeout=180.0, **kwargs)


def ppt_screenshot(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_screenshot_sync, timeout=180.0, **kwargs)
