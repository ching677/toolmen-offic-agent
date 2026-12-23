from __future__ import annotations

import asyncio
import json
from typing import Any, Callable

from .config import AppConfig, load_config
from .driver import effective_driver
from .ocr import pdf_to_images, read_pdf
from .office import excel, excel_analysis, excel_data, excel_look, files, links, powerpoint, ppt_deck, ppt_design, ppt_effects, ppt_icons, ppt_slides
from .office import selection, templates, word, word_forms, word_layout, word_math, word_refs, word_review
from .office.schema import tool as _fn
from .office_js_bridge import host_for_tool, office_js_bridge
from . import tools_common


TOOL_SCHEMAS: list[dict[str, Any]] = [
    # --- Files / Offline converters / PDF & OCR / Web ---
    _fn(
        "list_files",
        "List files in uploads/ and workspace/ folders.",
        {"folder": {"type": "string", "enum": ["all", "uploads", "workspace"]}},
    ),
    _fn(
        "read_text_file",
        "Read lines from a text/markdown/CSV/JSON file in uploads/ or workspace/.",
        {
            "path": {"type": "string"},
            "start_line": {"type": "integer", "default": 1},
            "end_line": {"type": "integer", "default": 200},
        },
        ["path"],
    ),
    _fn(
        "write_text_file",
        "Write text content to a file inside workspace/.",
        {"path": {"type": "string"}, "content": {"type": "string"}},
        ["path", "content"],
    ),
    _fn(
        "read_pdf",
        "Read a PDF file using PyMuPDF; in 'auto' mode automatically falls back to Chandra OCR via LiteLLM when a page is scanned, garbled, or missing CJK ToUnicode map.",
        {
            "path": {"type": "string"},
            "pages": {"type": "string", "description": "Optional page range like '1,3,5-8'."},
            "mode": {"type": "string", "enum": ["auto", "text", "ocr"], "default": "auto"},
            "dpi": {"type": "integer", "default": 180},
        },
        ["path"],
    ),
    _fn(
        "pdf_to_images",
        "Render PDF pages to PNG images for visual inspection.",
        {
            "path": {"type": "string"},
            "pages": {"type": "string"},
            "dpi": {"type": "integer", "default": 150},
        },
        ["path"],
    ),
    _fn(
        "docx_to_text",
        "Extract text and tables from an uploaded .docx file without opening Word.",
        {"path": {"type": "string"}},
        ["path"],
    ),
    _fn(
        "pptx_to_text",
        "Extract text and tables from an uploaded .pptx file without opening PowerPoint.",
        {"path": {"type": "string"}},
        ["path"],
    ),
    _fn(
        "xlsx_to_csv",
        "Convert an uploaded .xlsx sheet to CSV without opening Excel.",
        {"path": {"type": "string"}, "sheet": {"type": "string"}},
        ["path"],
    ),
    _fn(
        "web_search",
        "Search the web using configured provider (DuckDuckGo free, Brave, or Serper).",
        {"query": {"type": "string"}, "max_results": {"type": "integer", "default": 5}},
        ["query"],
    ),
    _fn(
        "web_fetch",
        "Fetch readable text content from an http/https URL.",
        {"url": {"type": "string"}, "max_chars": {"type": "integer", "default": 15000}},
        ["url"],
    ),
    _fn(
        "office_exec_com",
        "Guarded raw Python COM escape hatch (disabled by default; user must enable in Settings). Injects `app` and `active`, stores output in `result`.",
        {
            "app_name": {"type": "string", "enum": ["word", "powerpoint", "excel"]},
            "code": {"type": "string"},
        },
        ["app_name", "code"],
    ),
    # --- Word COM ---
    _fn(
        "word_open_or_new",
        "Open a .docx file from uploads/ or workspace/, or create a new document, blank or from a saved template, in visible Word. Only when the user wants a new or another file, or none is open; otherwise edit the open one. Once per task.",
        {"path": {"type": "string"}, "template": {"type": "string", "description": "Template file name, for a new document"}},
    ),
    _fn(
        "word_get_info",
        "Get active Word document info: name, real page count, paragraph/table/section counts, Track Changes state, key Styles (with NameFarEast/NameAscii), and current selection.",
        {"doc_name": {"type": "string"}},
    ),
    _fn(
        "word_get_document_text",
        "Read Word paragraphs (0-based) with text, style, alignment, outline level, list prefix, font_zh (NameFarEast), font_en (NameAscii), and font_size.",
        {
            "start_paragraph": {"type": "integer", "default": 0},
            "end_paragraph": {"type": "integer"},
            "doc_name": {"type": "string"},
        },
    ),
    _fn(
        "word_get_document_structure",
        "Get Word document outline: headings, tables (rows, cols, headers), sections/margins, content controls, and comment count.",
        {"doc_name": {"type": "string"}},
    ),
    _fn(
        "word_manage_styles",
        "List, inspect, create, or update native Word Styles (supports NameFarEast/NameAscii font separation, size, color, alignment, spacing).",
        {
            "action": {"type": "string", "enum": ["list", "get", "create", "update"]},
            "style_name": {"type": "string"},
            "font_zh": {"type": "string"},
            "font_en": {"type": "string"},
            "font_size": {"type": "number"},
            "bold": {"type": "boolean"},
            "italic": {"type": "boolean"},
            "color": {"type": "string"},
            "alignment": {"type": "string", "enum": ["left", "center", "right", "justify"]},
            "space_before": {"type": "number"},
            "space_after": {"type": "number"},
            "line_spacing": {"type": "number"},
            "first_line_indent": {"type": "number"},
            "in_use_only": {"type": "boolean", "default": False},
            "doc_name": {"type": "string"},
        },
        ["action"],
    ),
    _fn(
        "word_write_paragraphs",
        "Batch append/insert/replace/format/delete Word paragraphs inside a single UndoRecord (Ctrl+Z). Defaults newly inserted paragraphs without style/alignment to 'left' to prevent inheriting centered alignment.",
        {
            "operations": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "op": {"type": "string", "enum": ["append", "insert_before", "insert_after", "replace", "format", "delete"]},
                        "index": {"type": "integer"},
                        "text": {"type": "string"},
                        "style": {"type": "string"},
                        "alignment": {"type": "string", "enum": ["left", "center", "right", "justify"]},
                        "inherit_alignment": {"type": "boolean"},
                        "font_zh": {"type": "string"},
                        "font_en": {"type": "string"},
                        "font_size": {"type": "number"},
                        "bold": {"type": "boolean"},
                        "italic": {"type": "boolean"},
                        "color": {"type": "string"},
                        "space_before": {"type": "number"},
                        "space_after": {"type": "number"},
                        "line_spacing": {"type": "number"},
                        "first_line_indent": {"type": "number"},
                    },
                    "required": ["op"],
                },
            },
            "undo_name": {"type": "string", "default": "AI Edit"},
            "doc_name": {"type": "string"},
        },
        ["operations"],
    ),
    _fn(
        "word_write_table",
        "Insert a formatted Word table or update cells inside an UndoRecord.",
        {
            "action": {"type": "string", "enum": ["insert", "update_cells"], "default": "insert"},
            "rows": {"type": "integer"},
            "cols": {"type": "integer"},
            "data": {"type": "array", "items": {"type": "array"}},
            "table_index": {"type": "integer"},
            "after_paragraph": {"type": "integer"},
            "header_bold": {"type": "boolean", "default": True},
            "header_bg": {"type": "string", "default": "#D9E1F2"},
            "alignment": {"type": "string", "default": "left"},
            "header_alignment": {"type": "string", "default": "center"},
            "font_zh": {"type": "string"},
            "font_en": {"type": "string"},
            "font_size": {"type": "number"},
            "borders": {"type": "boolean", "default": True},
            "doc_name": {"type": "string"},
        },
    ),
    _fn(
        "word_search_replace",
        "Find and replace text in the active Word document inside an UndoRecord.",
        {
            "find_text": {"type": "string"},
            "replace_text": {"type": "string"},
            "match_case": {"type": "boolean", "default": False},
            "match_whole_word": {"type": "boolean", "default": False},
            "replace_all": {"type": "boolean", "default": True},
            "doc_name": {"type": "string"},
        },
        ["find_text", "replace_text"],
    ),
    _fn(
        "word_get_ooxml",
        "Extract WordOpenXML from whole doc or paragraph range (optionally saving to workspace/).",
        {
            "start_paragraph": {"type": "integer"},
            "end_paragraph": {"type": "integer"},
            "save_to": {"type": "string"},
            "doc_name": {"type": "string"},
        },
    ),
    _fn(
        "word_insert_ooxml",
        "Insert WordOpenXML at a target paragraph or whole document. Accepts body content such as <w:p> or <w:tbl>, or a full package.",
        {
            "ooxml": {"type": "string"},
            "target_paragraph": {"type": "integer"},
            "mode": {"type": "string", "enum": ["replace", "before", "after"], "default": "replace"},
            "doc_name": {"type": "string"},
        },
        ["ooxml"],
    ),
    _fn(
        "word_set_track_changes",
        "Enable or disable Track Changes (TrackRevisions) in Word.",
        {"enabled": {"type": "boolean"}, "doc_name": {"type": "string"}},
        ["enabled"],
    ),
    _fn(
        "word_add_comment",
        "Add a review comment to a 0-based Word paragraph.",
        {
            "paragraph_index": {"type": "integer"},
            "comment_text": {"type": "string"},
            "doc_name": {"type": "string"},
        },
        ["paragraph_index", "comment_text"],
    ),
    _fn(
        "word_insert_image",
        "Insert an inline image from uploads/ or workspace/ into Word with optional size (pt), alignment, and caption.",
        {
            "image_path": {"type": "string"},
            "after_paragraph": {"type": "integer"},
            "width_pt": {"type": "number"},
            "height_pt": {"type": "number"},
            "alignment": {"type": "string", "enum": ["left", "center", "right"], "default": "center"},
            "caption": {"type": "string"},
            "font_zh": {"type": "string"},
            "font_en": {"type": "string"},
            "font_size": {"type": "number", "default": 10},
            "doc_name": {"type": "string"},
        },
        ["image_path"],
    ),
    _fn(
        "word_header_footer",
        "Read or set Word primary header/footer text, optional dynamic page number field, and Different First Page option.",
        {
            "action": {"type": "string", "enum": ["read", "set"], "default": "read"},
            "target": {"type": "string", "enum": ["header", "footer", "both"], "default": "both"},
            "section_index": {"type": "integer", "default": 0},
            "header_text": {"type": "string"},
            "footer_text": {"type": "string"},
            "add_page_number": {"type": "boolean", "default": False},
            "alignment": {"type": "string", "enum": ["left", "center", "right"], "default": "center"},
            "font_zh": {"type": "string"},
            "font_en": {"type": "string"},
            "font_size": {"type": "number", "default": 10},
            "different_first_page": {"type": "boolean"},
            "doc_name": {"type": "string"},
        },
    ),
    _fn(
        "word_page_setup",
        "Configure Word section page orientation, paper size (A4/Letter/B5), custom dimensions, and margins in cm.",
        {
            "section_index": {"type": "integer"},
            "orientation": {"type": "string", "enum": ["portrait", "landscape"]},
            "paper_size": {"type": "string", "enum": ["A4", "Letter", "B5"]},
            "page_width_cm": {"type": "number"},
            "page_height_cm": {"type": "number"},
            "margin_top_cm": {"type": "number"},
            "margin_bottom_cm": {"type": "number"},
            "margin_left_cm": {"type": "number"},
            "margin_right_cm": {"type": "number"},
            "doc_name": {"type": "string"},
        },
    ),
    _fn(
        "word_page_border",
        "Draw a border around every page (certificates, awards, covers), or remove it with style 'none'.",
        {
            "style": {
                "type": "string",
                "enum": ["none", "single", "double", "triple", "thick_thin", "thin_thick", "thin_thick_thin", "dashed", "dotted", "wavy"],
                "default": "single",
            },
            "color": {"type": "string", "description": "Hex color, e.g. #B8860B for gold"},
            "width_pt": {"type": "number", "description": "0.25 to 6", "default": 1.5},
            "distance_pt": {"type": "number", "description": "Distance from the page edge, 0 to 31", "default": 24},
            "section_index": {"type": "integer", "description": "Omit for the whole document"},
            "doc_name": {"type": "string"},
        },
    ),
    _fn(
        "word_table_merge",
        "Merge a rectangular range of cells (0-based) in a Word table.",
        {
            "table_index": {"type": "integer"},
            "start_row": {"type": "integer"},
            "start_col": {"type": "integer"},
            "end_row": {"type": "integer"},
            "end_col": {"type": "integer"},
            "doc_name": {"type": "string"},
        },
        ["table_index", "start_row", "start_col", "end_row", "end_col"],
    ),
    _fn(
        "word_format_runs",
        "Apply inline formatting (font_zh/font_en/size/bold/italic/underline/color/highlight) to substrings or char spans inside a paragraph.",
        {
            "paragraph_index": {"type": "integer"},
            "targets": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "substring": {"type": "string"},
                        "occurrence": {"type": "integer"},
                        "start_char": {"type": "integer"},
                        "end_char": {"type": "integer"},
                        "font_zh": {"type": "string"},
                        "font_en": {"type": "string"},
                        "font_size": {"type": "number"},
                        "bold": {"type": "boolean"},
                        "italic": {"type": "boolean"},
                        "underline": {"type": "boolean"},
                        "color": {"type": "string"},
                        "highlight_color": {"type": "string", "enum": ["none", "yellow", "green", "cyan", "pink", "blue", "red", "gray"]},
                    },
                },
            },
            "doc_name": {"type": "string"},
        },
        ["paragraph_index", "targets"],
    ),
    _fn(
        "word_update_toc",
        "Insert or update Word Table of Contents (TOC) based on heading styles.",
        {
            "action": {"type": "string", "enum": ["insert", "update"], "default": "update"},
            "after_paragraph": {"type": "integer"},
            "upper_heading_level": {"type": "integer", "default": 1},
            "lower_heading_level": {"type": "integer", "default": 3},
            "doc_name": {"type": "string"},
        },
    ),
    _fn(
        "word_screenshot",
        "Export Word pages to PDF and render PNG screenshots for visual verification.",
        {
            "pages": {"type": "string", "default": "1"},
            "dpi": {"type": "integer", "default": 150},
            "doc_name": {"type": "string"},
        },
    ),
    # --- PowerPoint COM ---
    _fn(
        "ppt_open_or_new",
        "Open a .pptx file, or create a new presentation, blank or from a saved template, in visible PowerPoint. Only when the user wants a new or another file, or none is open; otherwise edit the open one. Once per task.",
        {"path": {"type": "string"}, "template": {"type": "string", "description": "Template file name, for a new presentation"}},
    ),
    _fn(
        "ppt_get_info",
        "Get active PowerPoint info: slide count, slide dimensions, layouts, and selected slides.",
        {"pres_name": {"type": "string"}},
    ),
    _fn(
        "ppt_list_slide_shapes",
        "List all shapes (0-based) with coordinates, dimensions, and types on a slide.",
        {"slide_index": {"type": "integer"}, "pres_name": {"type": "string"}},
        ["slide_index"],
    ),
    _fn(
        "ppt_read_slide",
        "Read all text elements (with font_zh/font_en/size/color), tables, and speaker notes on a 0-based slide.",
        {"slide_index": {"type": "integer"}, "pres_name": {"type": "string"}},
        ["slide_index"],
    ),
    _fn(
        "ppt_edit_slide_text",
        "Edit text/fonts/alignment/bullets of shapes (supports shape_path for GroupShape children), table cells, or speaker notes on a 0-based slide.",
        {
            "slide_index": {"type": "integer"},
            "edits": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "shape_index": {"type": "integer"},
                        "shape_name": {"type": "string"},
                        "shape_path": {"type": "string", "description": "Dotted path for GroupShape children, e.g. '2.0'."},
                        "row": {"type": "integer"},
                        "col": {"type": "integer"},
                        "text": {"type": "string"},
                        "paragraphs": {
                            "type": "array",
                            "items": {
                                "type": "object",
                                "properties": {
                                    "text": {"type": "string"},
                                    "font_zh": {"type": "string"},
                                    "font_en": {"type": "string"},
                                    "font_size": {"type": "number"},
                                    "bold": {"type": "boolean"},
                                    "italic": {"type": "boolean"},
                                    "color": {"type": "string"},
                                    "alignment": {"type": "string", "enum": ["left", "center", "right", "justify"]},
                                    "indent_level": {"type": "integer"},
                                    "bullet": {"type": "boolean"},
                                },
                            },
                        },
                        "notes": {"type": "string"},
                        "font_zh": {"type": "string"},
                        "font_en": {"type": "string"},
                        "font_size": {"type": "number"},
                        "bold": {"type": "boolean"},
                        "italic": {"type": "boolean"},
                        "color": {"type": "string"},
                        "alignment": {"type": "string", "enum": ["left", "center", "right", "justify"]},
                    },
                },
            },
            "pres_name": {"type": "string"},
        },
        ["slide_index", "edits"],
    ),
    _fn(
        "ppt_add_element",
        "Add a textbox, geometric shape, table, or image to a 0-based slide, or many things at once with elements.",
        {
            "slide_index": {"type": "integer"},
            "elements": {
                "type": "array",
                "items": {"type": "object"},
                "description": "Instead of the fields below: the same elements as in ppt_add_slides. One mistake adds none.",
            },
            "element_type": {"type": "string", "enum": ["textbox", "shape", "table", "image"]},
            "left": {"type": "number", "default": 50},
            "top": {"type": "number", "default": 100},
            "width": {"type": "number", "default": 400},
            "height": {"type": "number", "default": 100},
            "text": {"type": "string"},
            "data": {"type": "array", "items": {"type": "array"}},
            "image_path": {"type": "string"},
            "shape_type": {"type": "integer", "default": 1},
            "font_zh": {"type": "string"},
            "font_en": {"type": "string"},
            "font_size": {"type": "number", "default": 18},
            "bold": {"type": "boolean", "default": False},
            "italic": {"type": "boolean", "default": False},
            "color": {"type": "string"},
            "fill_color": {"type": "string"},
            "alignment": {"type": "string", "default": "left"},
            "pres_name": {"type": "string"},
        },
        ["slide_index"],
    ),
    _fn(
        "ppt_delete_shape",
        "Delete a shape by 0-based shape_index or shape_name on a slide.",
        {
            "slide_index": {"type": "integer"},
            "shape_index": {"type": "integer"},
            "shape_name": {"type": "string"},
            "pres_name": {"type": "string"},
        },
        ["slide_index"],
    ),
    _fn(
        "ppt_manage_slides",
        "Add, duplicate, delete, move, set background color, or set speaker notes for slides.",
        {
            "action": {"type": "string", "enum": ["add", "duplicate", "delete", "move", "set_background", "set_notes"]},
            "slide_index": {"type": "integer"},
            "layout_index": {"type": "integer"},
            "target_index": {"type": "integer"},
            "bg_color": {"type": "string"},
            "notes": {"type": "string"},
            "pres_name": {"type": "string"},
        },
        ["action"],
    ),
    _fn(
        "ppt_edit_master",
        "Update SlideMaster theme/shape fonts (font_zh/NameFarEast, font_en/NameAscii) or background color.",
        {
            "font_zh": {"type": "string"},
            "font_en": {"type": "string"},
            "bg_color": {"type": "string"},
            "pres_name": {"type": "string"},
        },
    ),
    _fn(
        "ppt_edit_chart",
        "Read, update, or add a chart on a PowerPoint slide.",
        {
            "slide_index": {"type": "integer"},
            "shape_index": {"type": "integer"},
            "action": {"type": "string", "enum": ["read", "update", "add"], "default": "read"},
            "chart_type": {"type": "string", "enum": ["column", "bar", "line", "pie", "area", "scatter"], "default": "column"},
            "categories": {"type": "array", "items": {"type": "string"}},
            "series": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "name": {"type": "string"},
                        "values": {"type": "array", "items": {"type": "number"}},
                    },
                },
            },
            "left": {"type": "number", "default": 80},
            "top": {"type": "number", "default": 120},
            "width": {"type": "number", "default": 560},
            "height": {"type": "number", "default": 340},
            "title": {"type": "string"},
            "has_legend": {"type": "boolean"},
            "has_data_labels": {"type": "boolean"},
            "series_colors": {"type": "array", "items": {"type": "string"}},
            "pres_name": {"type": "string"},
        },
        ["slide_index"],
    ),
    _fn(
        "ppt_verify_slides",
        "Check slides for shapes outside the slide, text that does not fit its box, text on top of text, and empty placeholders.",
        {
            "slide_indices": {"type": "array", "items": {"type": "integer"}, "description": "Default: all"},
            "path": {"type": "string", "description": "Check this .pptx file instead; it is not opened on screen"},
            "pres_name": {"type": "string"},
        },
    ),
    _fn(
        "ppt_screenshot",
        "Pictures of slides as PowerPoint draws them. Look at a whole deck with overview=true first, then at single slides.",
        {
            "slide_indices": {"type": "array", "items": {"type": "integer"}, "description": "Default: the first, or all with overview"},
            "overview": {"type": "boolean", "default": False, "description": "All slides, small, in one picture"},
            "path": {"type": "string", "description": "Show this .pptx file instead; it is not opened on screen"},
            "width": {"type": "integer", "default": 1280},
            "height": {"type": "integer", "description": "Default: in proportion"},
            "pres_name": {"type": "string"},
        },
    ),
    # --- Excel COM ---
    _fn(
        "excel_open_or_new",
        "Open an .xlsx file or create a new workbook in visible Excel. Only when the user wants a new or another file, or none is open; otherwise edit the open one. Once per task.",
        {"path": {"type": "string"}},
    ),
    _fn(
        "excel_get_info",
        "Get active Excel workbook info: sheets list, used ranges, active sheet, and selection.",
        {"workbook_name": {"type": "string"}},
    ),
    _fn(
        "excel_get_cell_ranges",
        "Batch read cell values, formulas, and optional sample styles from one or more Excel ranges.",
        {
            "sheet": {"description": "Sheet name or 0-based index."},
            "ranges": {"type": "array", "items": {"type": "string"}},
            "include_formulas": {"type": "boolean", "default": True},
            "include_styles": {"type": "boolean", "default": False},
            "max_rows": {"type": "integer", "default": 200},
            "workbook_name": {"type": "string"},
        },
        ["sheet", "ranges"],
    ),
    _fn(
        "excel_get_range_as_csv",
        "Export an Excel range (or full used range) as CSV text and optionally save to workspace/.",
        {
            "sheet": {},
            "range_addr": {"type": "string"},
            "save_to": {"type": "string"},
            "max_rows": {"type": "integer", "default": 5000},
            "workbook_name": {"type": "string"},
        },
        ["sheet"],
    ),
    _fn(
        "excel_search_data",
        "Search text/values in a sheet or entire Excel workbook.",
        {
            "query": {"type": "string"},
            "sheet": {},
            "match_case": {"type": "boolean", "default": False},
            "max_results": {"type": "integer", "default": 50},
            "workbook_name": {"type": "string"},
        },
        ["query"],
    ),
    _fn(
        "excel_set_cell_range",
        "Bulk write a 2D array of values/formulas (or per-cell styled/noted `cells` objects) into Excel with overwrite protection.",
        {
            "sheet": {},
            "start_cell": {"type": "string"},
            "values": {"type": "array", "items": {"type": "array"}},
            "cells": {
                "type": "array",
                "items": {
                    "type": "array",
                    "items": {
                        "type": "object",
                        "properties": {
                            "value": {},
                            "formula": {"type": "string"},
                            "note": {"type": "string"},
                            "style": {"type": "object"},
                        },
                    },
                },
            },
            "allow_overwrite": {"type": "boolean", "default": False},
            "number_format": {"type": "string"},
            "font_name": {"type": "string"},
            "font_size": {"type": "number"},
            "bold": {"type": "boolean"},
            "color": {"type": "string"},
            "fill_color": {"type": "string"},
            "alignment": {"type": "string", "enum": ["left", "center", "right", "justify"]},
            "borders": {"type": "boolean", "default": False},
            "wrap_text": {"type": "boolean"},
            "auto_fit": {"type": "boolean", "default": True},
            "workbook_name": {"type": "string"},
        },
        ["sheet", "start_cell"],
    ),
    _fn(
        "excel_clear_range",
        "Clear contents, formats, or both from an Excel range.",
        {
            "sheet": {},
            "range_addr": {"type": "string"},
            "mode": {"type": "string", "enum": ["contents", "formats", "all"], "default": "contents"},
            "workbook_name": {"type": "string"},
        },
        ["sheet", "range_addr"],
    ),
    _fn(
        "excel_copy_to",
        "Copy a range between sheets or locations with paste mode.",
        {
            "source_sheet": {},
            "source_range": {"type": "string"},
            "dest_sheet": {},
            "dest_cell": {"type": "string"},
            "paste_mode": {"type": "string", "enum": ["all", "values", "formulas", "formats"], "default": "all"},
            "workbook_name": {"type": "string"},
        },
        ["source_sheet", "source_range", "dest_sheet", "dest_cell"],
    ),
    _fn(
        "excel_modify_sheet_structure",
        "Insert/delete rows or columns, resize column/row dimensions, autofit, or freeze panes.",
        {
            "sheet": {},
            "action": {"type": "string", "enum": ["insert_rows", "delete_rows", "insert_cols", "delete_cols", "set_col_width", "set_row_height", "autofit", "freeze_panes"]},
            "target": {},
            "count": {"type": "integer", "default": 1},
            "size": {"type": "number"},
            "workbook_name": {"type": "string"},
        },
        ["sheet", "action"],
    ),
    _fn(
        "excel_modify_workbook_structure",
        "Add, rename, delete, copy, or activate worksheets.",
        {
            "action": {"type": "string", "enum": ["add", "rename", "delete", "copy", "activate"]},
            "sheet_name": {"type": "string"},
            "new_name": {"type": "string"},
            "after_sheet": {},
            "workbook_name": {"type": "string"},
        },
        ["action"],
    ),
    _fn(
        "excel_manage_objects",
        "List objects, add/delete charts, convert a range to an Excel Table, or add/delete PivotTables.",
        {
            "sheet": {},
            "action": {"type": "string", "enum": ["list", "add_chart", "delete_chart", "add_table", "add_pivot", "delete_pivot"], "default": "list"},
            "chart_type": {"type": "string", "enum": ["column", "bar", "line", "pie", "area", "scatter"], "default": "column"},
            "data_range": {"type": "string"},
            "dest_cell": {"type": "string"},
            "rows": {"type": "array", "items": {"type": "string"}},
            "columns": {"type": "array", "items": {"type": "string"}},
            "values": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "field": {"type": "string"},
                        "summarize_by": {"type": "string", "enum": ["sum", "count", "average", "max", "min"]},
                    },
                },
            },
            "title": {"type": "string"},
            "left": {"type": "number"},
            "top": {"type": "number"},
            "width": {"type": "number", "default": 420},
            "height": {"type": "number", "default": 260},
            "name": {"type": "string"},
            "workbook_name": {"type": "string"},
        },
        ["sheet"],
    ),
    _fn(
        "excel_manage_cells",
        "Merge/unmerge cells, add/clear conditional formatting rules, or set dropdown/numeric data validation.",
        {
            "sheet": {},
            "range_addr": {"type": "string"},
            "action": {"type": "string", "enum": ["merge", "unmerge", "conditional_format", "clear_conditional_formats", "data_validation"]},
            "operator": {"type": "string", "enum": ["between", "eq", "ne", "gt", "lt", "ge", "le"]},
            "formula1": {},
            "formula2": {},
            "fill_color": {"type": "string"},
            "color": {"type": "string"},
            "bold": {"type": "boolean"},
            "options": {"type": "array", "items": {"type": "string"}},
            "min_val": {"type": "number"},
            "max_val": {"type": "number"},
            "workbook_name": {"type": "string"},
        },
        ["sheet", "range_addr", "action"],
    ),
    _fn(
        "excel_import_csv",
        "Import a CSV file into an Excel worksheet with type coercion.",
        {
            "csv_path": {"type": "string"},
            "sheet": {},
            "start_cell": {"type": "string", "default": "A1"},
            "allow_overwrite": {"type": "boolean", "default": False},
            "workbook_name": {"type": "string"},
        },
        ["csv_path", "sheet"],
    ),
    _fn(
        "excel_screenshot",
        "Export an Excel sheet or range to PDF and render PNG screenshot(s), with optional row/column headings (A/B/C, 1/2/3) and multi-page support.",
        {
            "sheet": {},
            "range_addr": {"type": "string"},
            "pages": {"type": "string", "default": "1", "description": "Page range like '1', '1-3', or 'all'."},
            "fit_to_one_page": {"type": "boolean"},
            "include_headers": {"type": "boolean", "default": True},
            "dpi": {"type": "integer", "default": 150},
            "workbook_name": {"type": "string"},
        },
    ),
]

# Newer features live in their own modules: SCHEMAS, HANDLERS, and READ_ONLY calls that change nothing.
FEATURES = (
    word_review, word_refs, excel_data, excel_analysis, ppt_design, ppt_icons, selection, templates,
    files, links, word_layout, ppt_slides, ppt_effects, ppt_deck, excel_look, word_forms, word_math,
)
for _module in FEATURES:
    TOOL_SCHEMAS += _module.SCHEMAS


def _open_or_new(host: str, plain: Callable[..., dict[str, Any]], path: str | None, template: str | None) -> dict[str, Any]:
    if path and template:
        raise ValueError("Pass path to open a file, or template to start a new one, not both")
    return templates.new_file(host, template) if template else plain(path)


def _build_handlers(cfg: AppConfig) -> dict[str, Callable[..., dict[str, Any]]]:
    return {
        "list_files": tools_common.list_files,
        "read_text_file": tools_common.read_text_file,
        "write_text_file": tools_common.write_text_file,
        "read_pdf": lambda **kw: read_pdf(config=cfg, **kw),
        "pdf_to_images": pdf_to_images,
        "docx_to_text": tools_common.docx_to_text,
        "pptx_to_text": tools_common.pptx_to_text,
        "xlsx_to_csv": tools_common.xlsx_to_csv,
        "web_search": lambda **kw: tools_common.web_search(config=cfg, **kw),
        "web_fetch": tools_common.web_fetch,
        "office_exec_com": lambda **kw: tools_common.office_exec_com(config=cfg, **kw),
        # Word
        "word_open_or_new": lambda path=None, template=None: _open_or_new("word", word.word_open_or_new, path, template),
        "word_get_info": word.word_get_info,
        "word_get_document_text": word.word_get_document_text,
        "word_get_document_structure": word.word_get_document_structure,
        "word_manage_styles": word.word_manage_styles,
        "word_write_paragraphs": word.word_write_paragraphs,
        "word_write_table": word.word_write_table,
        "word_search_replace": word.word_search_replace,
        "word_get_ooxml": word.word_get_ooxml,
        "word_insert_ooxml": word.word_insert_ooxml,
        "word_set_track_changes": word.word_set_track_changes,
        "word_add_comment": word.word_add_comment,
        "word_insert_image": word.word_insert_image,
        "word_header_footer": word.word_header_footer,
        "word_page_setup": word.word_page_setup,
        "word_page_border": word.word_page_border,
        "word_table_merge": word.word_table_merge,
        "word_format_runs": word.word_format_runs,
        "word_update_toc": word.word_update_toc,
        "word_screenshot": word.word_screenshot,
        # PowerPoint
        "ppt_open_or_new": lambda path=None, template=None: _open_or_new("powerpoint", powerpoint.ppt_open_or_new, path, template),
        "ppt_get_info": powerpoint.ppt_get_info,
        "ppt_list_slide_shapes": powerpoint.ppt_list_slide_shapes,
        "ppt_read_slide": powerpoint.ppt_read_slide,
        "ppt_edit_slide_text": powerpoint.ppt_edit_slide_text,
        "ppt_add_element": lambda elements=None, **kw: (
            ppt_design.ppt_add_elements(elements, **kw) if elements else powerpoint.ppt_add_element(**kw)
        ),
        "ppt_delete_shape": powerpoint.ppt_delete_shape,
        "ppt_manage_slides": powerpoint.ppt_manage_slides,
        "ppt_edit_master": powerpoint.ppt_edit_master,
        "ppt_edit_chart": powerpoint.ppt_edit_chart,
        "ppt_verify_slides": powerpoint.ppt_verify_slides,
        "ppt_screenshot": powerpoint.ppt_screenshot,
        # Excel
        "excel_open_or_new": excel.excel_open_or_new,
        "excel_get_info": excel.excel_get_info,
        "excel_get_cell_ranges": excel.excel_get_cell_ranges,
        "excel_get_range_as_csv": excel.excel_get_range_as_csv,
        "excel_search_data": excel.excel_search_data,
        "excel_set_cell_range": excel.excel_set_cell_range,
        "excel_clear_range": excel.excel_clear_range,
        "excel_copy_to": excel.excel_copy_to,
        "excel_modify_sheet_structure": excel.excel_modify_sheet_structure,
        "excel_modify_workbook_structure": excel.excel_modify_workbook_structure,
        "excel_manage_objects": excel.excel_manage_objects,
        "excel_manage_cells": excel.excel_manage_cells,
        "excel_import_csv": excel.excel_import_csv,
        "excel_screenshot": excel.excel_screenshot,
        **{name: fn for module in FEATURES for name, fn in module.HANDLERS.items()},
    }


def get_handler_names() -> list[str]:
    return list(_build_handlers(load_config()).keys())


def available_tools(cfg: AppConfig) -> list[dict[str, Any]]:
    """Tools to offer a model. Offering a disabled one only makes it try, fail and ask the user to enable it."""
    hidden = set() if cfg.allow_raw_com_exec else {"office_exec_com"}
    if effective_driver(cfg) == "officejs":  # these are written for Windows COM only
        hidden |= {s["function"]["name"] for m in FEATURES for s in m.SCHEMAS}
    return [s for s in TOOL_SCHEMAS if s["function"]["name"] not in hidden]


def tool_error(message: str) -> dict[str, Any]:
    return {
        "text": json.dumps({"error": message}, ensure_ascii=False),
        "images": [],
        "is_error": True,
    }


def _wrap_tool_result(result: Any) -> dict[str, Any]:
    images: list[dict[str, Any]] = []
    clean_result = result
    if isinstance(result, dict) and "images" in result and isinstance(result["images"], list):
        clean_images = []
        for img in result["images"]:
            if isinstance(img, dict) and img.get("base64"):
                images.append(
                    {
                        "url": img.get("url", ""),
                        "path": img.get("path", ""),
                        "base64": img["base64"],
                        "mime_type": img.get("mime_type", "image/png"),
                    }
                )
            clean_images.append({k: v for k, v in img.items() if k != "base64"})
        clean_result = {**result, "images": clean_images}

    return {
        "text": json.dumps(clean_result, ensure_ascii=False),
        "images": images,
        "is_error": False,
    }


def execute_tool(
    name: str,
    arguments: dict[str, Any],
    config: AppConfig | None = None,
) -> dict[str, Any]:
    cfg = config or load_config()
    handlers = _build_handlers(cfg)
    handler = handlers.get(name)
    if handler is None:
        return {
            "text": json.dumps({"error": f"Unknown tool: {name}"}, ensure_ascii=False),
            "images": [],
            "is_error": True,
        }

    try:
        result = handler(**(arguments or {}))
    except Exception as exc:
        return {
            "text": json.dumps({"error": f"{type(exc).__name__}: {exc}"}, ensure_ascii=False),
            "images": [],
            "is_error": True,
        }

    return _wrap_tool_result(result)


async def execute_tool_async(
    name: str,
    arguments: dict[str, Any],
    config: AppConfig | None = None,
    document: str = "",
) -> dict[str, Any]:
    cfg = config or load_config()
    known_names = {s["function"]["name"] for s in TOOL_SCHEMAS}
    if name not in known_names:
        return {
            "text": json.dumps({"error": f"Unknown tool: {name}"}, ensure_ascii=False),
            "images": [],
            "is_error": True,
        }

    host = host_for_tool(name, arguments)
    if host is not None and effective_driver(cfg, host=host) == "officejs":
        if name == "office_exec_com" and not cfg.allow_raw_com_exec:
            return {
                "text": json.dumps(
                    {
                        "error": (
                            "office_exec_com is disabled by default for safety. "
                            "Enable 'Allow raw COM execution' in Settings to use it."
                        )
                    },
                    ensure_ascii=False,
                ),
                "images": [],
                "is_error": True,
            }
        try:
            if name == "word_insert_ooxml":
                arguments = {**arguments, "ooxml": word.wrap_ooxml(arguments.get("ooxml", ""))}
            res = await office_js_bridge.invoke(host, name, arguments or {}, document=document)
            return _wrap_tool_result(res)
        except Exception as exc:
            return {
                "text": json.dumps({"error": f"{type(exc).__name__}: {exc}"}, ensure_ascii=False),
                "images": [],
                "is_error": True,
            }

    return await asyncio.to_thread(execute_tool, name, arguments, cfg)
