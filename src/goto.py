"""Jump to the place a reply cites: p12 (Word paragraph), s3 (slide) or Sheet1!B5 (Excel range)."""

from __future__ import annotations

import re
from typing import Any
from urllib.parse import unquote

from .office import excel_analysis, ppt_design, word_review


def parse(target: str) -> tuple[str, tuple[Any, ...]]:
    target = unquote(target or "").strip()
    if match := re.fullmatch(r"p(\d+)", target):
        return "word", (int(match[1]),)
    if match := re.fullmatch(r"s(\d+)", target):
        return "powerpoint", (int(match[1]),)
    sheet, sep, cells = target.rpartition("!")
    if sep and sheet and re.fullmatch(r"\$?[A-Za-z]{0,3}\$?\d*(:\$?[A-Za-z]{0,3}\$?\d*)?", cells) and cells:
        return "excel", (sheet.strip("'").replace("''", "'"), cells)
    raise ValueError(f"看不懂的位置：{target}")


def go(target: str, host: str, document: str | None) -> None:
    """`document` is the sidebar's own file; a place in another app uses that app's active file."""
    where, args = parse(target)
    module = {"word": word_review, "powerpoint": ppt_design, "excel": excel_analysis}[where]
    module.goto(*args, document if where == host else None)
