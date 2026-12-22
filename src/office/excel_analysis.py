"""Placeholder; filled in later."""

from __future__ import annotations

from typing import Any, Callable

SCHEMAS: list[dict[str, Any]] = []
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {}
READ_ONLY: set[str] = set()
