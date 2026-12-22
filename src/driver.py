from __future__ import annotations

import asyncio
import sys
from typing import Any

from .config import AppConfig
from .office.common import get_live_office_status
from .office_js_bridge import host_for_tool, office_js_bridge


def is_windows_com_available() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        return False


def effective_driver(cfg: AppConfig, host: str | None = None) -> str:
    mode = (cfg.driver_mode or "auto").strip().lower()
    if mode == "officejs":
        return "officejs"
    if mode == "com":
        return "com"
    if is_windows_com_available():
        return "com"
    return "officejs"


def resolve_driver_for_tool(
    tool_name: str,
    cfg: AppConfig,
) -> tuple[str | None, str]:
    host = host_for_tool(tool_name)
    if host is None:
        return None, "local"
    return host, effective_driver(cfg, host=host)


async def get_unified_office_status(cfg: AppConfig) -> dict[str, Any]:
    driver = effective_driver(cfg)
    if driver == "com" and is_windows_com_available():
        status = await asyncio.to_thread(get_live_office_status)
    else:
        status = await office_js_bridge.get_status()
    status["active_driver"] = driver
    status["officejs_clients"] = office_js_bridge.list_clients()
    return status
