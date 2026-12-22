from __future__ import annotations

import asyncio
import base64
import datetime as dt
import os
import tempfile
import uuid
from pathlib import Path
from typing import Any

from fastapi import WebSocket

from .office.common import render_pdf_pages_to_pngs, save_base64_screenshot


def _now_iso() -> str:
    return dt.datetime.now(dt.timezone.utc).isoformat()


def _host_for_tool(tool_name: str, args: dict[str, Any] | None = None) -> str | None:
    if tool_name.startswith("word_"):
        return "word"
    if tool_name.startswith("ppt_"):
        return "powerpoint"
    if tool_name.startswith("excel_"):
        return "excel"
    if tool_name == "office_exec_com":
        h = str((args or {}).get("app_name", "")).strip().lower()
        return h if h in ("word", "powerpoint", "excel") else None
    return None


class OfficeJsBridge:
    def __init__(self) -> None:
        self._clients: dict[int, dict[str, Any]] = {}  # one per open sidebar, oldest first
        self._pending: dict[str, asyncio.Future[dict[str, Any]]] = {}

    def register(self, ws: WebSocket, hello: dict[str, Any]) -> str:
        host = str(hello.get("host", "")).strip().lower()
        if host not in ("word", "powerpoint", "excel"):
            raise ValueError(f"Unsupported Office.js host: {host}")
        self._clients[id(ws)] = {
            "ws": ws,
            "host": host,
            "document": str(hello.get("document", "")),
            "platform": str(hello.get("platform", "unknown")),
            "office_version": str(hello.get("office_version", "")),
            "supported_sets": hello.get("supported_sets") or {},
            "connected_at": _now_iso(),
        }
        return host

    def _client(self, host: str, document: str = "") -> dict[str, Any] | None:
        """The sidebar of the given file, else the most recently opened one of that app."""
        clients = [c for c in self._clients.values() if c["host"] == host]
        exact = [c for c in clients if document and c["document"] == document]
        return (exact or clients or [None])[-1]

    def unregister(self, ws: WebSocket) -> None:
        client = self._clients.pop(id(ws), None)
        if client is None:
            return
        # Fail any pending RPC waiting on this disconnected socket
        to_fail = [
            (rid, fut)
            for rid, fut in self._pending.items()
            if not fut.done() and getattr(fut, "_officejs_ws", None) == id(ws)
        ]
        for rid, fut in to_fail:
            fut.set_exception(ConnectionError(f"Office.js client for '{client['host']}' disconnected."))
            self._pending.pop(rid, None)

    def has_client(self, host: str | None = None) -> bool:
        if host is None:
            return bool(self._clients)
        return self._client(host.strip().lower()) is not None

    def list_clients(self) -> list[dict[str, Any]]:
        return [
            {k: v for k, v in info.items() if k != "ws"}
            for info in self._clients.values()
        ]

    def handle_message(self, _ws: WebSocket, payload: dict[str, Any]) -> None:
        if payload.get("type") != "rpc_response":
            return
        req_id = str(payload.get("id", ""))
        fut = self._pending.pop(req_id, None)
        if fut is None or fut.done():
            return
        if payload.get("ok"):
            fut.set_result(payload.get("result") if payload.get("result") is not None else {})
        else:
            err = str(payload.get("error") or "Office.js RPC failed")
            fut.set_exception(RuntimeError(err))

    async def invoke(
        self,
        host: str,
        tool: str,
        args: dict[str, Any] | None = None,
        timeout: float = 90.0,
        document: str = "",
    ) -> dict[str, Any]:
        h = host.strip().lower()
        client = self._client(h, document)
        if client is None:
            raise RuntimeError(
                f"No Office.js Add-in connected for '{h}'. "
                f"Open the sidepane Add-in in {h.capitalize()} (manifests/{h}.xml) and wait for it to connect."
            )
        ws: WebSocket = client["ws"]
        req_id = uuid.uuid4().hex
        loop = asyncio.get_running_loop()
        fut: asyncio.Future[dict[str, Any]] = loop.create_future()
        setattr(fut, "_officejs_ws", id(ws))
        self._pending[req_id] = fut

        try:
            await ws.send_json(
                {
                    "type": "rpc_request",
                    "id": req_id,
                    "tool": tool,
                    "args": args or {},
                }
            )
            raw = await asyncio.wait_for(fut, timeout=timeout)
        finally:
            self._pending.pop(req_id, None)

        return self._postprocess_result(h, tool, raw)

    def _postprocess_result(
        self,
        host: str,
        tool: str,
        raw: Any,
    ) -> dict[str, Any]:
        if not isinstance(raw, dict):
            return {"value": raw}

        # Convert PDF returned from Office.js getFileAsync(Pdf) into PNG screenshots on backend.
        if raw.get("pdf_base64"):
            pdf_bytes = base64.b64decode(raw["pdf_base64"])
            pages = raw.get("pages", "1")
            dpi = int(raw.get("dpi", 150))
            with tempfile.TemporaryDirectory() as tmpdir:
                pdf_path = os.path.abspath(str(Path(tmpdir) / f"{host}_export.pdf"))
                Path(pdf_path).write_bytes(pdf_bytes)
                rendered = render_pdf_pages_to_pngs(
                    pdf_path,
                    pages=pages,
                    dpi=dpi,
                    prefix=f"{host}_js",
                    include_base64=True,
                )
            out = {k: v for k, v in raw.items() if k != "pdf_base64"}
            out.update(rendered)
            return out

        # Save raw base64 PNG screenshots returned by Office.js (PPT/Excel) so UI can display /screenshots/* URLs.
        if isinstance(raw.get("images"), list):
            processed_images: list[dict[str, Any]] = []
            for img in raw["images"]:
                if isinstance(img, dict) and img.get("base64") and not img.get("url"):
                    saved = save_base64_screenshot(
                        img["base64"],
                        prefix=f"{host}_js",
                        ext="png",
                    )
                    processed_images.append({**img, **saved})
                else:
                    processed_images.append(img)
            return {**raw, "images": processed_images}

        # Single image_base64 convenience shape
        if raw.get("image_base64"):
            saved = save_base64_screenshot(raw["image_base64"], prefix=f"{host}_js", ext="png")
            out = {k: v for k, v in raw.items() if k != "image_base64"}
            out["images"] = [saved]
            return out

        return raw

    async def get_status(self) -> dict[str, Any]:
        status: dict[str, Any] = {
            "word": {"running": False},
            "powerpoint": {"running": False},
            "excel": {"running": False},
        }
        for host in ("word", "powerpoint", "excel"):
            if not self.has_client(host):
                continue
            try:
                res = await self.invoke(host, "__status__", {}, timeout=5.0)
                status[host] = {"running": True, "driver": "officejs", **res}
            except Exception as exc:
                status[host] = {"running": True, "driver": "officejs", "error": str(exc)}
        return status


office_js_bridge = OfficeJsBridge()
host_for_tool = _host_for_tool
