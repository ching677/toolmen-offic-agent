from __future__ import annotations

from contextlib import asynccontextmanager
from typing import Any, AsyncIterator

import mcp.types as types
from mcp.server.lowlevel import Server
from mcp.server.streamable_http_manager import StreamableHTTPSessionManager

from . import __version__
from .config import any_folder, load_config
from .office_js_bridge import host_for_tool
from .permissions import READ_ONLY
from .tool_registry import available_tools, execute_tool_async


async def _on_list_tools(
    _ctx: Any,
    _params: types.PaginatedRequestParams | None,
) -> types.ListToolsResult:
    tools = [
        types.Tool(
            name=s["function"]["name"],
            description=s["function"].get("description", ""),
            input_schema=s["function"].get("parameters", {"type": "object", "properties": {}}),
            # Lets the agent on the other side decide when to ask its user.
            annotations=types.ToolAnnotations(
                read_only_hint=s["function"]["name"] in READ_ONLY
                or (host_for_tool(s["function"]["name"]) is None and s["function"]["name"] not in ("write_text_file", "office_exec_com"))
            ),
        )
        for s in available_tools(load_config())
    ]
    return types.ListToolsResult(tools=tools)


async def _on_call_tool(
    _ctx: Any,
    params: types.CallToolRequestParams,
) -> types.CallToolResult:
    cfg = load_config()
    any_folder.set(True)
    res = await execute_tool_async(params.name, dict(params.arguments or {}), cfg)
    content: list[types.TextContent | types.ImageContent] = [
        types.TextContent(type="text", text=res["text"])
    ]
    for img in res.get("images", []):
        if img.get("base64"):
            content.append(
                types.ImageContent(
                    type="image",
                    data=img["base64"],
                    mime_type=img.get("mime_type", "image/png"),
                )
            )
    return types.CallToolResult(content=content, is_error=bool(res.get("is_error", False)))


mcp_server = Server(
    "toolmen-offic-agent",
    version=__version__,
    instructions=(
        "Works on the Word, PowerPoint and Excel files the user has open on this Windows computer. To create or edit such a file, "
        "use these tools instead of scripts or your own Office automation, which open extra windows. "
        "Start with word_get_info, ppt_get_info or excel_get_info. Work in the file that is open; open or create another "
        "one only when the user asks for it or none is open, and only once per task. "
        "To make a new presentation, use ppt_create_deck first, even if you have a pptx skill, and do not write a pptxgenjs, python-pptx "
        "or other script for it: one call writes the file from a JSON description, without opening PowerPoint; edit the JSON and call "
        "again to change it. Use another way only if the user asks for it or the tool cannot do what is needed, and say why. To start "
        "from the user's template, use the other ppt_ tools. Files may be anywhere in the user's folders; give full paths. "
        "ppt_verify_slides and ppt_screenshot take `path` to check a file that is not open, also from several agents at once. "
        "Do not start PowerPoint from a script of your own: its Quit() closes the files in use here. "
        "Check the result with the screenshot tools rather than by converting files."
    ),
    on_list_tools=_on_list_tools,
    on_call_tool=_on_call_tool,
)

_session_manager: StreamableHTTPSessionManager | None = None


class _McpAsgiApp:
    async def __call__(self, scope: Any, receive: Any, send: Any) -> None:
        if _session_manager is None:
            raise RuntimeError("MCP session manager is not running.")
        await _session_manager.handle_request(scope, receive, send)


mcp_asgi_app = _McpAsgiApp()


@asynccontextmanager
async def mcp_lifespan() -> AsyncIterator[None]:
    global _session_manager
    manager = StreamableHTTPSessionManager(
        app=mcp_server,
        json_response=True,
        stateless=True,
    )
    _session_manager = manager
    try:
        async with manager.run():
            yield
    finally:
        _session_manager = None
