"""Tools from other MCP servers (Notion, Google Drive, a local command...) offered inside the sidebar's chat."""

from __future__ import annotations

import asyncio
import json
import os
import re
import webbrowser
from contextlib import asynccontextmanager
from typing import Any, AsyncIterator, Awaitable, Callable
from urllib.parse import urlsplit

import mcp.types as types
from mcp import Client, StdioServerParameters
from mcp.client.oauth import BrowserAuth, FileOAuthStore, OAuthError, RegisteredClient, ServerSettings
from mcp.client.stdio import stdio_client
from mcp.client.streamable_http import create_mcp_http_client, streamable_http_client

from . import config
from .context import estimate_tokens

PREFIX = "mcp__"
CALL_TIMEOUT = 120.0
CONNECT_TIMEOUT = 60.0
SIGN_IN_TIMEOUT = 320.0  # the user signs in to the service in their browser

# One open connection per connector, so servers that remember things between calls work.
_open: dict[str, tuple[asyncio.Task[None], Client, asyncio.Event, asyncio.AbstractEventLoop]] = {}


def _file():
    return config.DATA_DIR / "connectors.json"


def load() -> dict[str, dict[str, Any]]:
    try:
        saved = json.loads(_file().read_text(encoding="utf-8"))
        return saved if isinstance(saved, dict) else {}
    except (OSError, ValueError):
        return {}


def _save(items: dict[str, dict[str, Any]]) -> None:
    path = _file()
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(temp, path)


def parse(text: str, name: str = "", token: str = "") -> dict[str, dict[str, Any]]:
    """Accept an address, or the JSON that MCP servers print in their setup guide."""
    text = text.strip()
    if text.startswith("{"):
        try:
            data = json.loads(text)
        except ValueError as exc:
            raise ValueError(f"設定的 JSON 格式不正確：{exc}") from exc
        servers = data.get("mcpServers") or data.get("servers") or data
        if "command" in servers or "url" in servers or "serverUrl" in servers:
            servers = {name or "connector": servers}
    else:
        servers = {name or (urlsplit(text).hostname or ""): {"url": text}}
    out = {}
    for label, spec in servers.items():
        if not isinstance(spec, dict):
            raise ValueError("看不懂這份設定，請貼上網址或 mcpServers JSON")
        url = str(spec.get("url") or spec.get("serverUrl") or "").strip()
        if spec.get("command"):
            item: dict[str, Any] = {
                "command": str(spec["command"]),
                "args": [str(a) for a in spec.get("args") or []],
                "env": {str(k): str(v) for k, v in (spec.get("env") or {}).items()},
            }
        elif urlsplit(url).scheme in ("http", "https") and urlsplit(url).hostname:
            item = {"url": url, "headers": {str(k): str(v) for k, v in (spec.get("headers") or {}).items()}}
            if token:
                item["headers"]["Authorization"] = f"Bearer {token}"
            if isinstance(oauth := spec.get("oauth"), dict):
                item["oauth"] = {
                    "client_id": oauth.get("clientId") or oauth.get("client_id"),
                    "client_secret": oauth.get("clientSecret") or oauth.get("client_secret"),
                    "issuer": oauth.get("issuer")
                    or ("https://accounts.google.com" if urlsplit(url).hostname.endswith(".googleapis.com") else None),
                }
                if not item["oauth"]["client_id"] or not item["oauth"]["issuer"]:
                    raise ValueError("oauth 需要 clientId 和 issuer")
        else:
            raise ValueError("請貼上 http(s) 網址或 mcpServers JSON")
        out[(name if len(servers) == 1 and name else str(label)) or "connector"] = item
    if not out:
        raise ValueError("設定裡沒有任何連接器")
    return out


def _slug(name: str, taken: set[str]) -> str:
    base = re.sub(r"[^a-z0-9]+", "_", name.lower()).strip("_")[:20] or "connector"
    slug, n = base, 2
    while slug in taken:
        slug, n = f"{base}_{n}", n + 1
    return slug


class SignInNeeded(Exception):
    pass


async def _open_browser(url: str) -> None:
    await asyncio.to_thread(webbrowser.open, url)


async def _no_browser(_url: str) -> None:
    raise SignInNeeded("登入已過期，請到「設定 → 連接器」按「重新連線」")


@asynccontextmanager
async def _client(spec: dict[str, Any], open_url: Callable[[str], Awaitable[None]]) -> AsyncIterator[Client]:
    if spec.get("command"):
        params = StdioServerParameters(command=spec["command"], args=spec["args"], env=spec["env"] or None)
        # The packaged app has no console, so there is no stderr to pass on.
        with open(os.devnull, "w", encoding="utf-8") as quiet:
            async with Client(stdio_client(params, errlog=quiet), validate_tool_results=False) as client:
                yield client
        return
    auth = None
    if not any(k.lower() == "authorization" for k in spec["headers"]):
        oauth = spec.get("oauth")
        auth = BrowserAuth(
            "Office Agent",
            store=FileOAuthStore(config.DATA_DIR / "connector_logins", encryption_key=None),
            server_settings={spec["url"]: ServerSettings(client=RegisteredClient(**oauth))} if oauth else None,
            open_url=open_url,
        )
    async with create_mcp_http_client(headers=spec["headers"], auth=auth) as http:
        async with Client(streamable_http_client(spec["url"], http_client=http), validate_tool_results=False) as client:
            yield client


def _reason(exc: BaseException) -> str:
    while isinstance(exc, BaseExceptionGroup) and exc.exceptions:
        exc = exc.exceptions[0]
    cause: BaseException | None = exc
    while cause:
        if isinstance(cause, SignInNeeded):
            return str(cause)
        cause = cause.__cause__ or cause.__context__
    if isinstance(exc, FileNotFoundError):
        return "找不到這個指令，請先安裝（例如 npx 需要 Node.js）"
    if isinstance(exc, TimeoutError):
        return "等太久沒有回應"
    if isinstance(exc, OAuthError):
        return f"登入失敗：{exc}"
    return str(exc)[:300] or type(exc).__name__


async def _connect(slug: str, spec: dict[str, Any], sign_in: bool) -> Client:
    current = _open.get(slug)
    if current and not current[0].done() and current[3] is asyncio.get_running_loop():
        return current[1]
    ready: asyncio.Future[Client] = asyncio.get_running_loop().create_future()
    stop = asyncio.Event()

    async def hold() -> None:
        # The connection must be opened and closed by the same task.
        try:
            async with _client(spec, _open_browser if sign_in else _no_browser) as client:
                ready.set_result(client)
                await stop.wait()
        except BaseException as exc:
            if not ready.done():
                ready.set_exception(ConnectionError(_reason(exc)))
            if isinstance(exc, asyncio.CancelledError):
                raise

    task = asyncio.create_task(hold())
    try:
        client = await asyncio.wait_for(asyncio.shield(ready), SIGN_IN_TIMEOUT if sign_in else CONNECT_TIMEOUT)
    except BaseException as exc:
        task.cancel()
        if ready.done() and not ready.cancelled():
            ready.exception()
        if isinstance(exc, TimeoutError):
            raise ConnectionError(_reason(exc)) from exc
        raise
    _open[slug] = (task, client, stop, asyncio.get_running_loop())
    return client


async def close(slug: str | None = None) -> None:
    for key in [slug] if slug else list(_open):
        if (item := _open.pop(key, None)) and item[3] is asyncio.get_running_loop():
            item[2].set()
            await asyncio.wait({item[0]}, timeout=5)
            item[0].cancel()


async def _read_tools(client: Client) -> list[dict[str, Any]]:
    tools, cursor = [], None
    while True:
        page = await client.list_tools(cursor=cursor)
        tools += [
            {"name": t.name, "description": (t.description or "")[:1000], "parameters": t.input_schema}
            for t in page.tools
        ]
        cursor = page.next_cursor
        if not cursor:
            return tools


async def connect(slug: str) -> dict[str, Any]:
    """Connect, letting the user sign in if the service asks, and remember its tools."""
    items = load()
    if slug not in items:
        raise KeyError(slug)
    await close(slug)
    try:
        client = await _connect(slug, items[slug]["spec"], sign_in=True)
        tools, error = await asyncio.wait_for(_read_tools(client), CONNECT_TIMEOUT), ""
    except Exception as exc:
        tools, error = items[slug].get("tools", []), _reason(exc)
    items = load()  # it may have changed while the user was signing in
    if slug in items:
        items[slug].update(tools=tools, error=error)
        _save(items)
        return describe(slug, items[slug])
    await close(slug)
    raise KeyError(slug)


async def add(text: str, name: str = "", token: str = "") -> list[dict[str, Any]]:
    items, slugs = load(), []
    for label, spec in parse(text, name.strip(), token.strip()).items():
        slug = _slug(label, set(items))
        items[slug] = {"name": label, "spec": spec, "enabled": True, "tools": [], "error": ""}
        slugs.append(slug)
    _save(items)
    return list(await asyncio.gather(*map(connect, slugs)))


async def change(slug: str, enabled: bool) -> dict[str, Any]:
    items = load()
    items[slug]["enabled"] = enabled
    _save(items)
    if not enabled:
        await close(slug)
    return describe(slug, items[slug])


async def remove(slug: str) -> None:
    items = load()
    spec = items.pop(slug)["spec"]
    _save(items)
    await close(slug)
    if spec.get("url") and not any(i["spec"].get("url") == spec["url"] for i in items.values()):
        store = FileOAuthStore(config.DATA_DIR / "connector_logins", encryption_key=None)
        await BrowserAuth("Office Agent", store=store).for_server(spec["url"]).delete_tokens()


def describe(slug: str, item: dict[str, Any]) -> dict[str, Any]:
    """What the settings page may see: never tokens, headers or environment values."""
    spec = item["spec"]
    where = urlsplit(spec["url"]).hostname if spec.get("url") else " ".join(re.split(r"[\\/]", part)[-1] for part in [spec["command"], *spec["args"][:3]])
    return {
        "id": slug,
        "name": item["name"],
        "where": where,
        "enabled": item["enabled"],
        "error": item["error"],
        "tools": [t["name"] for t in item["tools"]],
        "tokens": estimate_tokens(json.dumps(item["tools"], ensure_ascii=False)) if item["tools"] else 0,
    }


def listing() -> list[dict[str, Any]]:
    return [describe(slug, item) for slug, item in load().items()]


def _tool_names() -> dict[str, tuple[str, dict[str, Any], dict[str, Any]]]:
    """Name offered to the model -> connector, its settings, the tool."""
    out: dict[str, tuple[str, dict[str, Any], dict[str, Any]]] = {}
    for slug, item in load().items():
        if not item["enabled"]:
            continue
        for i, tool in enumerate(item["tools"]):
            # Model APIs allow 64 letters, digits, _ and -.
            name = PREFIX + slug + "__" + re.sub(r"[^A-Za-z0-9_-]", "_", tool["name"])
            if len(name) > 64 or name in out:
                name = f"{name[:60]}_{i}"
            out[name] = (slug, item, tool)
    return out


def schemas() -> list[dict[str, Any]]:
    return [
        {
            "type": "function",
            "function": {
                "name": name,
                "description": f"[{item['name']}] {tool['description']}",
                "parameters": tool["parameters"] or {"type": "object", "properties": {}},
            },
        }
        for name, (_, item, tool) in _tool_names().items()
    ]


def owner(name: str) -> tuple[str, str, str] | None:
    """(connector id, its label, the tool's own name) for a connector's tool."""
    found = _tool_names().get(name) if name.startswith(PREFIX) else None
    return (found[0], found[1]["name"], found[2]["name"]) if found else None


async def call(name: str, args: dict[str, Any]) -> dict[str, Any]:
    found = _tool_names().get(name)
    if not found:
        return {"text": json.dumps({"error": f"Unknown tool: {name}"}), "images": [], "is_error": True}
    slug, item, tool = found
    try:
        client = await _connect(slug, item["spec"], sign_in=False)
        result = await client.call_tool(tool["name"], args, read_timeout_seconds=CALL_TIMEOUT)
    except Exception as exc:
        await close(slug)  # the next call starts with a new connection
        error = f"{item['name']}: {_reason(exc)}"
        return {"text": json.dumps({"error": error}, ensure_ascii=False), "images": [], "is_error": True}
    texts, images = [], []
    for block in result.content:
        if isinstance(block, types.TextContent):
            texts.append(block.text)
        elif isinstance(block, types.ImageContent):
            images.append({"url": "", "path": "", "base64": block.data, "mime_type": block.mime_type})
        elif isinstance(block, types.EmbeddedResource) and isinstance(block.resource, types.TextResourceContents):
            texts.append(block.resource.text)
        elif isinstance(block, types.ResourceLink):
            texts.append(f"{block.name}: {block.uri}")
    if not texts and result.structured_content is not None:
        texts.append(json.dumps(result.structured_content, ensure_ascii=False))
    return {"text": "\n".join(texts) or "(no text)", "images": images, "is_error": bool(result.is_error)}
