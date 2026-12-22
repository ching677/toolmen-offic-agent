"""Connectors against real MCP servers started by the test: one as a command, one over HTTP."""

from __future__ import annotations

import asyncio
import json
import socket
import subprocess
import sys
import time

import httpx
import pytest

from src import config, connectors

LOGIN_SERVER = '''
import secrets, sys, time
from mcp.server.mcpserver import MCPServer
from mcp.server.auth.provider import AccessToken, AuthorizationCode, RefreshToken, construct_redirect_uri
from mcp.server.auth.settings import AuthSettings, ClientRegistrationOptions
from mcp.shared.auth import OAuthToken
port, url = int(sys.argv[1]), f"http://127.0.0.1:{sys.argv[1]}"
class Login:
    clients, codes, access, refresh = {}, {}, {}, {}
    async def get_client(self, i): return self.clients.get(i)
    async def register_client(self, c): self.clients[c.client_id] = c
    async def authorize(self, c, p):
        code = secrets.token_hex(20)
        self.codes[code] = AuthorizationCode(code=code, scopes=[], expires_at=time.time()+60, client_id=c.client_id, code_challenge=p.code_challenge,
            redirect_uri=p.redirect_uri, redirect_uri_provided_explicitly=p.redirect_uri_provided_explicitly, resource=p.resource)
        return construct_redirect_uri(str(p.redirect_uri), code=code, state=p.state, iss=url)
    async def load_authorization_code(self, c, code): return self.codes.get(code)
    def issue(self, c):
        a, r = secrets.token_hex(20), secrets.token_hex(20)
        self.access[a] = AccessToken(token=a, client_id=c.client_id, scopes=[], expires_at=int(time.time())+3600, resource=url+"/mcp")
        self.refresh[r] = RefreshToken(token=r, client_id=c.client_id, scopes=[])
        return OAuthToken(access_token=a, refresh_token=r, expires_in=3600)
    async def exchange_authorization_code(self, c, code): del self.codes[code.code]; return self.issue(c)
    async def load_refresh_token(self, c, r): return self.refresh.get(r)
    async def exchange_refresh_token(self, c, r, scopes): del self.refresh[r.token]; return self.issue(c)
    async def load_access_token(self, t): return self.access.get(t)
    async def revoke_token(self, t): pass
login = Login()
s = MCPServer("t", auth_server_provider=login, auth=AuthSettings(issuer_url=url, resource_server_url=url+"/mcp", validate_token_resource=True,
    client_registration_options=ClientRegistrationOptions(enabled=True)))
@s.tool()
def forget(refresh_too: bool) -> str:
    login.access.clear()
    if refresh_too: login.refresh.clear()
    return "forgot"
s.run("streamable-http", port=port)
'''

SERVER = '''
import sys
from mcp.server.mcpserver import MCPServer
from mcp.server.mcpserver import Image
from mcp.server.mcpserver.exceptions import ToolError
s = MCPServer("t")
n = 0
@s.tool()
def add_page(title: str) -> str:
    """Add a page."""
    global n; n += 1
    return f"{title} #{n}"
@s.tool()
def broken() -> str:
    raise ToolError("no such page")
@s.tool()
def picture() -> Image:
    return Image(data=b"x", format="png")
if len(sys.argv) > 1: s.run("streamable-http", port=int(sys.argv[1]))
else: s.run()
'''


@pytest.fixture
def server(tmp_path, monkeypatch):
    monkeypatch.setattr(config, "DATA_DIR", tmp_path / "data")
    path = tmp_path / "server.py"
    path.write_text(SERVER, encoding="utf-8")
    return path


def free_port():
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def command(path):
    return json.dumps({"mcpServers": {"筆記": {"command": sys.executable, "args": [str(path)], "env": {"SECRET": "abc"}}}})


def test_command_connector(server):
    async def go():
        [added] = await connectors.add(command(server), "")
        assert added["error"] == "" and added["tools"] == ["add_page", "broken", "picture"] and added["tokens"] > 0
        assert added["name"] == "筆記" and "abc" not in json.dumps(connectors.listing())
        names = [s["function"]["name"] for s in connectors.schemas()]
        assert names[0] == "mcp__connector__add_page" and connectors.owner(names[0])[1:] == ("筆記", "add_page")
        assert (await connectors.call(names[0], {"title": "A"}))["text"] == "A #1"
        assert (await connectors.call(names[0], {"title": "B"}))["text"] == "B #2"  # the same connection
        bad = await connectors.call(names[1], {})
        assert bad["is_error"] and "no such page" in bad["text"]
        assert (await connectors.call(names[2], {}))["images"][0]["mime_type"] == "image/png"
        await connectors.change("connector", False)
        assert connectors.schemas() == [] and not connectors._open
        assert (await connectors.call(names[0], {}))["is_error"]
        await connectors.change("connector", True)
        assert (await connectors.call(names[0], {"title": "C"}))["text"] == "C #1"
        await connectors.remove("connector")
        assert connectors.listing() == [] and not connectors._open

    asyncio.run(asyncio.wait_for(go(), 40))


def start(path, port):
    proc = subprocess.Popen([sys.executable, str(path), str(port)], stderr=subprocess.DEVNULL, stdout=subprocess.DEVNULL)
    for _ in range(100):
        with socket.socket() as s:
            if s.connect_ex(("127.0.0.1", port)) == 0:
                return proc
        time.sleep(0.1)
    raise AssertionError("server did not start")


def test_signing_in_refreshing_and_signing_out(server, monkeypatch):
    port, opened = free_port(), []
    server.write_text(LOGIN_SERVER, encoding="utf-8")

    async def browser(url):
        opened.append(url)

        async def visit():
            async with httpx.AsyncClient(follow_redirects=True) as c:
                await c.get(url)

        browser.task = asyncio.create_task(visit())

    monkeypatch.setattr(connectors, "_open_browser", browser)

    async def go():
        proc = start(server, port)
        name = "mcp__notes__forget"
        try:
            [added] = await connectors.add(f"http://127.0.0.1:{port}/mcp", "Notes")
            assert added["error"] == "" and added["tools"] == ["forget"] and len(opened) == 1
            assert (await connectors.call(name, {"refresh_too": False}))["text"] == "forgot"
            await connectors.close()
            again = await connectors.call(name, {"refresh_too": True})  # got a new token without the browser
            assert again["text"] == "forgot" and len(opened) == 1
            gone = await connectors.call(name, {"refresh_too": True})
            assert gone["is_error"] and "重新連線" in gone["text"] and len(opened) == 1  # a chat never opens the browser
            assert (await connectors.connect("notes"))["error"] == "" and len(opened) == 2
            assert (await connectors.call(name, {"refresh_too": False}))["text"] == "forgot"
            await connectors.remove("notes")
            [added] = await connectors.add(f"http://127.0.0.1:{port}/mcp", "Notes")
            assert added["error"] == "" and len(opened) == 3  # removing it also forgot the login
        finally:
            await connectors.close()
            proc.kill()

    asyncio.run(asyncio.wait_for(go(), 50))


def test_http_connector_reconnects_after_the_server_restarts(server):
    port = free_port()

    async def go():
        proc = start(server, port)
        try:
            [added] = await connectors.add(f"http://127.0.0.1:{port}/mcp", "My Notes", "s3cret-key")
            assert added["error"] == "" and added["id"] == "my_notes" and "s3cret-key" not in json.dumps(added)
            assert (await connectors.call("mcp__my_notes__add_page", {"title": "A"}))["text"] == "A #1"
            proc.kill()
            proc.wait()
            assert (await connectors.call("mcp__my_notes__add_page", {"title": "A"}))["is_error"]
            proc = start(server, port)
            assert (await connectors.call("mcp__my_notes__add_page", {"title": "A"}))["text"] == "A #1"
        finally:
            await connectors.close()
            proc.kill()

    asyncio.run(asyncio.wait_for(go(), 50))


def test_failures_are_kept_and_explained(server):
    async def go():
        text = json.dumps({"mcpServers": {"x": {"command": "no-such-command-xyz"}, "y": {"url": "http://127.0.0.1:9/mcp"}}})
        x, y = await connectors.add(text)
        assert "找不到這個指令" in x["error"] and y["error"] and connectors.schemas() == []

    asyncio.run(asyncio.wait_for(go(), 40))


@pytest.mark.parametrize("text", ["", "ftp://x/y", "{bad", "{}", '{"mcpServers": {"a": 1}}', '{"url": "file:///c:/x"}'])
def test_bad_settings(text):
    with pytest.raises(ValueError):
        connectors.parse(text)


def test_google_style_settings():
    item = connectors.parse('{"mcpServers":{"drive":{"serverUrl":"https://drivemcp.googleapis.com/mcp/v1","oauth":{"clientId":"i","clientSecret":"s"}}}}')
    assert item["drive"]["oauth"] == {"client_id": "i", "client_secret": "s", "issuer": "https://accounts.google.com"}
