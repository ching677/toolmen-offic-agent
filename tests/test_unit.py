from __future__ import annotations

import base64
import ctypes
import datetime
import json
import socket
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import httpx
import pymupdf as fitz
import pytest
from cryptography import x509
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import rsa
from fastapi.testclient import TestClient
from starlette.websockets import WebSocketDisconnect

import tray
from src import ocr_dialog
from src.config import AppConfig, UPLOADS_DIR, WORKSPACE_DIR, safe_resolve_path
from src.ocr import detect_garbled_or_empty_page, read_pdf
from src.office.common import bgr_to_hex, hex_to_bgr
from src.server import app
from src.tool_registry import TOOL_SCHEMAS, execute_tool, execute_tool_async, get_handler_names


def test_color_hex_bgr_roundtrip():
    assert hex_to_bgr("#FF0000") == 0x0000FF
    assert hex_to_bgr("#00FF00") == 0x00FF00
    assert hex_to_bgr("#0000FF") == 0xFF0000
    assert bgr_to_hex(hex_to_bgr("#1A2B3C")) == "#1A2B3C"
    assert hex_to_bgr("#F00") == 0x0000FF


def test_safe_resolve_path_blocks_traversal():
    with pytest.raises(ValueError):
        safe_resolve_path("../secret.txt")
    with pytest.raises(ValueError):
        safe_resolve_path("uploads/../../Windows/System32/drivers/etc/hosts")
    with pytest.raises(ValueError):
        safe_resolve_path(r"C:\Windows\win.ini")
    ok = safe_resolve_path("uploads/sample.pdf")
    assert ok.parent == UPLOADS_DIR.resolve()
    ok_ws = safe_resolve_path("out.md", for_write=True)
    assert ok_ws.parent == WORKSPACE_DIR.resolve()


def test_detect_garbled_or_empty_page():
    is_bad, _ = detect_garbled_or_empty_page("")
    assert is_bad
    is_bad, _ = detect_garbled_or_empty_page("short text")
    assert is_bad
    is_bad, _ = detect_garbled_or_empty_page("abc \ufffd\ufffd\ufffd\ufffd defghijklmnopqrstuvwxyz 123456")
    assert is_bad
    is_bad, reason = detect_garbled_or_empty_page("2005 6 62 6 12 8 9 10 2011 3 4 5 7")
    assert is_bad and "ToUnicode" in reason
    is_bad, _ = detect_garbled_or_empty_page(
        "這是一份正常的繁體中文農業研究報告，內容探討栽培管理與產量提升之關係，具備完整文字層與說明。"
    )
    assert not is_bad


def test_read_pdf_auto_and_ocr_cache():
    pdf_path = UPLOADS_DIR / "_unit_test_sample.pdf"
    UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
    # Create 2-page PDF: page 1 has normal text, page 2 is blank (triggers OCR)
    doc = fitz.open()
    p1 = doc.new_page()
    p1.insert_text(
        (72, 72),
        "This is a clean English PDF page with plenty of readable prose for text extraction testing.",
    )
    doc.new_page()  # blank -> triggers Chandra OCR
    doc.save(str(pdf_path))
    doc.close()

    call_count = 0

    def fake_create(**_kwargs):
        nonlocal call_count
        call_count += 1
        return SimpleNamespace(
            choices=[SimpleNamespace(message=SimpleNamespace(content="OCR 辨識結果：測試成功"))]
        )

    fake_cfg = AppConfig(
        litellm_base_url="http://localhost:4000/v1",
        litellm_api_key="test-key",
        ocr_model="chandra",
    )

    try:
        with patch("src.ocr.OpenAI") as mock_openai:
            mock_openai.return_value.chat.completions.create.side_effect = fake_create
            res1 = read_pdf("uploads/_unit_test_sample.pdf", mode="auto", config=fake_cfg)
            assert res1["pages"][0]["method"] == "text"
            assert res1["pages"][1]["method"] == "chandra_ocr"
            assert "OCR 辨識結果" in res1["markdown"]
            assert call_count == 1

            # Second call should hit OCR disk cache
            res2 = read_pdf("uploads/_unit_test_sample.pdf", mode="auto", config=fake_cfg)
            assert res2["pages"][1]["method"] == "ocr_cached"
            assert call_count == 1
    finally:
        pdf_path.unlink(missing_ok=True)
        out_md = WORKSPACE_DIR / "_unit_test_sample_extracted.md"
        out_md.unlink(missing_ok=True)


def test_tool_schemas_and_handlers_match():
    names = [s["function"]["name"] for s in TOOL_SCHEMAS]
    assert len(names) == len(set(names)), "Duplicate tool names detected"
    handlers = set(get_handler_names())
    assert set(names) == handlers, f"Mismatch: schema-only={set(names)-handlers}, handler-only={handlers-set(names)}"
    for schema in TOOL_SCHEMAS:
        assert schema["type"] == "function"
        fn = schema["function"]
        assert fn["description"]
        assert fn["parameters"]["type"] == "object"
        assert isinstance(fn["parameters"]["properties"], dict)


def test_office_exec_com_disabled_by_default():
    cfg = AppConfig(allow_raw_com_exec=False)
    res = execute_tool("office_exec_com", {"app_name": "word", "code": "result = 1"}, config=cfg)
    assert res["is_error"] is True
    assert "disabled" in res["text"].lower()


def test_fastapi_endpoints_crud():
    client = TestClient(app, base_url="http://127.0.0.1:8765")

    assert "officejs-driver.js" not in client.get("/").text  # no browser version
    r = client.get("/?host=word")
    assert "officejs-driver.js?v=" in r.text
    assert r.status_code == 200
    assert "toolmen-offic-agent" in r.text

    r = client.get("/api/config")
    assert r.status_code == 200
    assert "chat_model" in r.json()

    r = client.get("/api/office/status")
    assert r.status_code == 200
    body = r.json()
    assert {"word", "powerpoint", "excel"}.issubset(body.keys())

    # Sessions CRUD
    s = client.post("/api/sessions", json={"name": "Unit Test Session"})
    assert s.status_code == 200
    sid = s.json()["id"]
    assert any(x["id"] == sid for x in client.get("/api/sessions").json())
    assert client.get(f"/api/sessions/{sid}").status_code == 200
    assert client.post(f"/api/sessions/{sid}/clear").status_code == 200
    assert client.delete(f"/api/sessions/{sid}").status_code == 200

    # Files upload + list + delete
    up = client.post("/api/files/upload", files={"file": ("_unit_test.txt", b"hello", "text/plain")})
    assert up.status_code == 200
    fpath = up.json()["path"]
    assert any(f["path"] == fpath for f in client.get("/api/files").json()["files"])
    dl = client.get("/api/files/download", params={"path": fpath})
    assert dl.status_code == 200 and dl.content == b"hello"
    assert client.delete("/api/files", params={"path": fpath}).status_code == 200

    # Skills CRUD
    sk = client.post("/api/skills", json={"name": "unit-skill", "content": "# Test skill"})
    assert sk.status_code == 200
    assert any(x["name"] == "unit-skill" for x in client.get("/api/skills").json())
    assert client.delete("/api/skills/unit-skill").status_code == 200


def test_parallel_chandra_ocr():
    pdf_path = UPLOADS_DIR / "_unit_parallel_ocr.pdf"
    UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
    doc = fitz.open()
    for _ in range(3):
        doc.new_page()
    doc.save(str(pdf_path))
    doc.close()

    lock = threading.Lock()
    active = 0
    max_active = 0

    def fake_create(**_kwargs):
        nonlocal active, max_active
        with lock:
            active += 1
            max_active = max(max_active, active)
        time.sleep(0.15)
        with lock:
            active -= 1
        return SimpleNamespace(
            choices=[SimpleNamespace(message=SimpleNamespace(content="併發 OCR 頁面內容"))]
        )

    cfg = AppConfig(
        litellm_base_url="http://localhost:4000/v1",
        litellm_api_key="test-key",
        ocr_model="chandra",
        ocr_concurrency=3,
    )
    try:
        with patch("src.ocr.OpenAI") as mock_openai:
            mock_openai.return_value.chat.completions.create.side_effect = fake_create
            res1 = read_pdf("uploads/_unit_parallel_ocr.pdf", mode="ocr", config=cfg)
            assert [p["page"] for p in res1["pages"]] == [1, 2, 3]
            assert all(p["method"] == "chandra_ocr" for p in res1["pages"])
            assert max_active >= 2, f"Expected concurrent OCR calls, got max_active={max_active}"

            res2 = read_pdf("uploads/_unit_parallel_ocr.pdf", mode="ocr", config=cfg)
            assert all(p["method"] == "ocr_cached" for p in res2["pages"])
    finally:
        pdf_path.unlink(missing_ok=True)
        (WORKSPACE_DIR / "_unit_parallel_ocr_extracted.md").unlink(missing_ok=True)


def test_mcp_streamable_http_endpoints():
    headers = {"Accept": "application/json, text/event-stream"}
    with TestClient(app, base_url="http://127.0.0.1:8765") as client:
        init_res = client.post(
            "/mcp",
            headers=headers,
            follow_redirects=False,
            json={
                "jsonrpc": "2.0",
                "id": 1,
                "method": "initialize",
                "params": {
                    "protocolVersion": "2025-03-26",
                    "capabilities": {},
                    "clientInfo": {"name": "pytest", "version": "1.0"},
                },
            },
        )
        assert init_res.status_code == 200, f"Unexpected status {init_res.status_code}: {init_res.text}"
        assert init_res.json()["result"]["serverInfo"]["name"] == "toolmen-offic-agent"

        list_res = client.post(
            "/mcp",
            headers=headers,
            follow_redirects=False,
            json={"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}},
        )
        assert list_res.status_code == 200
        tool_names = {t["name"] for t in list_res.json()["result"]["tools"]}
        for required in (
            "word_insert_image",
            "word_header_footer",
            "word_page_setup",
            "word_table_merge",
            "word_format_runs",
            "word_update_toc",
            "excel_manage_cells",
            "ppt_screenshot",
            "read_pdf",
        ):
            assert required in tool_names

        call_res = client.post(
            "/mcp",
            headers=headers,
            follow_redirects=False,
            json={
                "jsonrpc": "2.0",
                "id": 3,
                "method": "tools/call",
                "params": {"name": "list_files", "arguments": {"folder": "all"}},
            },
        )
        assert call_res.status_code == 200
        assert not call_res.json()["result"].get("isError", False)

        # Verify /ws/officejs handshake in same lifespan (StreamableHTTPSessionManager runs once per instance)
        with client.websocket_connect("/ws/officejs", headers={"Host": "127.0.0.1:8765"}) as ws:
            ws.send_json({"type": "hello", "host": "excel", "platform": "Mac"})
            ack = ws.receive_json()
            assert ack == {"type": "hello_ack", "host": "excel"}


@pytest.mark.anyio
async def test_officejs_dual_driver_bridge():
    # Build synthetic 1-page PDF to simulate Mac Word getFileAsync(Pdf) screenshot response
    pdf_doc = fitz.open()
    page = pdf_doc.new_page()
    page.insert_text((72, 72), "Mac Office.js PDF screenshot test")
    pdf_b64 = base64.b64encode(pdf_doc.tobytes()).decode("ascii")
    pdf_doc.close()

    from pathlib import Path
    from src.office_js_bridge import office_js_bridge

    created_files: list[Path] = []
    cfg = AppConfig(driver_mode="officejs")

    class FakeWs:
        def __init__(self):
            self.sent = []

        async def send_json(self, msg):
            self.sent.append(msg)
            if msg["type"] == "rpc_request":
                if msg["tool"] == "word_get_info":
                    office_js_bridge.handle_message(
                        self,
                        {
                            "type": "rpc_response",
                            "id": msg["id"],
                            "ok": True,
                            "result": {"name": "MacDoc.docx", "platform": "Mac", "page_count": 1},
                        },
                    )
                elif msg["tool"] == "word_screenshot":
                    office_js_bridge.handle_message(
                        self,
                        {
                            "type": "rpc_response",
                            "id": msg["id"],
                            "ok": True,
                            "result": {"pdf_base64": pdf_b64, "pages": "1", "dpi": 100},
                        },
                    )

    ws = FakeWs()
    office_js_bridge.register(ws, {"host": "word", "platform": "Mac", "supported_sets": {"WordApi 1.5": True}})
    try:
        info = await execute_tool_async("word_get_info", {}, cfg)
        assert not info["is_error"]
        assert json.loads(info["text"])["platform"] == "Mac"

        shot = await execute_tool_async("word_screenshot", {"pages": "1", "dpi": 100}, cfg)
        assert not shot["is_error"]
        assert len(shot["images"]) == 1
        assert shot["images"][0]["url"].startswith("/screenshots/")
        p = Path(shot["images"][0]["path"])
        assert p.exists() and p.read_bytes()[:8] == b"\x89PNG\r\n\x1a\n"
        created_files.append(p)
    finally:
        office_js_bridge.unregister(ws)
        for p in created_files:
            p.unlink(missing_ok=True)


def test_blocks_requests_from_other_websites():
    with TestClient(app, base_url="http://127.0.0.1:8765") as client:
        assert client.get("/api/config").status_code == 200
        assert client.get("/api/config", headers={"Origin": "http://127.0.0.1:8765"}).status_code == 200
        for origin in ("https://evil.example", "http://127.0.0.1:9999", "null"):
            assert client.get("/api/config", headers={"Origin": origin}).status_code == 403
            assert client.post("/mcp", headers={"Origin": origin}, json={}).status_code == 403
        # DNS rebinding: the attacker's own name resolves to 127.0.0.1, so Origin matches Host.
        rebound = {"Host": "evil.example:8765", "Origin": "http://evil.example:8765"}
        assert client.get("/api/config", headers=rebound).status_code == 403
        evil_ws = {"Host": "127.0.0.1:8765", "Origin": "https://evil.example"}
        with pytest.raises(WebSocketDisconnect):
            with client.websocket_connect("/ws/officejs", headers=evil_ws):
                pass


def _free_port() -> int:
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def test_server_runner_restarts_and_serves_real_websocket():
    # TestClient bypasses uvicorn, so it cannot notice a missing websocket library.
    from websockets.sync.client import connect

    runner = tray.ServerRunner("127.0.0.1", _free_port())
    try:
        for _ in range(2):
            runner.start("false")
            init = httpx.post(
                f"{runner.base_url}/mcp",
                headers={"Accept": "application/json, text/event-stream"},
                json={"jsonrpc": "2.0", "id": 1, "method": "tools/list", "params": {}},
            )
            assert init.status_code == 200
            with connect(runner.base_url.replace("http", "ws") + "/ws/officejs") as ws:
                ws.send(json.dumps({"type": "hello", "host": "word", "platform": "Mac"}))
                assert json.loads(ws.recv())["type"] == "hello_ack"
            runner.stop()
    finally:
        runner.stop()


@pytest.mark.filterwarnings("ignore::pytest.PytestUnhandledThreadExceptionWarning")
def test_server_runner_reports_busy_port():
    with socket.socket() as busy:
        busy.bind(("127.0.0.1", 0))
        busy.listen()
        with pytest.raises(RuntimeError, match="port"):
            tray.ServerRunner("127.0.0.1", busy.getsockname()[1]).start("false")


MCP_CALL = {
    "headers": {"Accept": "application/json, text/event-stream"},
    "json": {"jsonrpc": "2.0", "id": 1, "method": "tools/list", "params": {}},
}


def _certificate(folder: Path) -> dict[str, str]:
    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    name = x509.Name([x509.NameAttribute(x509.NameOID.COMMON_NAME, "localhost")])
    now = datetime.datetime.now(datetime.timezone.utc)
    cert = (
        x509.CertificateBuilder().subject_name(name).issuer_name(name).public_key(key.public_key()).serial_number(1)
        .not_valid_before(now - datetime.timedelta(days=1)).not_valid_after(now + datetime.timedelta(days=1))
        .sign(key, hashes.SHA256())
    )
    (folder / "a.crt").write_bytes(cert.public_bytes(serialization.Encoding.PEM))
    (folder / "a.key").write_bytes(
        key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8, serialization.NoEncryption())
    )
    return {"ssl_certfile": str(folder / "a.crt"), "ssl_keyfile": str(folder / "a.key")}


def test_sidebar_https_and_mcp_http_run_together(tmp_path, monkeypatch):
    files = _certificate(tmp_path)
    monkeypatch.setattr(tray, "load_config", lambda: AppConfig(**files))
    port = _free_port()
    runner = tray.ServerRunner("127.0.0.1", port)
    try:
        for _ in range(2):  # and again after a restart
            runner.start("true")
            assert (runner.base_url, runner.mcp_url) == (f"https://localhost:{port}", f"http://127.0.0.1:{port + 1}")
            with ThreadPoolExecutor(4) as pool:
                calls = [
                    pool.submit(httpx.post, f"{url}/mcp", verify=False, timeout=20, **MCP_CALL)
                    for url in (runner.base_url, runner.mcp_url) * 2
                ]
                assert [c.result().status_code for c in calls] == [200] * 4
            assert httpx.get(f"{runner.base_url}/?host=word", verify=False).status_code == 200
            blocked = httpx.get(f"{runner.mcp_url}/api/config", headers={"Origin": "https://evil.example"})
            assert blocked.status_code == 403
            runner.stop()
    finally:
        runner.stop()


def test_mcp_uses_the_main_port_when_the_next_one_is_taken():
    port = _free_port()
    runner = tray.ServerRunner("127.0.0.1", port)
    with socket.create_server(("127.0.0.1", port + 1)):
        try:
            runner.start("false")
            assert runner.mcp_url == runner.base_url
            assert httpx.post(f"{runner.mcp_url}/mcp", **MCP_CALL).status_code == 200
        finally:
            runner.stop()


def test_ocr_settings_never_touch_the_chat_model():
    cfg = AppConfig(litellm_base_url="http://a/v1", litellm_api_key="k1", ocr_model="chandra")
    assert ocr_dialog.shown_values(cfg) == ("http://a/v1", "k1", "chandra")
    linked = ocr_dialog.values_to_save(" http://a/v1 ", "k1", "chandra", cfg)
    assert linked == {"ocr_base_url": "", "ocr_api_key": "", "ocr_model": "chandra"}
    # Another server without a key must not receive the LiteLLM key.
    other = AppConfig(**{**cfg.to_dict(), **ocr_dialog.values_to_save("http://b/v1", "", "m", cfg)})
    assert (other.effective_ocr_base_url(), other.effective_ocr_api_key()) == ("http://b/v1", "EMPTY")
    assert (other.litellm_base_url, other.litellm_api_key) == ("http://a/v1", "k1")
    assert ocr_dialog.shown_values(other) == ("http://b/v1", "", "m")
    for url, model in (("b/v1", "m"), ("", "m"), ("http://", "m"), ("http://b/v1", " ")):
        with pytest.raises(ValueError):
            ocr_dialog.values_to_save(url, "", model, cfg)


def test_only_one_copy_per_port_and_the_port_frees_again():
    port = _free_port()
    assert tray.is_first_instance(port)
    mine = tray._mutex_handle
    assert not tray.is_first_instance(port) and tray._mutex_handle is None
    ctypes.windll.kernel32.CloseHandle(ctypes.c_void_p(mine))
    assert tray.is_first_instance(port)
    ctypes.windll.kernel32.CloseHandle(ctypes.c_void_p(tray._mutex_handle))
    assert tray.running_copy(port) is None


def test_page_names_its_version():
    page = TestClient(app, base_url="http://127.0.0.1:8765").get("/?host=word").text
    assert f"v{tray.__version__}</span>" in page and "{{VERSION}}" not in page


def test_tray_urls():
    assert tray.build_base_url("127.0.0.1", 8765, True) == "https://localhost:8765"
    assert tray.build_base_url("127.0.0.1", 8765, False) == "http://127.0.0.1:8765"
    server = json.loads(tray.build_mcp_json("http://127.0.0.1:8765"))["mcpServers"]["toolmen-offic-agent"]
    assert server == {"type": "http", "url": "http://127.0.0.1:8765/mcp"}


def test_saving_one_setting_keeps_env_values(tmp_path, monkeypatch):
    from src import config

    monkeypatch.setattr(config, "CONFIG_FILE", tmp_path / "config.json")
    config.save_config({"use_https": "false"})
    monkeypatch.setenv("LITELLM_API_KEY", "from-env")
    assert config.load_config().litellm_api_key == "from-env"
    config.save_config({"litellm_api_key": "typed"})
    cfg = config.load_config()
    assert (cfg.litellm_api_key, cfg.use_https) == ("typed", "false")


def test_mcp_offers_raw_com_only_when_enabled(monkeypatch):
    from src import mcp_mount

    for allowed in (False, True):
        monkeypatch.setattr(mcp_mount, "load_config", lambda: AppConfig(allow_raw_com_exec=allowed))
        with TestClient(app, base_url="http://127.0.0.1:8765") as client:
            res = client.post(
                "/mcp",
                headers={"Accept": "application/json, text/event-stream"},
                json={"jsonrpc": "2.0", "id": 1, "method": "tools/list", "params": {}},
            )
        names = {t["name"] for t in res.json()["result"]["tools"]}
        assert ("office_exec_com" in names) is allowed and "word_page_border" in names


def test_wrap_ooxml():
    from xml.etree import ElementTree

    from src.office.word import wrap_ooxml

    para = "<w:p><w:r><w:t>獎狀</w:t></w:r></w:p>"
    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    whole = f"<w:document {ns}><w:body>{para}</w:body></w:document>"
    for xml in (para, para * 2, f"<w:body>{para}</w:body>", '<?xml version="1.0"?>\n' + whole, para.replace("<w:p>", f"<w:p {ns}>")):
        wrapped = wrap_ooxml(xml)
        ElementTree.fromstring(wrapped)
        assert wrapped.count("<w:body>") == 1 and "獎狀" in wrapped
        assert wrap_ooxml(wrapped) == wrapped
