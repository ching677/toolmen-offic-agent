from __future__ import annotations

import json
from types import SimpleNamespace as NS

import pytest
from fastapi.testclient import TestClient

from src import agent, server, storage
from src.config import AppConfig
from src.office_js_bridge import OfficeJsBridge
from src.scope import bind_tool_call, match_document, tools_for_host

PPT = {"name": "test.pptx", "path": r"C:\d\test.pptx"}


def test_match_document():
    a = {"name": "a.docx", "path": r"C:\文件\a.docx"}
    b = {"name": "b.docx", "path": "https://x.sharepoint.com/My Docs/b.docx"}
    new = {"name": "文件1", "path": ""}
    docs = [a, b, new]
    assert match_document(docs, b, r"c:\文件\A.docx") is a
    assert match_document(docs, b, "file:///C:/%E6%96%87%E4%BB%B6/a.docx") is a
    assert match_document(docs, a, "https://x.sharepoint.com/My%20Docs/b.docx") is b
    assert match_document(docs, a, r"C:\OneDrive\b.docx") is b
    assert match_document(docs, new, "") is new
    twins = [a, {"name": "a.docx", "path": r"C:\other\a.docx"}]
    assert match_document(twins, twins[1], r"D:\a.docx") is twins[1]


def test_bind_tool_call():
    assert bind_tool_call("ppt_read_slide", {"slide_index": 0}, "powerpoint", PPT)["pres_name"] == PPT["path"]
    assert bind_tool_call("ppt_read_slide", {"pres_name": "b.pptx"}, "powerpoint", PPT)["pres_name"] == "b.pptx"
    assert bind_tool_call("ppt_open_or_new", {}, "powerpoint", PPT) == {}
    assert bind_tool_call("word_get_document_text", {}, "powerpoint", PPT) == {}
    assert bind_tool_call("read_pdf", {"path": "x"}, "powerpoint", PPT) == {"path": "x"}
    assert bind_tool_call("word_write_paragraphs", {}, None, None) == {}
    for name, args in (("word_write_paragraphs", {}), ("office_exec_com", {"app_name": "word"})):
        with pytest.raises(PermissionError):
            bind_tool_call(name, args, "powerpoint", PPT)


def test_cross_app_tools_are_read_only():
    names = {t["function"]["name"] for t in tools_for_host("powerpoint", AppConfig())}
    assert "office_exec_com" not in names  # not offered while it is disabled
    enabled = tools_for_host("powerpoint", AppConfig(allow_raw_com_exec=True))
    assert "office_exec_com" in {t["function"]["name"] for t in enabled}
    assert {"ppt_add_element", "word_get_document_text", "read_pdf"} <= names
    assert not names & {"word_write_paragraphs", "word_manage_styles", "excel_set_cell_range", "word_open_or_new"}


def test_windows_only_tools_are_not_offered_in_officejs_mode():
    names = lambda mode: {t["function"]["name"] for t in tools_for_host("powerpoint", AppConfig(driver_mode=mode))}  # noqa: E731
    assert {"ppt_add_slides", "ppt_build_slides"} <= names("com")
    assert not names("officejs") & {"ppt_add_slides", "ppt_build_slides"} and "ppt_edit_slide_text" in names("officejs")


def _fake_openai(calls: list[tuple[str, dict]], requests: list[dict]):
    """A model that asks for the given tool calls, then answers."""

    async def create(**kwargs):
        requests.append(kwargs)

        async def stream():
            if len(requests) == 1:
                deltas = [
                    NS(index=i, id=f"c{i}", function=NS(name=n, arguments=json.dumps(a)))
                    for i, (n, a) in enumerate(calls)
                ]
                yield NS(usage=None, choices=[NS(delta=NS(content=None, tool_calls=deltas))])
            else:
                yield NS(usage=None, choices=[NS(delta=NS(content="done", tool_calls=None))])

        return stream()

    return lambda **_: NS(chat=NS(completions=NS(create=create)))


def test_powerpoint_chat_cannot_edit_word(tmp_path, monkeypatch):
    async def resolve(_cfg, _host, url):
        return {"name": url.split("\\")[-1], "path": url}

    async def status(_cfg):
        return {
            "word": {"running": True, "active_document": "test.docx", "path": r"C:\d\test.docx"},
            "powerpoint": {"running": True, "active_presentation": PPT["name"], "path": PPT["path"]},
        }

    executed: list[tuple[str, dict]] = []

    async def execute(name, args, _cfg, document=""):
        executed.append((name, args, document))
        return {"text": "{}", "images": [], "is_error": False}

    requests: list[dict] = []
    monkeypatch.setattr(storage, "SESSIONS_DIR", tmp_path)
    monkeypatch.setattr(server, "resolve_document", resolve)
    monkeypatch.setattr(agent, "get_unified_office_status", status)
    monkeypatch.setattr(agent, "execute_tool_async", execute)
    calls = [("word_write_paragraphs", {"operations": []}), ("ppt_add_element", {"slide_index": 0})]
    monkeypatch.setattr(agent, "AsyncOpenAI", _fake_openai(calls, requests))

    with TestClient(server.app, base_url="http://127.0.0.1:8765") as client:
        word = client.post("/api/sessions", json={"host": "word", "document_url": r"C:\d\test.docx"}).json()
        # Even when handed the Word chat's id, the PowerPoint sidebar must get its own chat.
        body = {"session_id": word["id"], "message": "加標題", "host": "powerpoint", "document_url": PPT["path"]}
        res = client.post("/api/chat", json=body)
        assert "cannot change Word" in res.text
        assert executed == [("ppt_add_element", {"slide_index": 0, "pres_name": PPT["path"]}, PPT["path"])]
        assert "test.pptx" in requests[0]["messages"][0]["content"].split("This Chat's Target")[1]

        chats = {s["host"]: s for s in client.get("/api/sessions").json()}
        assert chats["word"]["message_count"] == 0
        assert chats["powerpoint"]["message_count"] == 2 and chats["powerpoint"]["doc"] == PPT

        # Save As: the chat follows the file to its new name.
        body |= {"session_id": chats["powerpoint"]["id"], "document_url": r"C:\d\new.pptx"}
        client.post("/api/chat", json=body)
        assert storage.get_session(chats["powerpoint"]["id"])["doc"]["name"] == "new.pptx"
        assert client.get("/api/office/document", params={"host": "word", "url": "x"}).status_code == 200


def test_bridge_routes_to_the_sidebar_of_the_file():
    bridge, a, b = OfficeJsBridge(), object(), object()
    bridge.register(a, {"host": "word", "document": "/a.docx"})
    bridge.register(b, {"host": "word", "document": "/b.docx"})
    assert bridge._client("word", "/a.docx")["ws"] is a
    assert bridge._client("word")["ws"] is b
    bridge.unregister(b)
    assert bridge._client("word")["ws"] is a and bridge._client("excel") is None


def test_move_chat_to_renamed_file(tmp_path, monkeypatch):
    async def resolve(_cfg, _host, url):
        return {"name": url.split("\\")[-1], "path": url} if url else None

    monkeypatch.setattr(storage, "SESSIONS_DIR", tmp_path)
    monkeypatch.setattr(server, "resolve_document", resolve)
    chat = storage.create_session("old", "word", {"name": "old.docx", "path": r"C:\d\old.docx"})
    with TestClient(server.app, base_url="http://127.0.0.1:8765") as client:

        def move(host, url):
            body = {"host": host, "document_url": url}
            return client.post(f"/api/sessions/{chat['id']}/move", json=body).status_code

        assert move("powerpoint", PPT["path"]) == 400
        assert move("word", "") == 409
        monkeypatch.setitem(agent._ACTIVE_STOPS, chat["id"], None)
        assert move("word", r"C:\d\new.docx") == 409
        monkeypatch.delitem(agent._ACTIVE_STOPS, chat["id"])
        assert storage.get_session(chat["id"])["doc"]["name"] == "old.docx"
        assert move("word", r"C:\d\new.docx") == 200
        assert storage.get_session(chat["id"])["doc"]["name"] == "new.docx"
