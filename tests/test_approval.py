"""Asking before edits, clickable places and the revision list, with a scripted model and no Office."""

from __future__ import annotations

import json

import pytest
from fastapi.testclient import TestClient

from src import agent, goto, permissions, server
from src.config import AppConfig
from tests.test_long_chats import call, chat, run, sent, text  # noqa: F401  (run is a fixture)

ASK = AppConfig(chat_model="m", permission_mode="ask")
DELETE_ALL = json.dumps({"operations": [{"op": "delete", "index": i} for i in range(6)]})


def answer(session, decision, note=""):
    def during(event):
        if event.startswith("event: approval"):
            data = json.loads(event.split("data: ", 1)[1])
            during.asked.append(data)
            assert agent.answer_approval(session["id"], data["id"], decision, note)

    during.asked = []
    return during


def test_auto_mode_does_not_ask(run):  # noqa: F811
    session, asked = chat(), None
    asked = answer(session, "deny")
    run(session, "改", call(), text("ok"), during=asked)
    assert not asked.asked and run.executed == ["word_write_paragraphs"]


def test_ask_mode_runs_after_yes_and_asks_every_time(run):  # noqa: F811
    session = chat()
    during = answer(session, "once")
    run(session, "改", call(), call(), text("ok"), cfg=ASK, during=during)
    assert len(during.asked) == 2 and len(run.executed) == 2 and run.snapshots == 1


def test_no_means_nothing_runs_and_the_model_hears_why(run):  # noqa: F811
    session = chat()
    run(session, "改", call(), text("ok"), cfg=ASK, during=answer(session, "deny", "只改標題"))
    assert run.executed == [] and run.snapshots == 0
    assert "只改標題" in sent(run.requests[1]) and "declined" in sent(run.requests[1])


def test_always_covers_this_chat_but_not_risky_changes(run):  # noqa: F811
    session = chat()
    during = answer(session, "always")
    run(session, "改", call(), call(), call(arguments=DELETE_ALL), text("ok"), cfg=ASK, during=during)
    assert [bool(a["risk"]) for a in during.asked] == [False, True] and len(run.executed) == 3
    other = chat()
    during = answer(other, "once")
    run(other, "改", call(), text("ok"), cfg=ASK, during=during)
    assert len(during.asked) == 1


def test_risky_changes_ask_in_auto_mode(run):  # noqa: F811
    session = chat()
    during = answer(session, "deny")
    run(session, "全刪", call(arguments=DELETE_ALL), text("ok"), during=during)
    assert during.asked[0]["risk"] and run.executed == []


def test_only_large_overwrites_are_risky():
    ask = lambda n, **k: permissions.risk("excel_set_cell_range", {"values": [[1] * 10] * n, **k})  # noqa: E731
    assert not ask(1, allow_overwrite=True) and "50" in ask(5, allow_overwrite=True) and not ask(9)


def test_reading_never_asks(run):  # noqa: F811
    session = chat()
    during = answer(session, "deny")
    run(session, "看", call("word_get_document_text", "{}"), text("ok"), cfg=ASK, during=during)
    assert not during.asked and run.executed == ["word_get_document_text"]


def test_stop_while_waiting_runs_nothing(run):  # noqa: F811
    session = chat()
    run(session, "改", call(), text("ok"), cfg=ASK,
        during=lambda e: e.startswith("event: approval") and agent.request_stop(session["id"]))
    assert run.executed == [] and not agent._PENDING
    assert "not run" in session["messages"][-1]["tool_calls"][0]["result"]


def test_opening_a_file_always_asks_in_a_sidebar(run):  # noqa: F811
    opening = lambda **a: call(name="word_open_or_new", arguments=json.dumps(a))  # noqa: E731
    session = chat()
    during = answer(session, "deny")
    run(session, "做履歷", opening(), text("ok"), during=during)
    assert [c["title"] for c in during.asked] == ["開一個新的 Word 檔案"] and run.executed == []
    during = answer(session, "always")
    run(session, "開", opening(path="uploads/a.docx"), opening(template="學校"), text("ok"), during=during)
    assert [(c["title"], c["lines"]) for c in during.asked] == [("打開 Word 檔案", ["uploads/a.docx"])] and len(run.executed) == 2
    assert permissions.approval("word_open_or_new", {}, None, {}, ask=True) is None  # no sidebar, no one to ask


def test_every_tool_is_labelled_and_described():
    for name in (s["function"]["name"] for s in permissions.TOOL_SCHEMAS):
        assert permissions.describe(name, {})["title"]
        if permissions.changes_file(name, {"app_name": "word"}):
            assert name in permissions._LABELS, name
    card = permissions.describe("office_exec_com", {"code": "doc.Close()"})
    assert card["code"] == "doc.Close()"


@pytest.mark.parametrize(
    "target, want",
    [("p12", ("word", (12,))), ("s0", ("powerpoint", (0,))), ("Sheet1!B5", ("excel", ("Sheet1", "B5"))),
     ("%E9%8A%B7%E5%94%AE!A1:C3", ("excel", ("銷售", "A1:C3"))), ("'a!b'!$B$2", ("excel", ("a!b", "$B$2")))],
)
def test_places(target, want):
    assert goto.parse(target) == want


@pytest.mark.parametrize("target", ["", "x1", "p-1", "Sheet1!", "javascript:alert(1)"])
def test_bad_places(target):
    with pytest.raises(ValueError):
        goto.parse(target)


def test_place_and_revision_endpoints_use_the_sidebars_file(monkeypatch):
    seen = []

    async def resolve(_cfg, _host, url):
        return {"name": "a.docx", "path": url} if url else None

    monkeypatch.setattr(server, "resolve_document", resolve)
    monkeypatch.setattr(goto.word_review, "goto", lambda *a: seen.append(a), raising=False)
    monkeypatch.setattr(goto.excel_analysis, "goto", lambda *a: seen.append(a), raising=False)
    monkeypatch.setitem(server.word_review.HANDLERS, "word_revisions", lambda **k: seen.append(k) or {"total": 0, "revisions": []})
    client, url = TestClient(server.app, base_url="http://127.0.0.1"), r"C:\d\a.docx"
    assert client.post("/api/office/goto", json={"host": "word", "document_url": url, "target": "p3"}).status_code == 200
    assert client.post("/api/office/goto", json={"host": "word", "document_url": url, "target": "表!A1"}).status_code == 200
    assert client.post("/api/office/goto", json={"host": "word", "document_url": url, "target": "??"}).status_code == 400
    assert client.get("/api/office/word/revisions", params={"url": url}).json() == {"total": 0, "revisions": []}
    post = lambda **k: client.post("/api/office/word/revisions", json={"document_url": url, **k}).status_code  # noqa: E731
    assert post(action="accept", indices=[2]) == 200 and post(action="reject", indices=None) == 200
    assert post(action="goto", indices=None) == 400
    assert client.get("/api/office/word/revisions").status_code == 409
    assert seen == [
        (3, url), ("表", "A1", None), {"action": "list", "doc_name": url},
        {"action": "accept", "doc_name": url, "indices": [2]}, {"action": "reject", "doc_name": url, "all": True},
    ]


def test_standing_instructions_reach_only_their_own_app(run):  # noqa: F811
    cfg = AppConfig(chat_model="m", instructions_word="內文用標楷體", instructions_excel="金額加千分位")
    run(chat(), "hi", text("ok"), cfg=cfg)
    assert "內文用標楷體" in sent(run.requests[0]) and "金額加千分位" not in sent(run.requests[0])


CROSS = AppConfig(chat_model="m", cross_app_edit=True)
EXCEL_EDIT = json.dumps({"sheet": 0, "start_cell": "A1", "values": [[1]], "workbook_name": "b.xlsx"})


def test_another_apps_file_needs_the_switch_a_name_and_a_yes(run, monkeypatch):  # noqa: F811
    monkeypatch.setattr(permissions.connectors, "load", dict)
    off = {t["function"]["name"] for t in agent.tools_for_host("word", AppConfig())}
    on = {t["function"]["name"] for t in agent.tools_for_host("word", CROSS)}
    assert "excel_set_cell_range" not in off and {"excel_set_cell_range", "ppt_add_slides"} <= on
    session = chat()
    during = answer(session, "always")
    edit = call("excel_set_cell_range", EXCEL_EDIT)
    run(session, "改", edit, text("no"), during=during)
    assert run.executed == [] and "cannot change Excel" in sent(run.requests[-1])
    run(session, "改", call("excel_set_cell_range", "{}"), edit, edit, text("ok"), cfg=CROSS, during=during)
    assert run.executed == ["excel_set_cell_range"] * 2 and len(during.asked) == 1
    assert "b.xlsx" in during.asked[0]["title"] and "b.xlsx" in during.asked[0]["always"]
    reply = session["messages"][-1]
    assert [(c["host"], c["name"]) for c in reply["other_backups"]] == [("excel", "b.xlsx")] and "backup" not in reply
    assert "workbook_name" in run.requests[-3]["messages"][0]["content"]


def test_connector_calls_ask_even_in_auto_mode(run, monkeypatch):  # noqa: F811
    item = {"name": "筆記", "enabled": True, "error": "", "spec": {}, "tools": [{"name": "add", "description": "", "parameters": {}}]}
    monkeypatch.setattr(permissions.connectors, "load", lambda: {"notes": item})
    used = []

    async def use(name, args):
        used.append(args)
        return {"text": "done", "images": [], "is_error": False}

    monkeypatch.setattr(permissions.connectors, "call", use)
    session, use_it = chat(), call("mcp__notes__add", '{"title": "x"}')
    during = answer(session, "deny")
    run(session, "記下來", use_it, text("ok"), during=during)
    assert used == [] and "筆記" in during.asked[0]["title"] and during.asked[0]["lines"] == ["title：x"]
    during = answer(session, "always")
    run(session, "記下來", use_it, use_it, text("ok"), during=during)
    assert len(used) == 2 and len(during.asked) == 1 and run.snapshots == 0
    assert "mcp__notes__add" in [t["function"]["name"] for t in run.requests[0]["tools"]]


def test_voice_is_sent_to_the_speech_server(monkeypatch):
    seen = {}

    class Speech:
        def __init__(self, **kwargs):
            seen.update(kwargs)
            self.audio = self.transcriptions = self

        async def create(self, **kwargs):
            seen.update(kwargs)
            return type("R", (), {"text": " 你好 "})

    cfg = AppConfig(litellm_api_key="main")
    monkeypatch.setattr(server, "load_config", lambda: cfg)
    monkeypatch.setattr(server, "AsyncOpenAI", Speech)
    client = TestClient(server.app, base_url="http://127.0.0.1")
    send = lambda data=b"abc": client.post("/api/transcribe", files={"file": ("voice.webm", data)})  # noqa: E731
    assert send().status_code == 409
    cfg.speech_model, cfg.speech_base_url = "whisper-1", "http://speech/v1"
    assert send().json() == {"text": "你好"}
    assert seen["base_url"] == "http://speech/v1" and seen["api_key"] == "main" and seen["file"] == ("voice.webm", b"abc")
    assert send(b"").status_code == 400
