"""Memory, skills on demand, pictures, the Excel log and chat export, without Office."""

from __future__ import annotations

import base64
import io
import json

import pytest
from fastapi.testclient import TestClient
from PIL import Image

from src import agent, assistant_tools, config, permissions, server, storage
from src.config import AppConfig
from tests.test_approval import answer
from tests.test_long_chats import bad_request, call, chat, run, sent, text  # noqa: F401  (run is a fixture)

CFG = AppConfig(chat_model="m")


@pytest.fixture
def skills(tmp_path, monkeypatch):
    folder = tmp_path / "skills"
    folder.mkdir()
    monkeypatch.setattr(storage, "SKILLS_DIR", folder)
    return folder


def test_memory_reaches_later_chats_until_it_is_deleted(run):  # noqa: F811
    run(chat(), "記住", call("remember", json.dumps({"text": "報告都用標楷體"})), text("ok"), cfg=CFG)
    assert run.executed == [] and [n["text"] for n in assistant_tools.notes()] == ["報告都用標楷體"]
    run(chat(), "hi", text("ok"), cfg=CFG)
    assert "- 報告都用標楷體" in sent(run.requests[-1])
    off = AppConfig(chat_model="m", memory_enabled=False)
    run(chat(), "hi", text("ok"), cfg=off)
    assert "- 報告都用標楷體" not in sent(run.requests[-1])
    assert "remember" not in {t["function"]["name"] for t in run.requests[-1]["tools"]}
    client = TestClient(server.app, base_url="http://127.0.0.1")
    note = client.get("/api/memory").json()[0]
    assert client.delete(f"/api/memory/{note['id']}").json() == [] == assistant_tools.notes()
    assert client.post("/api/memory", json={"text": "x" * 301}).status_code == 400
    assert client.post("/api/memory", json={"text": " 喜歡\n短句 "}).json()[0]["text"] == "喜歡 短句"


def test_memory_has_a_limit(run):  # noqa: F811
    for i in range(assistant_tools.MAX_NOTES):
        assistant_tools.remember(f"第 {i} 件")
    assert assistant_tools.remember("第 3 件")["already_known"]
    with pytest.raises(ValueError, match="full"):
        assistant_tools.remember("再一件")


def test_built_in_skills_are_short_and_complete(skills):
    built_in = storage.list_skills()
    assert len(built_in) >= 11 and all(s["builtin"] and s["description"] and s["body"] and s["app"] in ("word", "excel", "powerpoint") for s in built_in)
    names = {s["function"]["name"] for s in permissions.TOOL_SCHEMAS}
    for s in built_in:
        assert len(s["body"]) < 900 and storage._sanitize_skill_name(s["name"]) == s["name"]
        for word in s["body"].split("`")[1::2]:  # a skill must not name a tool that does not exist
            assert not word.startswith(("word_", "excel_", "ppt_")) or word in names, (s["name"], word)


def test_own_skill_replaces_the_built_in_one(skills):
    (skills / "全文校對.md").write_text("我的規則", encoding="utf-8")
    (skills / "舊的.md").write_text("---\n一條分隔線開頭的舊技能", encoding="utf-8")
    found = {s["name"]: s for s in storage.list_skills()}
    assert found["全文校對"]["builtin"] is False and found["全文校對"]["body"] == "我的規則" and not found["全文校對"]["description"]
    assert found["舊的"]["body"].startswith("---")


def test_skills_are_read_only_when_needed(run, skills, monkeypatch):  # noqa: F811
    monkeypatch.setattr(agent, "list_skills", storage.list_skills)
    (skills / "always.md").write_text("永遠遵守", encoding="utf-8")
    run(chat(), "校對", call("read_skill", '{"name": "全文校對"}'), text("ok"), cfg=CFG)
    first, second = run.requests[-2:]
    assert "永遠遵守" in sent(first) and "`全文校對`" in sent(first) and "簡報檢查" not in sent(first)
    assert "不要只看開頭" not in sent(first) and "不要只看開頭" in sent(second)
    run(chat(), "/全文校對 第一章", text("ok"), cfg=CFG)
    assert "不要只看開頭" in sent(run.requests[-1])


def test_saving_a_skill_always_asks(run, skills):  # noqa: F811
    args = json.dumps({"name": "月報", "description": "做月報時用", "instructions": "先列數字"})
    session = chat()
    no = answer(session, "deny")
    run(session, "存", call("save_skill", args), text("ok"), cfg=CFG, during=no)
    assert "先列數字" in str(no.asked[0]) and not list(skills.glob("*.md"))
    run(session, "存", call("save_skill", args), text("ok"), cfg=CFG, during=answer(session, "once"))
    saved = next(s for s in storage.list_skills() if s["name"] == "月報")
    assert (saved["description"], saved["body"], saved["builtin"]) == ("做月報時用", "先列數字", False)
    run(session, "存", call("save_skill", args), text("ok"), cfg=CFG, during=answer(session, "once"))
    assert "exists" in session["messages"][-1]["tool_calls"][0]["result"]


@pytest.fixture
def picture(tmp_path, monkeypatch):
    monkeypatch.setattr(agent, "UPLOADS_DIR", tmp_path)
    Image.new("RGBA", (4000, 2000), (255, 0, 0, 128)).save(tmp_path / "圖.png")
    return str(tmp_path / "圖.png")


def turn(session, message, images, *replies, run):
    """Like run(), for a message with pictures."""
    original = agent.run_agent_turn
    agent.run_agent_turn = lambda s, m, c: original(s, m, c, images)
    try:
        return run(session, message, *replies, cfg=CFG)
    finally:
        agent.run_agent_turn = original


def test_a_picture_is_shown_once_and_named_later(run, picture):  # noqa: F811
    session = chat()
    turn(session, "這是什麼", [picture], text("紅色"), run=run)
    block = run.requests[-1]["messages"][-1]["content"]
    assert block[0]["text"].startswith("這是什麼") and block[1]["type"] == "image_url"
    raw = base64.b64decode(block[1]["image_url"]["url"].split(",")[1])
    assert Image.open(io.BytesIO(raw)).size == (1600, 800)
    run(session, "再說一次", text("紅色"), cfg=CFG)
    past = run.requests[-1]["messages"]
    assert all(isinstance(m["content"], str) for m in past) and "[Image attached:" in past[1]["content"]


def test_a_model_without_vision_still_answers(run, picture):  # noqa: F811
    session = chat()
    turn(session, "這是什麼", [picture], bad_request("image input is not supported"), text("看不到圖"), run=run)
    assert session["messages"][-1]["content"] == "看不到圖" and "incomplete" not in session["messages"][-1]
    assert isinstance(run.requests[-1]["messages"][-1]["content"], str)


def test_a_broken_picture_is_an_error_not_a_crash(run, picture):  # noqa: F811
    session = chat()
    turn(session, "看", [picture + "x"], run=run)
    assert session["messages"][-1]["incomplete"]["reason"] == "error"


def test_excel_log_lists_only_what_changed(run, monkeypatch):  # noqa: F811
    logged = []
    monkeypatch.setattr(agent.excel_log, "append", lambda rows, name: logged.append((rows, name)))
    doc = {"name": "b.xlsx", "path": r"C:\d\b.xlsx"}
    write = call("excel_set_cell_range", json.dumps({"start_cell": "A1", "values": [[1]]}))
    delete = call("excel_modify_sheet_structure", json.dumps({"action": "delete_rows", "index": 1}))

    def go(on):
        session = storage.create_session(host="excel", doc=doc)
        cfg = AppConfig(chat_model="m", excel_change_log=on)
        run(session, "=填表", write, call("excel_get_info", "{}"), delete, text("ok"), cfg=cfg, during=answer(session, "deny"))

    go(False)
    assert logged == []
    go(True)
    assert len(logged) == 1 and logged[0][1] == doc["path"] and len(logged[0][0]) == 1
    assert logged[0][0][0][0] == "=填表" and logged[0][0][0][1].startswith("寫入儲存格")


def test_export_and_mentions(run, tmp_path, monkeypatch):  # noqa: F811
    monkeypatch.setattr(config, "WORKSPACE_DIR", tmp_path)
    session = chat()
    run(session, "改/標題?", call(), text("改好了"), cfg=CFG)
    client = TestClient(server.app, base_url="http://127.0.0.1")
    path = client.post(f"/api/sessions/{session['id']}/export").json()["path"]
    written = (tmp_path / path.split("/")[1]).read_text(encoding="utf-8")
    assert "## 我\n\n改/標題?" in written and "改好了" in written and "- word_write_paragraphs" in written
    assert client.post("/api/sessions/nope/export").status_code == 404

    async def resolve(*_a):
        return {"name": "b.xlsx", "path": ""}

    monkeypatch.setattr(server, "resolve_document", resolve)
    monkeypatch.setattr(server, "list_files", lambda _f: {"files": [{"path": "uploads/a.pdf"}]})
    monkeypatch.setattr(server.places, "listing", lambda *a: [{"label": "銷售", "insert": "@工作表「銷售」", "kind": "工作表"}])
    assert [m["insert"] for m in client.get("/api/mentions?host=excel").json()] == ["@工作表「銷售」", "@uploads/a.pdf"]
    monkeypatch.setattr(server.places, "listing", lambda *a: 1 / 0)
    assert [m["insert"] for m in client.get("/api/mentions?host=excel").json()] == ["@uploads/a.pdf"]
