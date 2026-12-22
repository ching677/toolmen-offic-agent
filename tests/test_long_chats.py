"""Long chats, unfinished replies and restoring a file, with a scripted model and no Office."""

from __future__ import annotations

import asyncio
import json
from types import SimpleNamespace as NS

import httpx
import pytest
from fastapi.testclient import TestClient
from openai import BadRequestError

from src import agent, backup, config, context, server, storage
from src.config import AppConfig

DOC = {"name": "a.docx", "path": r"C:\d\a.docx"}


def text(content, finish="stop"):
    return [NS(usage=None, choices=[NS(delta=NS(content=content, tool_calls=None), finish_reason=finish)])]


def call(name="word_write_paragraphs", arguments='{"operations": []}'):
    tc = NS(index=0, id="c", function=NS(name=name, arguments=arguments))
    return [NS(usage=None, choices=[NS(delta=NS(content=None, tool_calls=[tc]), finish_reason="tool_calls")])]


def bad_request(message):
    return BadRequestError(message, response=httpx.Response(400, request=httpx.Request("POST", "http://x")), body=None)


@pytest.fixture
def run(tmp_path, monkeypatch):
    """run(session, message, *model_replies) -> events. Requests are kept in run.requests."""
    monkeypatch.setattr(storage, "SESSIONS_DIR", tmp_path / "sessions")
    monkeypatch.setattr(config, "DATA_DIR", tmp_path)
    storage.SESSIONS_DIR.mkdir()

    async def status(_cfg):
        return {"word": {"running": True, "active_document": DOC["name"], "path": DOC["path"]}}

    async def execute(name, args, _cfg, document=""):
        run_.executed.append(name)
        return {"text": run_.tool_result, "images": [], "is_error": False}

    def snapshot(session_id, host, doc):
        run_.snapshots += 1
        where = backup.folder(session_id)
        where.mkdir(parents=True, exist_ok=True)
        (where / f"b{run_.snapshots}.docx").write_text("x")
        return {"id": f"b{run_.snapshots}", "file": f"b{run_.snapshots}.docx", **doc}

    monkeypatch.setattr(agent, "get_unified_office_status", status)
    monkeypatch.setattr(agent, "execute_tool_async", execute)
    monkeypatch.setattr(agent, "effective_driver", lambda _cfg: "com")
    monkeypatch.setattr(agent, "list_skills", lambda: [])
    monkeypatch.setattr(backup, "snapshot", snapshot)

    def run_(session, message, *replies, cfg=None, during=None):
        replies = list(replies)

        async def create(**kwargs):
            # A copy: later steps shorten the live messages.
            run_.requests.append(json.loads(json.dumps(kwargs)))
            reply = replies.pop(0)
            if isinstance(reply, Exception):
                raise reply
            if not kwargs.get("stream"):
                return NS(choices=[NS(message=NS(content=reply))], usage=NS(prompt_tokens=7, completion_tokens=3))

            async def stream():
                for chunk in reply:
                    if isinstance(chunk, Exception):
                        raise chunk
                    if chunk == "hang":
                        await asyncio.sleep(60)
                    yield chunk

            return stream()

        async def go():
            events = []
            async for e in agent.run_agent_turn(session, message, cfg or AppConfig(chat_model="m")):
                events.append(e)
                if during:
                    during(e)
            return "".join(events)

        monkeypatch.setattr(agent, "AsyncOpenAI", lambda **_: NS(chat=NS(completions=NS(create=create))))
        return asyncio.run(asyncio.wait_for(go(), 20))

    run_.requests, run_.executed, run_.snapshots, run_.tool_result = [], [], 0, "{}"
    return run_


def sent(request):
    return "\n".join(str(m["content"]) for m in request["messages"])


def chat(*pairs):
    session = storage.create_session(host="word", doc=DOC)
    for user, reply in pairs:
        session["messages"] += [{"role": "user", "content": user}, {"role": "assistant", "content": reply}]
    return session


def test_long_chat_is_summarised_once_and_kept_for_the_user(run):
    session = chat(("標題用紅色", "好" * 9000), ("第二題", "好" * 9000), ("最近的問題", "最近的回答"))
    run(session, "繼續寫", "<think>嗯</think>使用者要紅色標題", text("done"))
    assert len(run.requests) == 2 and "標題用紅色" in sent(run.requests[0])
    assert "tools" not in run.requests[0]
    asked = run.requests[1]["messages"]
    assert "使用者要紅色標題" in asked[0]["content"] and "嗯" not in asked[0]["content"]
    assert "好好" not in sent(run.requests[1])
    assert [m["content"] for m in asked[1:]] == ["最近的問題", "最近的回答", "繼續寫"]

    saved = storage.get_session(session["id"])
    assert len(saved["messages"]) == 8 and saved["messages"][0]["content"] == "標題用紅色"
    assert saved["stats"] == {"input_tokens": 7, "output_tokens": 3}
    run(saved, "再來", text("ok"))
    assert len(run.requests) == 3 and "使用者要紅色標題" in sent(run.requests[2])


def test_short_chat_is_not_summarised(run):
    run(chat(("hi", "hello")), "再來", text("ok"))
    assert len(run.requests) == 1 and "hello" in sent(run.requests[0])


def test_failed_summary_falls_back_to_the_full_chat(run):
    out = run(chat(("a", "好" * 25000)), "b", RuntimeError("down"), text("ok"))
    assert "event: done" in out and "好好" in sent(run.requests[1])


def test_context_error_shortens_and_retries(run):
    run.tool_result = "字" * 8000
    session = chat(("舊問題", "舊" * 5000))
    out = run(session, "讀檔", call("word_get_document_text", "{}"), bad_request("maximum context length is 8192"), "摘要", text("好了"))
    assert "event: error" not in out and "好了" in out
    before, after = run.requests[1], run.requests[3]
    assert len(sent(after)) < len(sent(before)) * 0.7 and "摘要" in sent(after)
    assert "incomplete" not in session["messages"][-1]
    # A model that never accepts it must end in a clear message, not a loop.
    out = run(chat(), "x", *[bad_request("context_length_exceeded")] * 3)
    assert "模型上下文長度" in out


def test_tool_results_are_shortened_oldest_first():
    def step(i, n):
        fn = {"name": "t", "arguments": "{}"}
        return [
            {"role": "assistant", "content": None, "tool_calls": [{"id": str(i), "type": "function", "function": fn}]},
            {"role": "tool", "tool_call_id": str(i), "content": "字" * n},
        ]

    steps = step(1, 5000) + step(2, 5000)
    assert not context.shrink_tool_results(steps, 20000)
    assert context.shrink_tool_results(steps, 6000)
    assert len(steps[1]["content"]) < 500 and len(steps[3]["content"]) == 5000
    context.shrink_tool_results(steps, 3000)
    assert sum(map(context.message_tokens, steps)) <= 3000 and "Shortened" in steps[3]["content"]


def test_error_keeps_finished_steps_and_next_turn_knows(run):
    session = chat()
    out = run(session, "改標題", call(), RuntimeError("connection lost"))
    assert "event: error" in out and "event: done" in out
    record = storage.get_session(session["id"])["messages"][-1]
    assert record["tool_calls"][0]["name"] == "word_write_paragraphs" and record["tool_calls"][0]["result"] == "{}"
    assert record["incomplete"]["reason"] == "error" and "connection lost" in record["incomplete"]["message"]
    run(session, "繼續", text("好"))
    assert "did not finish" in sent(run.requests[-1]) and "word_write_paragraphs" in sent(run.requests[-1])
    assert "incomplete" not in session["messages"][-1]


def test_step_limit_and_cut_off_reply_are_marked(run):
    session = chat()
    run(session, "x", *[call()] * agent.MAX_TOOL_TURNS)
    assert session["messages"][-1]["incomplete"] == {"reason": "limit"}
    assert run.snapshots == 1  # one copy per reply, before its first edit
    run(session, "y", text("半句", finish="length"))
    assert session["messages"][-1]["incomplete"] == {"reason": "length"}


def test_stop_ends_at_once_while_the_model_is_silent(run):
    session = chat()
    out = run(session, "x", text("開頭") + ["hang"], during=lambda e: agent.request_stop(session["id"]))
    assert "event: done" in out and "event: error" not in out
    assert session["messages"][-1]["content"] == "開頭"
    assert session["messages"][-1]["incomplete"] == {"reason": "stopped"} and not agent.is_running(session["id"])


def test_cut_off_arguments_are_not_run(run):
    run(chat(), "x", call(arguments='{"operations": [{"op"'), text("ok"))
    assert run.executed == [] and run.snapshots == 0 and "not valid JSON" in sent(run.requests[1])


def test_failed_backup_does_not_block_the_edit(run, monkeypatch):
    monkeypatch.setattr(backup, "snapshot", lambda *a: 1 / 0)
    session = chat()
    run(session, "x", call(), text("ok"))
    assert run.executed == ["word_write_paragraphs"] and session["messages"][-1]["backup_error"]


def test_which_calls_need_a_backup():
    def edits(name, **args):
        return backup.edits_document(name, {"doc_name": DOC["path"], **args}, "word", DOC)

    assert edits("word_write_paragraphs") and edits("word_manage_styles", action="update")
    assert edits("word_header_footer", action="set") and not edits("word_header_footer")
    assert not edits("word_get_document_text") and not edits("word_manage_styles", action="list")
    assert not edits("word_write_paragraphs", doc_name="other.docx") and not edits("word_open_or_new")
    assert not edits("excel_set_cell_range") and not edits("read_pdf")
    assert edits("office_exec_com", app_name="word", document=DOC["path"])


def test_restore_and_undo(run, monkeypatch):
    session = chat()
    for question in ("一", "二", "三"):
        run(session, question, call(), text("ok"))
    session["summary"] = {"text": "第二次改了標題", "upto": 4}
    storage.save_session(session)
    calls = []

    def restore(session_id, host, doc, copy):
        calls.append(copy["id"])
        return {"in_place": doc["path"] == copy["path"], "name": doc["name"], "before": {**copy, "id": "now"}}

    monkeypatch.setattr(backup, "restore", restore)
    with TestClient(server.app, base_url="http://127.0.0.1:8765") as client:
        url = f"/api/sessions/{session['id']}/restore"
        assert client.post(url, json={"backup_id": "../x"}).status_code == 404
        monkeypatch.setitem(agent._ACTIVE_STOPS, session["id"], None)
        assert client.post(url, json={"backup_id": "b2"}).status_code == 409
        monkeypatch.delitem(agent._ACTIVE_STOPS, session["id"])

        after = client.post(url, json={"backup_id": "b2"}).json()["session"]
        assert [bool(m.get("reverted")) for m in after["messages"]] == [False, False, False, True, False, True]
        assert "summary" not in after  # it described edits that are gone
        undone = client.post(url, json={"backup_id": "now"}).json()["session"]
        assert not any(m.get("reverted") for m in undone["messages"]) and "undo_restore" not in undone
        assert calls == ["b2", "now"]

        client.post(url, json={"backup_id": "b3"})
        session = storage.get_session(session["id"])
        run(session, "四", text("ok"))
        assert "reverted the file" in sent(run.requests[-1]) and "undo_restore" not in session

        client.delete(f"/api/sessions/{session['id']}")
        assert not backup.folder(session["id"]).exists()
