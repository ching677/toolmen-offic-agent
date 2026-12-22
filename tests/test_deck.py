"""Writing several slides at once, with a scripted model and a stand-in for PowerPoint."""

from __future__ import annotations

import asyncio
import json
from types import SimpleNamespace as NS

import httpx
import pytest
from openai import BadRequestError

from src import deck
from src.config import AppConfig

SLIDES = [{"title": f"T{i}", "points": f"fact {i}"} for i in range(1, 7)]


@pytest.fixture
def make(monkeypatch):
    """make(answer, **options) -> build result; answer(user_text, attempt_count) gives the tool arguments."""

    def make_(answer, forced_ok=True, **options):
        make_.asked, make_.busy, make_.most, make_.deck = [], 0, 0, ["old"]

        async def create(**kwargs):
            if kwargs["tool_choice"] != "auto" and not forced_ok:
                raise BadRequestError("tool_choice", response=httpx.Response(400, request=httpx.Request("POST", "http://x")), body=None)
            make_.busy += 1
            make_.most = max(make_.most, make_.busy)
            ask = kwargs["messages"][1]["content"]
            make_.asked.append(kwargs["messages"])
            await asyncio.sleep(0.05 if "T1" in ask else 0.01)  # the first is the slowest
            make_.busy -= 1
            got = answer(ask, kwargs)
            if isinstance(got, Exception):
                raise got
            calls = [] if isinstance(got, str) else [NS(function=NS(arguments=json.dumps(got)))]
            message = NS(tool_calls=calls, content=got if isinstance(got, str) else None)
            return NS(choices=[NS(message=message)], usage=NS(prompt_tokens=10, completion_tokens=5))

        def add(slides, position, pres_name):
            assert pres_name == "a.pptx"
            if slides[0]["layout"] == "bad":
                raise ValueError("slides[0]: no such layout")
            at = len(make_.deck) if position is None else position
            make_.deck.insert(at, slides[0]["layout"])
            return {"slides": [{"slide_index": at, "layout": slides[0]["layout"]}]}

        monkeypatch.setattr(deck.ppt_design, "ppt_read_template", lambda name: {"layouts": ["L"]})
        monkeypatch.setattr(deck.ppt_design, "ppt_add_slides", add)
        client = NS(chat=NS(completions=NS(create=create)))
        return asyncio.run(deck.build(client, AppConfig(), "brief!", SLIDES, pres_name="a.pptx", **options))

    return make_


def number(ask):
    return ask.split("Write slide ")[1].split(":")[0]


def test_written_at_once_but_added_in_order(make):
    result, used_in, used_out = make(lambda ask, _: {"layout": number(ask)}, position=0)
    assert make.deck == ["1", "2", "3", "4", "5", "6", "old"] and make.most == deck.AT_ONCE
    assert [s["slide_index"] for s in result["added"]] == [0, 1, 2, 3, 4, 5] and result["failed"] == []
    assert (used_in, used_out) == (60, 30)
    assert "brief!" in make.asked[0][0]["content"] and "6. T6" in make.asked[0][0]["content"]
    assert "fact 1" in make.asked[0][1]["content"] and "fact 2" not in make.asked[0][1]["content"]


def test_refused_slide_is_rewritten_once(make):
    result, *_ = make(lambda ask, _: {"layout": "bad" if number(ask) == "2" and "refused" not in ask else number(ask)})
    assert make.deck == ["old", "1", "2", "3", "4", "5", "6"] and not result["failed"]
    assert any("no such layout" in m[1]["content"] for m in make.asked)


def test_one_failure_does_not_lose_the_others(make):
    result, *_ = make(lambda ask, _: RuntimeError("down") if number(ask) == "3" else {"layout": number(ask)}, position=1)
    assert make.deck == ["old", "1", "2", "4", "5", "6"]
    assert result["failed"] == [{"slide": 3, "title": "T3", "error": "RuntimeError: down"}]


def test_all_failing_is_an_error(make):
    with pytest.raises(RuntimeError, match="down"):
        make(lambda *_: RuntimeError("down"))


def test_models_that_refuse_required_tools_or_answer_in_text(make):
    make(lambda ask, k: f'Here:\n```json\n{{"layout": "{number(ask)}"}}\n```', forced_ok=False)
    assert make.deck == ["old", "1", "2", "3", "4", "5", "6"]


def test_stopping_adds_no_more_slides(make, monkeypatch):
    async def go():
        async def create(**_):
            await asyncio.sleep(60)

        added = []
        monkeypatch.setattr(deck.ppt_design, "ppt_read_template", lambda name: {})
        monkeypatch.setattr(deck.ppt_design, "ppt_add_slides", lambda **k: added.append(k))
        task = asyncio.create_task(deck.build(NS(chat=NS(completions=NS(create=create))), AppConfig(), "", SLIDES))
        await asyncio.sleep(0.1)
        task.cancel()
        with pytest.raises(asyncio.CancelledError):
            await task
        assert not added and len(asyncio.all_tasks()) == 1

    asyncio.run(go())
