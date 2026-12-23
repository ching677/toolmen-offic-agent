"""ppt_create_deck without PowerPoint: what is written, what is refused, and where MCP calls may read and write."""

from __future__ import annotations

import contextvars
import json
import os
from pathlib import Path

import pytest
from PIL import Image
from pptx import Presentation

from src import config, tool_registry
from src.config import AppConfig, safe_resolve_path
from src.office import files, ppt_deck
from src.scope import tools_for_host


def over_mcp(fn, *args, **kwargs):
    def inner():
        config.any_folder.set(True)
        return fn(*args, **kwargs)

    return contextvars.copy_context().run(inner)


def make(path, **args):
    return over_mcp(ppt_deck.ppt_create_deck, str(path), check=False, **args)


@pytest.fixture(autouse=True)
def no_powerpoint(monkeypatch):
    monkeypatch.setattr(ppt_deck, "get_active_app", lambda _prog_id: None)


def everything(picture="photo.jpg"):
    box = {"left": 50, "top": 100, "width": 300, "height": 200}
    return {
        "colors": {"accent1": "#0E6F85", "sand": "#fbf6ea"},
        "styles": {"title": {"color": "accent1"}, "note": {"font_size": 11, "italic": True}},
        "repeat": [{"type": "text", **box, "text": "頁 {page}", "style": "note"}],
        "slides": [
            {"title": "封面", "repeat": False, "background": {"from": "accent1", "to": "accent1-40"}, "notes": "講稿"},
            {
                "title": {"text": "內容", "font_size": 30},
                "background": "sand",
                "elements": [
                    {"type": "text", **box, "runs": [{"text": "粗", "bold": True}, {"text": "連結", "link": "https://example.com"}]},
                    {"type": "shape", **box, "shape": "oval", "fill": "accent2+40", "text": "圓\n形", "shadow": True, "name": "圓"},
                    {"type": "line", **{**box, "height": 0}, "arrow": "end"},
                    {"type": "image", **box, "image": picture, "radius": 12, "alt_text": "照片"},
                    {"type": "table", **box, "zebra": "background2", "data": [["a", {"text": "b", "colspan": 2}], ["1", "2", "3"]]},
                    {"type": "cards", **box, "accent": "accent3", "items": [{"title": "一", "text": "甲"}, {"title": "二", "paragraphs": [{"text": "乙", "bullet": True}]}]},
                    *(
                        {"type": "chart", **box, "chart_type": kind, "categories": ["x", "y"], "series": [{"name": "s", "values": [1, 2]}], "labels": True}
                        for kind in ppt_deck.CHARTS
                    ),
                ],
            },
        ],
    }


def test_one_file_describes_the_whole_deck(tmp_path):
    Image.new("RGB", (4000, 1000), "red").save(tmp_path / "photo.jpg")
    (tmp_path / "deck.json").write_text(json.dumps(everything(), ensure_ascii=False), encoding="utf-8-sig")
    out = make("成果", spec_path=str(tmp_path / "deck.json"))
    assert Path(out["path"]) == tmp_path / "成果.pptx" and out["slides"] == 2
    deck = Presentation(out["path"])
    first, second = deck.slides
    assert (first.shapes.title.text, first.notes_slide.notes_text_frame.text) == ("封面", "講稿")
    assert len(first.shapes) == 1  # without the repeated text
    shapes = {s.name: s for s in second.shapes}
    assert 'type="slidenum"' in second.shapes[0]._element.xml  # behind the title and the rest
    assert shapes["圓"].text_frame.text == "圓\n形" and shapes["Card 2: 二"].text_frame.text == "二\n乙"
    picture = next(s for s in second.shapes if s.shape_type == 13)
    assert picture.image.size == (2600, 650)  # a phone photo is scaled down
    assert picture.crop_left == pytest.approx(0.3125, abs=0.001) and picture.crop_top == 0
    assert picture.width * 200 == picture.height * 300  # the place asked for
    table = next(s for s in second.shapes if s.has_table).table
    assert table.cell(0, 1).is_merge_origin and table.cell(1, 2).text == "3"
    assert sum(s.has_chart for s in second.shapes) == len(ppt_deck.CHARTS)
    assert not list(tmp_path.glob("~*"))


def test_all_mistakes_are_told_at_once_and_nothing_is_written(tmp_path):
    box = {"left": 1, "top": 1, "width": 50, "height": 50}
    spec = {
        "slides": [
            {"title": "a", "elements": [
                {"type": "text", **box, "text": "x", "fontsize": 3},
                {"type": "image", **box, "image": "no.png"},
                {"type": "shape", "left": 1, "top": 1, "width": 5},
                {"type": "text", **box, "text": "x", "color": "accnt1"},
                {"type": "text", **box, "text": "x", "link": "file:///c:/x"},
            ]},
            {"titel": "b"},
        ]
    }  # fmt: skip
    with pytest.raises(ValueError) as error:
        make(tmp_path / "x.pptx", spec=spec)
    text = str(error.value)
    assert text.startswith("6 problem(s), nothing was written")
    for part in ("elements[0]", "did you mean 'font_size'", "no.png", "needs height", "accnt1", "link must", "slides[1]", "did you mean 'title'"):
        assert part in text
    assert not list(tmp_path.iterdir())
    for bad in ({"spec": {"slides": []}}, {"spec": "{oops"}, {}, {"spec": {"slides": [{}]}, "spec_path": "x.json"}):
        with pytest.raises(ValueError):
            make(tmp_path / "x.pptx", **bad)


def test_it_repeats_its_own_file_but_not_somebodys_work(tmp_path):
    file, spec = tmp_path / "x.pptx", {"slides": [{"title": "一"}]}
    make(file, spec=spec)
    make(file, spec={"slides": [{"title": "二"}]})  # its own file, unchanged since
    deck = Presentation(str(file))
    assert deck.slides[0].shapes.title.text == "二"
    deck.core_properties.last_modified_by = "someone"  # what PowerPoint does on saving
    deck.save(str(file))
    with pytest.raises(FileExistsError, match="overwrite"):
        make(file, spec=spec)
    make(file, spec=spec, overwrite=True)
    with pytest.raises(ValueError, match=".pptx"):
        make(tmp_path / "x.pdf", spec=spec)


def test_mcp_reaches_project_folders_and_the_sidebar_does_not(tmp_path, monkeypatch):
    project = tmp_path / "專案"
    project.mkdir()
    for name in ("a.pptx", "a.pptm", "secret.env"):
        (project / name).write_bytes(b"x")
    monkeypatch.setattr(config.tempfile, "gettempdir", lambda: str(tmp_path / "elsewhere"))
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "appdata"))
    monkeypatch.setenv("APPDATA", str(tmp_path / "appdata"))
    (tmp_path / "appdata").mkdir()
    (tmp_path / "appdata" / "b.pptx").write_bytes(b"x")
    deck = str(project / "a.pptx")
    assert over_mcp(safe_resolve_path, deck, must_exist=True) == Path(deck).resolve()
    assert over_mcp(files.user_path, deck) == Path(deck).resolve()
    refused = [
        str(project / "a.pptm"), str(project / "secret.env"), str(tmp_path / "appdata" / "b.pptx"),
        os.environ["SystemRoot"] + r"\x.png", r"\\server\share\a.pptx", "//server/share/a.pptx",
    ]  # fmt: skip
    for path in refused:
        with pytest.raises(ValueError):
            over_mcp(safe_resolve_path, path, must_exist=True)
    for path in refused[2:]:
        with pytest.raises(ValueError):
            over_mcp(files.user_path, path)
    with pytest.raises(ValueError):
        over_mcp(safe_resolve_path, deck, for_write=True)
    for call in (safe_resolve_path, files.user_path):  # the sidebar
        with pytest.raises(ValueError):
            call(deck)


def test_only_mcp_offers_it():
    name = "ppt_create_deck"
    assert name in tool_registry.get_handler_names()
    cfg = AppConfig(driver_mode="com")
    offered = {s["function"]["name"] for s in tools_for_host("powerpoint", cfg)}
    assert "ppt_add_slides" in offered and name not in offered


def test_a_call_over_mcp_may_use_any_folder(tmp_path):
    from fastapi.testclient import TestClient

    from src.server import app

    body = {"jsonrpc": "2.0", "id": 1, "method": "tools/call", "params": {
        "name": "ppt_create_deck", "arguments": {"path": str(tmp_path / "m.pptx"), "spec": {"slides": [{"title": "一"}]}, "check": False},
    }}  # fmt: skip
    with TestClient(app, base_url="http://127.0.0.1:8765") as client:
        reply = client.post("/mcp", headers={"Accept": "application/json, text/event-stream"}, json=body)
    assert not reply.json()["result"].get("isError"), reply.text
    assert (tmp_path / "m.pptx").exists()


def test_office_quitting_in_the_middle_is_explained():
    from src.com_worker import run_com

    def fail():
        raise AttributeError("<unknown>.HasText")  # what pywin32 says when PowerPoint is gone

    with pytest.raises(RuntimeError, match="closed, or the Office app quit"):
        run_com(fail)
    with pytest.raises(AttributeError):
        run_com(lambda: None.x)
