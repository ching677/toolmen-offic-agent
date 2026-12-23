"""ppt_create_deck, file checks and the overview picture with the real PowerPoint."""

from __future__ import annotations

import json

import pytest
from office_live import Host, call, fails, folder  # noqa: F401
from PIL import Image

from src.com_worker import run_com
from src.office.common import get_active_app

BOX = {"left": 60, "top": 110, "width": 300, "height": 120}


@pytest.fixture
def ppt():
    host = Host("PowerPoint.Application", "Presentations")
    yield host
    run_com(host.close)
    run_com(host.stop)


def _decks():
    app = get_active_app("PowerPoint.Application")
    return [str(p.FullName) for p in app.Presentations] if app else []


def test_a_deck_is_made_checked_and_updated_while_open(folder, ppt):  # noqa: F811
    slides = [{"title": f"第 {n} 張", "elements": [{"type": "cards", **BOX, "items": [{"title": "甲", "text": "短"}, {"title": "乙", "text": "短"}]}]} for n in (1, 2, 3, 4)]
    spec, deck = folder / "deck.json", folder / "deck.pptx"
    spec.write_text(json.dumps({"slides": slides}, ensure_ascii=False), encoding="utf-8")
    where = {"path": f"workspace/{folder.name}/deck.pptx", "spec_path": f"workspace/{folder.name}/deck.json"}
    before = run_com(_decks)
    out = call("ppt_create_deck", **where)
    assert (out["slides"], out["issue_count"]) == (4, 0), out
    with Image.open(out["images"][0]["path"]) as sheet:
        assert sheet.width == 3 * 490 + 10
    assert run_com(_decks) == before  # looked at without a window, then closed

    call("ppt_create_deck", **where, open=True, check=False)
    ppt.names.append(str(deck))
    ppt(lambda pres: pres.Windows(1).View.GotoSlide(3), str(deck))
    slides[1]["title"] = "改過"
    spec.write_text(json.dumps({"slides": slides}, ensure_ascii=False), encoding="utf-8")
    assert call("ppt_create_deck", **where, check=False)["open_in_powerpoint"]
    assert ppt(lambda p: (p.Slides(2).Shapes.Title.TextFrame.TextRange.Text, p.Windows(1).View.Slide.SlideIndex), str(deck)) == ("改過", 3)

    call("ppt_add_element", slide_index=0, pres_name=str(deck), elements=[
        {"type": "textbox", **BOX, "top": 300, "text": "一"}, {"type": "shape", **BOX, "top": 400, "height": 60, "text": "二"},
    ])  # fmt: skip
    assert "elements[1]" in fails("ppt_add_element", slide_index=0, pres_name=str(deck), elements=[{"type": "textbox", **BOX, "text": "a"}, {"type": "shape"}])
    assert ppt(lambda p: p.Slides(1).Shapes.Count, str(deck)) == 5
    assert "unsaved changes" in fails("ppt_create_deck", **where)
    ppt(lambda p: p.Save(), str(deck))
    assert "overwrite=true" in fails("ppt_create_deck", **where)


def test_real_layout_problems_are_found_and_decoration_is_not(folder, ppt):  # noqa: F811
    path = f"workspace/{folder.name}/bad.pptx"
    text = "很長的內容" * 20
    out = call("ppt_create_deck", path=path, spec={"slides": [
        {"title": "好的", "elements": [{"type": "shape", **BOX}, {"type": "text", **BOX, "text": "放在卡片上"}]},
        {"title": "壞的", "elements": [
            {"type": "text", **BOX, "height": 30, "text": text, "name": "太多"},
            {"type": "text", **BOX, "text": "疊著"},
            {"type": "table", "left": 400, "top": 400, "width": 200, "height": 100, "data": [["a", text]] * 3, "name": "太高"},
        ]},
    ]})  # fmt: skip
    found = {(i["slide_index"], i["type"], i.get("shape", "")) for i in out["issues"]}
    assert found >= {(1, "text_overflow", "太多"), (1, "overflow", "太高"), (1, "overlap", "")}, out["issues"]
    assert not [i for i in out["issues"] if i["slide_index"] == 0]
    assert call("ppt_verify_slides", path=path, slide_indices=[0])["issue_count"] == 0
    assert call("ppt_screenshot", path=path, slide_indices=[1], width=640)["images"][0]["height"] == 360
    assert "out of range" in fails("ppt_screenshot", path=path, slide_indices=[9])
