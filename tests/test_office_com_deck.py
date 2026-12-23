"""ppt_create_deck, file checks and the overview picture with the real PowerPoint."""

from __future__ import annotations

import json

import pytest
from office_live import Host, call, fails, folder  # noqa: F401
from PIL import Image

from src.com_worker import run_com
from src.office import ppt_deck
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


def test_every_kind_of_element_is_real_in_powerpoint(folder, ppt):  # noqa: F811
    svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 20 10"><path fill="currentColor" d="M0 0h20v10z"/></svg>'
    small = {"left": 700, "top": 110, "width": 60, "height": 60}
    points = {"scatter": 2, "scatter_line": 2, "bubble": 3}
    charts = [
        {"type": "chart", "left": 10 + n % 5 * 188, "top": 90 + n // 5 * 145, "width": 180, "height": 140, "chart_type": kind, "labels": True,
         **({"series": [{"points": [[1, 2, 3][: points[kind]], [2, 1, 5][: points[kind]]]}]} if kind in points else {"categories": ["x", "y", "z"], "series": [{"name": "s", "values": [1, 3, 2]}, {"name": "t", "values": [2, 2, 1]}]})}
        for n, kind in enumerate(ppt_deck.CHARTS)
    ]  # fmt: skip
    combined = {"type": "chart", **BOX, "categories": ["x", "y"], "series": [{"name": "a", "values": [1, 2]}, {"name": "b", "values": [0.1, 0.2], "chart": "line", "axis2": True}]}
    forms = sorted(ppt_deck.ALL_SHAPES)
    path = f"workspace/{folder.name}/all.pptx"
    call("ppt_create_deck", path=path, open=True, check=False, spec={
        "transition": "morph",
        "components": {"c": {"width": 40, "height": 40, "elements": [{"type": "shape", "left": 0, "top": 0, "width": "=W", "height": 40, "text": "{n}", "name": "格 {n}"}]}},
        "slides": [
            {"elements": [
                {"type": "component", "use": "c", "left": 60, "top": 300, "items": 3, "gap": 60},
                {"type": "connector", "from": "格 1", "to": "格 2", "name": "直"},
                {"type": "connector", "from": "格 1", "to": "格 3", "kind": "elbow", "from_side": "bottom", "to_side": "bottom", "name": "彎"},
                {"type": "path", **small, "d": "M0 0C5 9 5 9 10 0Z", "name": "曲線"},
                {"type": "image", **{**small, "top": 200}, "svg": svg, "color": "accent1", "name": "向量", "go": 2},
                {**combined, "name": "雙軸"},
            ]},
            {"transition": "push", "elements": charts},
            {"elements": [{"type": "shape", "left": 5 + n % 20 * 47, "top": 5 + n // 20 * 52, "width": 40, "height": 40, "shape": form} for n, form in enumerate(forms)]},
        ],
    })  # fmt: skip
    name = str(folder / "all.pptx")
    ppt.names.append(name)

    def look(pres):
        first = pres.Slides(1).Shapes
        joined = [(first(n).ConnectorFormat.BeginConnected, first(n).ConnectorFormat.EndConnected) for n in ("直", "彎")]
        line = first("直")
        before = [round(v) for v in (line.Left, line.Top, line.Width, line.Height)]
        first(1).GroupItems(1).Top = 380  # PowerPoint draws the connectors again from what they are attached to
        after = [round(v) for v in (line.Left, line.Top, line.Width, line.Height)]
        return {
            "joined": joined, "before": before, "after": after, "svg": int(first("向量").Type), "path": int(first("曲線").Type),
            "jump": str(first("向量").ActionSettings(1).Hyperlink.SubAddress), "changes": [int(s.SlideShowTransition.EntryEffect) for s in pres.Slides],
            "axes": [first("雙軸").Chart.SeriesCollection(n).AxisGroup for n in (1, 2)], "charts": sum(bool(s.HasChart) for s in pres.Slides(2).Shapes), "shapes": pres.Slides(3).Shapes.Count,
        }  # fmt: skip

    seen = ppt(look, name)
    assert seen["joined"] == [(-1, -1)] * 2, seen
    assert (seen["before"], seen["after"]) == ([100, 320, 60, 0], [100, 320, 60, 80]), seen
    assert (seen["svg"], seen["path"]) == (28, 5), seen  # a graphic and a freeform, not pictures of them
    assert seen["jump"].split(",")[1] == "2" and seen["axes"] == [1, 2], seen
    assert seen["changes"][0] == seen["changes"][2] == 3954 and seen["changes"][1] not in (0, 3954), seen
    assert (seen["charts"], seen["shapes"]) == (len(charts), len(forms)), seen


def test_design_choices_are_not_called_mistakes(folder, ppt):  # noqa: F811
    out = call("ppt_create_deck", path=f"workspace/{folder.name}/style.pptx", spec={"slides": [{"title": "標題", "elements": [
        {"type": "shape", "left": -80, "top": 380, "width": 260, "height": 260, "shape": "oval"},
        {"type": "text", "left": 40, "top": 10, "width": 300, "height": 200, "text": "01", "font_size": 120, "text_opacity": 12},
        {"type": "shape", "left": 700, "top": 200, "width": 300, "height": 20, "rotation": 90, "text": "轉"},
        {"type": "shape", "left": 1000, "top": 200, "width": 30, "height": 20, "name": "看不到"},
        {"type": "shape", "left": 900, "top": 400, "width": 100, "height": 60, "text": "被切掉", "name": "切掉"},
    ]}]})  # fmt: skip
    assert [(i["type"], i["shape"]) for i in out["issues"]] == [("overflow", "看不到"), ("overflow", "切掉")], out["issues"]
