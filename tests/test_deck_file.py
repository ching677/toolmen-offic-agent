"""ppt_create_deck without PowerPoint: what is written, what is refused, and where MCP calls may read and write."""

from __future__ import annotations

import contextvars
import json
import os
from pathlib import Path

import httpx
import pytest
from PIL import Image
from pptx import Presentation

from src import config, mcp_mount, tool_registry
from src.config import AppConfig, safe_resolve_path
from src.office import deck_parts, files, ppt_deck, ppt_icons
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
                        {"type": "chart", **box, "chart_type": kind, **({"series": [{"points": [[1, 2, 3][: 3 if kind == "bubble" else 2]]}]} if kind in ("scatter", "scatter_line", "bubble") else {"categories": ["x", "y"], "series": [{"name": "s", "values": [1, 2]}]}), "labels": True}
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
    # Agents often have a pptx skill that writes scripts; both texts they read must put this tool first.
    for text in (mcp_mount.mcp_server.instructions, ppt_deck.SCHEMAS[0]["function"]["description"]):
        assert name in text or "first choice" in text
        assert "pptx skill" in text and "pptxgenjs" in text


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


SVG = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 20 10"><path fill="currentColor" d="M0 0h20v10z"/></svg>'
BOX = {"left": 100, "top": 100, "width": 200, "height": 100}


def shapes_of(tmp_path, elements, **spec):
    make(tmp_path / "x.pptx", spec={**spec, "slides": [{"elements": elements}, {}]}, overwrite=True)
    return Presentation(str(tmp_path / "x.pptx")).slides[0]


def mistake(tmp_path, elements, **spec):
    with pytest.raises(ValueError) as error:
        shapes_of(tmp_path, elements, **spec)
    return str(error.value)


def test_components_repeat_with_values_and_formulas(tmp_path):
    parts = {
        "step": {"width": 100, "height": 50, "values": {"c": "accent1"}, "elements": [
            {"type": "shape", "left": 0, "top": 0, "width": "=W-10*n", "height": 50, "fill": "{c}", "text": "{n}/{count} {title} {=n*10}%"},
            {"type": "line", "when": "n<count", "left": 100, "top": 25, "width": 20, "height": 0},
        ]},
        "grid": {"width": 20, "height": 20, "elements": [{"type": "table", "left": 0, "top": 0, "width": 20, "height": 20, "data": [["{item}"]]}]},
        "loop": {"elements": [{"type": "component", "use": "loop"}]},
    }  # fmt: skip
    slide = shapes_of(tmp_path, [
        {"type": "component", "use": "step", "name": "步驟", "left": 10, "top": 20, "gap": 20, "items": [{"title": "甲"}, {"title": "乙", "c": "accent2"}]},
        {"type": "component", "use": "grid", "left": 10, "top": 200, "columns": 2, "gap": [5, 10], "items": ["a", "b", "c"]},
    ], components=parts)  # fmt: skip
    first, second, *tables = slide.shapes
    assert (first.name, second.name, len(first.shapes), len(second.shapes)) == ("步驟 1", "步驟 2", 2, 1)
    assert [first.shapes[0].text_frame.text, second.shapes[0].text_frame.text] == ["1/2 甲 10%", "2/2 乙 20%"]
    assert [v / 12700 for v in (second.left, second.top, second.width)] == [130, 20, 80]
    assert [(t.left / 12700, t.top / 12700, t.table.cell(0, 0).text) for t in tables] == [(10, 200, "a"), (35, 200, "b"), (10, 230, "c")]
    use = {"type": "component", "left": 0, "top": 0}
    assert "needs a value for title" in mistake(tmp_path, [{**use, "use": "step"}], components=parts)
    assert "use itself" in mistake(tmp_path, [{**use, "use": "loop"}], components=parts)
    assert "'nope' is not in" in mistake(tmp_path, [{**use, "use": "nope"}], components=parts)
    assert "no table inside" in mistake(tmp_path, [{"type": "group", "elements": [{"type": "table", **BOX, "data": [["a"]]}]}])


@pytest.mark.parametrize("formula", ["=__import__('os')", "=n.real", "=9**9", "=1/0", "=[1]", "='a'*9", "=x", "=(", "=" + "1+" * 400 + "1"])
def test_formulas_only_calculate(formula):
    with pytest.raises(ValueError):
        deck_parts.calculate(formula, {"n": 1})
    assert deck_parts.calculate("=100+10*cos(n*60)", {"n": 1}) == pytest.approx(105)


def test_svg_paths_become_free_forms(tmp_path):
    assert deck_parts.read_path("M1 2 3 4h5v-1z m1 1l1,1") == [
        ("M", (1, 2)), ("L", (3, 4)), ("L", (8, 4)), ("L", (8, 3)), ("Z", ()), ("M", (2, 3)), ("L", (3, 4)),
    ]  # fmt: skip
    # Half a circle, with its flags written without spaces, ends where it should and bulges upward.
    curves = deck_parts.read_path("M0 0a5 5 0 0110 0")[1:]
    assert len(curves) == 2 and curves[-1][1][-2:] == pytest.approx((10, 0)) and curves[0][1][-2:] == pytest.approx((5, -5))
    assert deck_parts.read_path("M0 0Q3 3 6 0T12 0")[2][1] == pytest.approx((8, -2, 10, -2, 12, 0))
    shape = shapes_of(tmp_path, [{"type": "path", **BOX, "d": "M0 0L10 0 5 8Z", "view": [10, 10], "text": "字"}]).shapes[0]
    assert "a:custGeom" in shape._element.xml and "a:prstGeom" not in shape._element.xml and shape.text_frame.text == "字"
    for bad in ("L1 1", "M1", "M0 0 X", "M0 0L1", "", "M0 0Z1 1"):
        with pytest.raises(ValueError):
            deck_parts.read_path(bad)


def test_svg_pictures_stay_vector_and_cannot_load_anything(tmp_path):
    slide = shapes_of(tmp_path, [{"type": "image", **BOX, "svg": SVG, "color": "accent1"}] * 2)
    picture = slide.shapes[0]
    assert (picture.width, picture.height, picture.image.ext) == (200 * 12700, 100 * 12700, "png")
    drawings = {r.target_part.partname: r.target_part.blob for r in slide.part.rels.values() if "svg" in str(r.target_part.partname)}
    assert len(drawings) == 1 and b"#2563EB" in next(iter(drawings.values()))  # one file for both
    for bad in (
        SVG.replace("<path", "<script/><path"), SVG.replace("<path", '<image href="http://x.example/a.png"/><path'),
        SVG.replace("<path", '<path onclick="a()"'), SVG.replace("currentColor", "url(http://x.example)"),
        SVG.replace("<path", "<style>@import 'x'</style><path"), '<!DOCTYPE svg [<!ENTITY a "b">]>' + SVG, "<svg/>", "no",
    ):  # fmt: skip
        assert "SVG" in mistake(tmp_path, [{"type": "image", **BOX, "svg": bad}])


def test_connectors_join_named_elements_wherever_they_come(tmp_path):
    slide = shapes_of(tmp_path, [
        {"type": "connector", "from": "a", "to": "b", "kind": "elbow", "name": "線"},
        {"type": "shape", "left": 0, "top": 0, "width": 100, "height": 40, "name": "a"},
        {"type": "group", "left": 300, "top": 200, "elements": [{"type": "shape", "left": 0, "top": 0, "width": 60, "height": 60, "shape": "oval", "name": "b"}]},
    ])  # fmt: skip
    line = slide.shapes[0]
    assert line.name == "線"  # still behind the shapes
    ids = line._element.xpath(".//a:stCxn/@id | .//a:endCxn/@id")
    assert ids == [str(slide.shapes[1].shape_id), str(slide.shapes[2].shapes[0].shape_id)]
    assert line._element.xpath(".//a:stCxn/@idx | .//a:endCxn/@idx") == ["3", "2"]
    assert [line.left, line.top, line.width, line.height] == [v * 12700 for v in (100, 20, 200, 210)]
    assert "no element on this slide" in mistake(tmp_path, [{"type": "connector", "from": "a", "to": "b"}])


def test_looks_beyond_plain_colours(tmp_path):
    Image.new("RGB", (400, 100), "red").save(tmp_path / "p.png")
    slide = shapes_of(tmp_path, [
        {"type": "shape", **BOX, "shape": "Star 5 Point", "fill": {"stops": ["#fff", {"color": "accent1", "at": 30, "opacity": 50}, "#000"], "radial": [20, 30]}, "glow": "accent2",
         "shadow": {"angle": 45}, "soft_edge": 3, "reflection": True, "flip_h": True, "go": 2},
        {"type": "shape", **BOX, "fill": {"image": "p.png"}, "go": "https://example.com"},
        {"type": "shape", **BOX, "shape": "block_arc", "adjust": [270, 90, 0.1], "fill": {"pattern": "dotgrid", "color": "accent1"}},
        {"type": "text", **BOX, "text": "字", "vertical": "stacked", "text_columns": 2, "letter_spacing": 2, "strike": True, "highlight": "#ff0", "text_outline": "#000", "color": "accent1", "text_glow": True},
        {"type": "image", **BOX, "image": "p.png", "crop": [50, 0, 0, 0], "opacity": 40, "duotone": ["#000", "#fff"], "shape": "hexagon"},
    ], transition="morph")  # fmt: skip
    star, filled, arc, text, picture = slide.shapes
    order = [c.tag.split("}")[1] for c in star._element.spPr.find(".//{*}effectLst")]
    assert order == ["glow", "outerShdw", "reflection", "softEdge"]
    assert star._element.xpath(".//a:gs/@pos") == ["0", "30000", "100000"] and star.click_action.target_slide is not None
    assert filled._element.xpath(".//a:srcRect/@l") == ["25000"] and filled.click_action.hyperlink.address == "https://example.com"
    assert arc._element.xpath(".//a:gd/@fmla") == ["val 16200000", "val 5400000", "val 10000"]
    letters = [c.tag.split("}")[1] for c in text._element.find(".//{*}rPr")]
    assert letters == ["ln", "solidFill", "effectLst", "highlight"]
    assert picture.crop_left == pytest.approx(0.5) and picture.crop_right == 0  # half of 400x100 is exactly 2:1
    assert "morph" in slide._element.xml
    for wrong, part in (
        ({"shape": "ovl"}, "close to it: oval"), ({"adjust": [1]}, "adjust for rectangle"), ({"fill": {"stops": ["#fff"]}}, "2 to 10"),
        ({"fill": {"pattern": "x"}}, "pattern must be"), ({"go": 9}, "no slide 9"), ({"go": "file:///c:/x"}, "link must"),
    ):  # fmt: skip
        assert part in mistake(tmp_path, [{"type": "shape", **BOX, **wrong}])


def test_a_column_chart_can_hold_a_line_with_its_own_axis(tmp_path):
    series = [{"name": "a", "values": [1, 2]}, {"name": "b", "values": [3, 4], "chart": "line"}, {"name": "c", "values": [0.1, 0.2], "chart": "line", "axis2": True}]
    chart = {"type": "chart", **BOX, "categories": ["x", "y"], "series": series, "labels": True}
    plots = list(shapes_of(tmp_path, [chart]).shapes[0].chart.plots)
    assert [[s.name for s in p.series] for p in plots] == [["a"], ["b"], ["c"]]
    assert "chart_type column" in mistake(tmp_path, [{**chart, "chart_type": "bar"}])
    assert "all series are lines" in mistake(tmp_path, [{**chart, "series": series[1:]}])


def test_icons_need_the_network_but_say_so(tmp_path, monkeypatch):
    asked = []

    def get(url, **_kw):
        asked.append(url)
        return httpx.Response(200, content=SVG.encode(), request=httpx.Request("GET", url))

    ppt_icons.find.cache_clear()
    monkeypatch.setattr(ppt_icons.httpx, "get", get)
    icon = {"type": "icon", "icon": "mdi:home", "left": 10, "top": 10, "size": 40}
    slide = shapes_of(tmp_path, [icon, {**icon, "color": "#ff0000"}])
    assert asked == [f"{ppt_icons.API}/mdi/home.svg"] and slide.shapes[0].name == "Icon home"

    def down(url, **_kw):
        raise httpx.ConnectError("x")

    ppt_icons.find.cache_clear()
    monkeypatch.setattr(ppt_icons.httpx, "get", down)
    assert "internet connection" in mistake(tmp_path, [icon])
    ppt_icons.find.cache_clear()
