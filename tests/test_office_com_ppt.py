"""Live tests for ppt_design. They only ever touch a windowless presentation they create themselves."""

from __future__ import annotations

import json
import uuid
import zipfile
from pathlib import Path

import pytest
from PIL import Image

from src import config, tool_registry
from src.com_worker import run_com
from src.config import UPLOADS_DIR
from src.office import ppt_design as ppt
from src.office import places, powerpoint, ppt_icons, selection, templates
from src.office.common import get_active_app, get_or_launch_app

TITLE_SLIDE, TITLE_AND_CONTENT, TWO_CONTENT, TITLE_ONLY, PICTURE = 0, 1, 3, 5, 8  # PowerPoint's built-in template


def _open_decks(app):
    return {(str(p.FullName), int(p.Saved)) for p in app.Presentations}


def test_new_presentation_in_a_real_window():
    """The other tests use decks without a window. This one runs first, and only when nobody is using PowerPoint."""
    if run_com(lambda: get_active_app("PowerPoint.Application") is not None):
        pytest.skip("PowerPoint is in use")

    def run(tool, **args):
        out = tool_registry.execute_tool(tool, args)
        assert not out["is_error"], (tool, out["text"])
        return json.loads(out["text"])

    try:
        name = run("ppt_open_or_new")["name"]
        assert run("ppt_open_or_new")["name"] == name  # still blank
        for tool in ("ppt_get_info", "ppt_read_template"):
            run(tool, pres_name=name)
        run("ppt_add_slides", pres_name=name, slides=[{"layout": 0, "placeholders": [{"type": "title", "text": "真的視窗"}]}])
        run("ppt_manage_slides", action="add", layout_index=1, pres_name=name)  # PowerPoint may have renamed it by now
        assert run("ppt_get_info", pres_name=name)["slide_count"] == 2
        run("ppt_verify_slides", pres_name=name)
        run("ppt_screenshot", pres_name=name, slide_indices=[0])
        assert ppt.goto(1, name)["slide_index"] == 1
        assert run_com(lambda: get_active_app("PowerPoint.Application").ActiveWindow.View.Slide.SlideIndex) == 2
        second = run("ppt_open_or_new")["name"]
        assert second != name and run("ppt_get_info", pres_name=second)["slide_count"] == 0
        missing = tool_registry.execute_tool("ppt_get_info", {"pres_name": "沒有這個"})
        assert missing["is_error"] and second in missing["text"]
    finally:
        run_com(_close_own_decks)


def _close_own_decks():
    app = get_active_app("PowerPoint.Application")
    for i in range(app.Presentations.Count, 0, -1):
        pres = app.Presentations(i)
        if not pres.Path:
            pres.Saved = -1
            pres.Close()
    if not app.Presentations.Count:
        app.Quit()


@pytest.fixture(scope="module")
def deck():
    state = {}

    def start():
        app, state["launched"] = get_or_launch_app("PowerPoint.Application")
        state["before"] = _open_decks(app)
        # No window beside someone's own work. PowerPoint without any window cannot make charts, so show it when it is ours.
        state["pres"] = app.Presentations.Add(-1 if state["launched"] else 0)
        return str(state["pres"].Name)

    def stop():
        app = get_active_app("PowerPoint.Application")
        state["pres"].Saved = -1
        state["pres"].Close()
        after = _open_decks(app)
        if state["launched"] and not after:
            app.Quit()
        return after

    name = run_com(start)
    try:
        yield state["pres"], name
    finally:
        after = run_com(stop)
    assert after == state["before"], "another open presentation changed during the tests"


@pytest.fixture
def slide(deck):
    """Index of a fresh title-only slide."""
    return _add(deck, {"layout": TITLE_ONLY, "placeholders": [{"type": "title", "text": "測試標題"}]})[0]


@pytest.fixture
def image():
    UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
    path = UPLOADS_DIR / f"_ppt_test_{uuid.uuid4().hex[:8]}.png"
    Image.new("RGB", (400, 100), (37, 99, 235)).save(path)
    yield f"uploads/{path.name}"
    path.unlink(missing_ok=True)


def _add(deck, *specs, **kwargs):
    return ppt.ppt_add_slides(slides=list(specs), pres_name=deck[1], **kwargs)["slide_indices"]


def _count(deck):
    return run_com(lambda: int(deck[0].Slides.Count))


def _on(deck, index, fn):
    """Run fn(slide) on the COM thread."""
    return run_com(lambda: fn(deck[0].Slides(index + 1)))


def _shapes(deck, index, *boxes):
    def add(s):
        names = []
        for i, box in enumerate(boxes):
            sh = s.Shapes.AddShape(1, *box)
            sh.Name = f"box {i}"
            names.append(str(sh.Name))
        return names

    return _on(deck, index, add)


# --- Template and slides ---


def test_read_template(deck, slide):
    t = ppt.ppt_read_template(pres_name=deck[1])
    assert t["slide_size"] == [960.0, 540.0]
    assert set(ppt.THEME_SLOTS) == set(t["colors"]) and t["colors"]["light1"] == "#FFFFFF"
    assert t["fonts"]["body"]["latin"] and t["fonts"]["body"]["east_asian"]
    layout = t["layouts"][TITLE_AND_CONTENT]
    assert layout["index"] == TITLE_AND_CONTENT
    assert [(p["index"], p["type"]) for p in layout["placeholders"]] == [(0, "title"), (1, "content")]
    assert layout["placeholders"][1]["font_size"] > 0 and len(layout["placeholders"][1]["box"]) == 4
    assert slide in t["layouts"][TITLE_ONLY]["used_by_slides"]


def test_reads_the_east_asian_theme_font(deck, tmp_path):
    font = run_com(lambda: deck[0].SlideMaster.Theme.ThemeFontScheme.MinorFont)
    copy = tmp_path / "copy.pptx"

    def save():
        font(3).Name = "微軟正黑體"
        deck[0].SaveCopyAs(str(copy))

    run_com(save)
    try:
        assert ppt.ppt_read_template(pres_name=deck[1])["fonts"]["body"]["east_asian"] == "微軟正黑體"
        with zipfile.ZipFile(copy) as z:
            assert '<a:ea typeface="微軟正黑體"' in z.read("ppt/theme/theme1.xml").decode("utf-8")
    finally:
        run_com(lambda: setattr(font(3), "Name", ""))


def test_add_slides_keeps_layout_and_formatting(deck):
    layouts = ppt.ppt_read_template(pres_name=deck[1])["layouts"]
    i, j = _add(
        deck,
        {
            "layout": layouts[TITLE_AND_CONTENT]["name"],
            "placeholders": [
                {"type": "title", "text": "年度計畫"},
                {"type": "body", "paragraphs": [{"text": "重點一"}, {"text": "細節", "level": 2}, "重點二"]},
            ],
            "notes": "講者備註",
        },
        {"layout": TITLE_SLIDE, "placeholders": [{"index": 0, "text": "封面"}]},
        position=0,
    )
    assert (i, j) == (0, 1)

    def read(s):
        body = s.Shapes(2).TextFrame.TextRange
        master = s.CustomLayout.Shapes.Placeholders(2).TextFrame.TextRange
        return (
            int(s.CustomLayout.Index) - 1,
            [str(body.Paragraphs(n).Text).strip() for n in (1, 2, 3)],
            [int(body.Paragraphs(n).IndentLevel) for n in (1, 2, 3)],
            [float(body.Paragraphs(n).Font.Size) for n in (1, 2)],
            [float(master.Paragraphs(n).Font.Size) for n in (1, 2)],
            [str(sh.TextFrame.TextRange.Text) for sh in s.NotesPage.Shapes if sh.HasTextFrame],
        )

    layout, texts, levels, sizes, expected, notes = _on(deck, i, read)
    assert layout == TITLE_AND_CONTENT
    assert texts == ["重點一", "細節", "重點二"] and levels == [1, 2, 1]
    assert sizes == expected
    assert "講者備註" in notes
    # The unused subtitle is gone
    assert _on(deck, j, lambda s: [int(sh.PlaceholderFormat.Type) for sh in s.Shapes]) == [3]


def test_add_slides_is_all_or_nothing(deck):
    before = _count(deck)
    good = {"layout": TITLE_ONLY, "placeholders": [{"type": "title", "text": "ok"}]}
    for bad, message in [
        ({"layout": "沒有這個版面"}, "Layouts: 0:"),
        ({"layout": TITLE_ONLY, "placeholders": [{"type": "body", "text": "x"}]}, "no free body"),
        ({"layout": TITLE_ONLY, "elements": [{"type": "textbox", "text": "x", "left": 900, "top": 0, "width": 200, "height": 50}]}, "outside"),
        ({"layout": TITLE_ONLY, "elements": [{"type": "shape", "fill": "accent9", "left": 0, "top": 0, "width": 9, "height": 9}]}, "Invalid colour"),
    ]:
        with pytest.raises(ValueError, match=message):
            _add(deck, good, bad)
        assert _count(deck) == before
    # A failure that only shows while drawing takes back the slides already made
    long = {"layout": TITLE_ONLY, "elements": [{"type": "diagram", "diagram": "process", "items": ["很長的文字" * 200] * 6}]}
    with pytest.raises(ValueError, match="does not fit"):
        _add(deck, good, long)
    assert _count(deck) == before


def test_images_and_tables_land_in_the_right_placeholder(deck, image):
    def held(s):
        return [
            (int(sh.PlaceholderFormat.Type), int(sh.PlaceholderFormat.ContainedType), round(float(sh.Left)))
            for sh in s.Shapes if int(sh.Type) == 14
        ]

    a, b, c = _add(
        deck,
        {"layout": PICTURE, "placeholders": [{"type": "title", "text": "圖"}, {"type": "picture", "image": image, "alt_text": "藍色"}]},
        {"layout": TWO_CONTENT, "placeholders": [{"index": 1, "text": "左"}, {"index": 2, "image": image}]},
        {"layout": TWO_CONTENT, "placeholders": [{"index": 2, "data": [["項目", "值"], ["甲", 1]]}]},
    )
    d = _add(deck, {"layout": TWO_CONTENT, "placeholders": [{"index": 2, "image": image}]}, remove_empty=False)[0]
    assert (18, 13) in [h[:2] for h in _on(deck, a, held)]
    assert _on(deck, a, lambda s: [str(sh.AlternativeText) for sh in s.Shapes if sh.Name.startswith("Pic")]) == ["藍色"]
    picture = next(h for h in _on(deck, b, held) if h[1] == 13)
    assert picture[2] > 480
    table = next(h for h in _on(deck, c, held) if h[1] == 19)
    assert table[2] > 480 and len(_on(deck, c, held)) == 1
    left, right = sorted((h for h in _on(deck, d, held) if h[0] == 7), key=lambda h: h[2])
    assert left[1] == 1 and right[1] == 13  # the left one is still an empty placeholder
    assert not _on(deck, d, lambda s: any(sh.HasTextFrame and sh.TextFrame.HasText for sh in s.Shapes))


def test_elements_with_chart_and_footer(deck):
    first = _add(deck, {"layout": TITLE_ONLY, "placeholders": [{"type": "title", "text": "一"}]})[0]
    _on(deck, first, lambda s: setattr(s.HeadersFooters.SlideNumber, "Visible", -1))
    i = _add(
        deck,
        {
            "layout": TITLE_ONLY,
            "elements": [
                {"type": "chart", "left": 60, "top": 150, "width": 400, "height": 300, "chart_type": "column",
                 "categories": ["第一季", "第二季", "第三季"],
                 "series": [{"name": "營收", "values": [1, 2, 3]}, {"name": "成本", "values": [3, 1, 2]}]},
                {"type": "shape", "shape": "rounded_rectangle", "left": 500, "top": 150, "width": 200, "height": 60,
                 "fill": "accent2-25", "text": "重點"},
                {"type": "table", "left": 500, "top": 250, "width": 300, "height": 80, "data": [["a", "b"], [1, None]]},
                {"type": "diagram", "diagram": "process", "items": ["甲", "乙"], "left": 500, "top": 380, "width": 380, "height": 90},
            ],
        },
    )[0]

    def read(s):
        chart = next(sh for sh in s.Shapes if sh.HasChart).Chart
        series = [chart.SeriesCollection(n) for n in range(1, int(chart.SeriesCollection().Count) + 1)]
        box = next(sh for sh in s.Shapes if sh.Name.startswith("Rounded"))
        return (
            [(str(x.Name), list(x.Values), list(x.XValues)) for x in series],
            (int(box.Fill.ForeColor.ObjectThemeColor), round(float(box.Fill.ForeColor.Brightness), 2)),
            bool(s.HeadersFooters.SlideNumber.Visible),
            [str(sh.Name) for sh in s.Shapes if int(sh.Type) == 6],
        )

    series, fill, number, groups = _on(deck, i, read)
    categories = ["第一季", "第二季", "第三季"]
    assert series == [("營收", [1, 2, 3], categories), ("成本", [3, 1, 2], categories)]
    assert fill == (6, -0.25)
    assert number and groups == ["Diagram 1"]
    for index in (i, first):  # or every later slide would show a number too
        _on(deck, index, lambda s: s.Delete())


def test_overflow_is_reported(deck):
    r = ppt.ppt_add_slides(
        slides=[{"layout": TITLE_AND_CONTENT, "placeholders": [{"type": "body", "paragraphs": ["很長的說明文字" * 10] * 12}]}],
        pres_name=deck[1],
    )
    # With a window PowerPoint shrinks the text by itself; without one it runs over and must be reported.
    size = _on(deck, r["slide_indices"][0], lambda s: s.Shapes(1).TextFrame.TextRange.Font.Size)
    assert size < 14 or "shorten" in r["slides"][0]["warnings"][0]


# --- Shapes ---


def test_set_shape_links_to_theme(deck, slide):
    a, b = _shapes(deck, slide, (100, 200, 100, 50), (300, 200, 100, 50))
    _on(deck, slide, lambda s: setattr(s.Shapes(a).TextFrame.TextRange, "Text", "x"))
    r = ppt.ppt_set_shape(
        slide_index=slide,
        edits=[
            {"shapes": [a, b], "fill": "accent2+40", "line_color": "accent1", "line_width": 3, "line_dash": "dash"},
            {"shapes": [a], "left": 50, "width": 160, "height": 70, "rotation": 15, "text_color": "text1", "name": "重點框", "alt_text": "說明"},
            {"shapes": [b], "z_order": "back", "fill": "#112233"},
        ],
        pres_name=deck[1],
    )
    assert r["shapes"][0]["name"] == "重點框" and r["shapes"][0]["fill"] == "accent2+40"
    assert r["shapes"][1]["index"] == 0 and r["shapes"][1]["fill"] == "#112233"

    def read(s):
        sh = s.Shapes("重點框")
        before = int(sh.Fill.ForeColor.RGB)
        accent = deck[0].SlideMaster.Theme.ThemeColorScheme.Colors(6)
        old = int(accent.RGB)
        accent.RGB = 0x0000FF
        try:
            followed = int(sh.Fill.ForeColor.RGB) != before
        finally:
            accent.RGB = old
        return (
            followed, int(sh.Fill.ForeColor.ObjectThemeColor), int(sh.Line.ForeColor.ObjectThemeColor), float(sh.Line.Weight),
            int(sh.Line.DashStyle), int(sh.TextFrame.TextRange.Font.Color.ObjectThemeColor), ppt._box(sh), float(sh.Rotation),
            str(sh.AlternativeText),
        )

    assert _on(deck, slide, read) == (True, 6, 5, 3.0, 4, 13, [50.0, 200.0, 160.0, 70.0], 15.0, "說明")
    with pytest.raises(ValueError, match="Nothing was changed"):
        ppt.ppt_set_shape(slide_index=slide, edits=[{"shapes": ["重點框"], "left": 0}, {"shapes": ["不存在"], "left": 0}], pres_name=deck[1])
    assert _on(deck, slide, lambda s: float(s.Shapes("重點框").Left)) == 50


def test_connect_glues_and_follows(deck, slide):
    a, b, c = _shapes(deck, slide, (100, 200, 120, 50), (400, 200, 120, 50), (100, 400, 120, 50))
    level = ppt.ppt_connect(slide_index=slide, from_shape=a, to_shape=b, connector="straight", label="核准", pres_name=deck[1])
    down = ppt.ppt_connect(
        slide_index=slide, from_shape=a, to_shape=c, connector="curved", arrow="both", line_color="accent2",
        line_width=2, line_dash="dash", pres_name=deck[1],
    )
    forced = ppt.ppt_connect(slide_index=slide, from_shape=b, to_shape=c, from_side="bottom", to_side="right", pres_name=deck[1])
    assert level["sites"] == [4, 2] and down["sites"] == [3, 1] and forced["sites"] == [3, 4]
    assert "warning" not in level

    def read(s):
        line, other = s.Shapes(level["name"]), s.Shapes(down["name"])
        glue = line.ConnectorFormat
        glued = (bool(glue.BeginConnected), str(glue.BeginConnectedShape.Name), bool(glue.EndConnected), str(glue.EndConnectedShape.Name))
        s.Shapes(b).Left = 500
        return glued, float(line.Left) + float(line.Width), (
            int(other.Line.ForeColor.ObjectThemeColor), int(other.Line.DashStyle),
            int(other.Line.BeginArrowheadStyle), int(other.Line.EndArrowheadStyle),
        ), int(s.Shapes.Count)

    glued, right, style, count = _on(deck, slide, read)
    assert glued == (True, a, True, b)
    assert abs(right - 500) < 1
    assert style == (6, 4, 2, 2)
    assert count == 1 + 3 + 3 + 1  # title, boxes, connectors, label: no probe left behind


def test_arrange(deck, slide):
    names = _shapes(deck, slide, (100, 200, 100, 40), (220, 230, 80, 60), (500, 260, 60, 50))
    call = lambda **kw: ppt.ppt_arrange(slide_index=slide, pres_name=deck[1], **kw)  # noqa: E731
    boxes = lambda: _on(deck, slide, lambda s: [ppt._box(s.Shapes(n)) for n in names])  # noqa: E731
    call(action="align", shapes=names, how="top")
    assert [b[1] for b in boxes()] == [200, 200, 200]
    call(action="distribute", shapes=names, how="horizontal")
    x = boxes()
    assert (x[0][0], x[2][0]) == (100, 500) and abs((x[1][0] - 200) - (500 - x[1][0] - 80)) < 0.2
    call(action="same_size", shapes=names)
    assert all(b[2:] == [100, 40] for b in boxes())
    call(action="align", shapes=[names[0]], how="center", relative_to="slide")
    assert boxes()[0][0] == 430
    group = call(action="group", shapes=names, name="我的群組")
    assert group["group"] == "我的群組" and group["index"] == 1
    ppt.ppt_set_shape(slide_index=slide, edits=[{"shapes": ["1.0"], "fill": "accent3"}], pres_name=deck[1])
    with pytest.raises(ValueError, match="cannot group placeholders|inside a group"):
        call(action="group", shapes=[0, "1.0"])
    assert call(action="ungroup", shapes=["我的群組"])["shapes"] == names
    with pytest.raises(ValueError, match="how for align"):
        call(action="align", shapes=names, how="horizontal")


# --- Diagrams ---

STEPS = [
    {"title": "需求訪談與現況分析", "detail": "盤點各部門流程與痛點，彙整成需求清單"},
    {"title": "系統設計", "detail": "完成架構、資料表與畫面設計"},
    {"title": "開發與單元測試", "detail": "依模組分批開發"},
    {"title": "使用者驗收測試（UAT）", "detail": "由業務單位實際操作並回報問題"},
    {"title": "正式上線與維運", "detail": "監控、教育訓練與持續改善"},
]
TREE = [
    {
        "title": "數位轉型專案",
        "children": [
            {"title": f"工作分項{i}：跨部門流程整合", "children": [f"子任務{i}-{j} 資料蒐集與介接驗證" for j in range(3)]}
            for i in range(1, 5)
        ],
    }
]
ORG = [{"title": "總經理", "children": [{"title": "研發部", "children": ["軟體組", "硬體組"]}, "業務部", "管理部"]}]
CASES = {
    "process": ("process", {"items": STEPS}, 4),
    "process_rows": ("process", {"items": STEPS + STEPS}, 9),
    "vertical": ("vertical_process", {"items": STEPS}, 4),
    "cycle": ("cycle", {"items": [s["title"] for s in STEPS]}, 5),
    "cycle_details": ("cycle", {"items": STEPS[:4]}, 4),
    "tree_wide": ("hierarchy", {"items": ORG}, 5),
    "tree_deep": ("hierarchy", {"items": TREE, "colors": ["accent1", "accent2", "accent6"]}, 16),
    "matrix": ("matrix", {"items": STEPS[:4], "x_axis": "執行難度", "y_axis": "影響程度"}, 0),
    "timeline": ("timeline", {"items": STEPS[:4]}, 6 + 1),
    "timeline_many": ("timeline", {"items": [{"title": f"{m}月", "detail": "里程碑審查與文件歸檔"} for m in range(1, 13)]}, 23),
}


def _inspect(s):
    group = next(sh for sh in s.Shapes if int(sh.Type) == 6)
    nodes, links = [], []
    for sh in group.GroupItems:
        if sh.Connector:
            glue = sh.ConnectorFormat
            links.append(bool(glue.BeginConnected and glue.EndConnected))
        elif " - node " in str(sh.Name):
            frame = sh.TextFrame
            nodes.append(
                (
                    ppt._box(sh),
                    float(frame.TextRange.BoundHeight) + frame.MarginTop + frame.MarginBottom <= float(sh.Height) + 2,
                    int(sh.Fill.ForeColor.ObjectThemeColor),
                    int(frame.TextRange.Font.Color.ObjectThemeColor),
                    float(frame.TextRange.Paragraphs(1).Font.Size),
                )
            )
    return ppt._box(group), nodes, links


@pytest.mark.parametrize("case", CASES)
def test_diagram(deck, slide, case, tmp_path):
    kind, options, link_count = CASES[case]
    r = ppt.ppt_diagram(slide_index=slide, diagram=kind, pres_name=deck[1], **options)
    group, nodes, links = _on(deck, slide, _inspect)
    assert r["name"] == "Diagram 1" and len(nodes) == r["nodes"]
    title_bottom = _on(deck, slide, lambda s: float(s.Shapes(1).Top) + float(s.Shapes(1).Height))
    assert group[0] >= 0 and group[1] >= title_bottom and group[0] + group[2] <= 960 and group[1] + group[3] <= 540
    if kind == "matrix":
        assert links == [False, False]  # the two axes
    else:
        assert len(links) == link_count and all(links)
    assert all(fits for _, fits, *_ in nodes)
    assert all(fill in range(5, 11) and text in ppt.ROLE_NAMES for _, _, fill, text, _ in nodes)
    assert len({size for *_, size in nodes}) == 1 and r["font_size"] >= ppt.MIN_FONT
    for i, (a, *_) in enumerate(nodes):
        for b, *_ in nodes[i + 1:]:
            assert a[0] + a[2] <= b[0] + 0.1 or b[0] + b[2] <= a[0] + 0.1 or a[1] + a[3] <= b[1] + 0.1 or b[1] + b[3] <= a[1] + 0.1
    png = tmp_path / "slide.png"
    _on(deck, slide, lambda s: s.Export(str(png), "PNG", 640, 360))
    assert png.stat().st_size > 1000


def test_diagram_placement(deck):
    # Takes the place of an empty body placeholder, and avoids what is already on the slide
    i, j = _add(
        deck,
        {"layout": TITLE_AND_CONTENT, "placeholders": [{"type": "title", "text": "標題"}]},
        {"layout": TWO_CONTENT, "placeholders": [{"index": 0, "text": "標題"}, {"index": 1, "text": "左側說明"}]},
        remove_empty=False,
    )
    assert ppt.ppt_diagram(slide_index=i, diagram="process", items=["一", "二"], pres_name=deck[1])["removed_empty_placeholders"] == 1
    assert ppt.ppt_diagram(slide_index=j, diagram="vertical_process", items=["一", "二"], pres_name=deck[1])["box"][0] > 474
    box = {"left": 500, "top": 100, "width": 300, "height": 60}
    before = _on(deck, i, lambda s: int(s.Shapes.Count))
    with pytest.raises(ValueError, match="does not fit"):
        ppt.ppt_diagram(slide_index=i, diagram="process", items=["很長的步驟名稱" * 9] * 5, pres_name=deck[1], **box)
    with pytest.raises(ValueError, match="takes 4 items"):
        ppt.ppt_diagram(slide_index=i, diagram="matrix", items=["一"], pres_name=deck[1])
    assert _on(deck, i, lambda s: int(s.Shapes.Count)) == before


# --- Not tools ---


def test_goto_without_window(deck):
    pres = run_com(lambda: get_active_app("PowerPoint.Application").Presentations.Add(0))
    try:
        name = run_com(lambda: pres.Slides.AddSlide(1, pres.SlideMaster.CustomLayouts(7)) and str(pres.Name))
        with pytest.raises(RuntimeError, match="no window"):
            ppt.goto(0, pres_name=name)
    finally:
        run_com(lambda: (setattr(pres, "Saved", -1), pres.Close()))
    with pytest.raises(ValueError, match="out of range"):
        ppt.goto(999, pres_name=deck[1])


def test_schemas_match_handlers():
    import inspect

    names = {s["function"]["name"] for s in ppt.SCHEMAS}
    assert names == set(ppt.HANDLERS) and ppt.READ_ONLY <= names
    for s in ppt.SCHEMAS:
        fn = getattr(ppt, f"_{s['function']['name']}_sync")
        params = inspect.signature(fn).parameters
        if not any(p.kind is p.VAR_KEYWORD for p in params.values()):
            assert set(s["function"]["parameters"]["properties"]) == set(params), s["function"]["name"]


def test_no_files_left():
    assert not list(Path(UPLOADS_DIR).glob("_ppt_test_*"))


def test_unsaved_deck_is_still_found_after_powerpoint_renames_it(deck):
    from src.office import powerpoint

    app = run_com(get_active_app, "PowerPoint.Application")
    pres = run_com(lambda: app.Presentations.Add(0))
    name = run_com(lambda: str(pres.Name))
    try:
        ppt.ppt_add_slides(slides=[{"layout": 0, "placeholders": [{"type": "title", "text": "改名測試"}]}], pres_name=name)
        assert run_com(lambda: str(pres.Name)) != name  # PowerPoint uses the first title
        ppt.ppt_add_slides(slides=[{"layout": 0}], pres_name=name)
        assert run_com(lambda: int(pres.Slides.Count)) == 2
        powerpoint.ppt_edit_master(font_zh="標楷體", pres_name=name)
        assert ppt.ppt_read_template(name)["fonts"]["headings"]["east_asian"] == "標楷體"
    finally:
        run_com(lambda: (setattr(pres, "Saved", -1), pres.Close()))
        powerpoint._unsaved.pop(name.lower(), None)


# --- Selected text and templates ---


def test_replace_text_keeps_formatting(deck, slide):
    def prepare(s):
        box = s.Shapes.AddTextbox(1, 50, 200, 500, 100)
        box.TextFrame.TextRange.Text = "第一點保留\r第二點要改的字😀結尾"
        box.TextFrame.TextRange.Paragraphs(2).Characters(1, 3).Font.Bold = -1
        table = s.Shapes.AddTable(2, 2, 50, 320, 300, 80)
        table.Table.Cell(2, 1).Shape.TextFrame.TextRange.Text = "舊內容"
        return s.Shapes.Count

    n = _on(deck, slide, prepare)
    box = {"slide_index": slide, "shape_path": str(n - 2), "pres_name": deck[1]}
    out = selection.ppt_replace_text(old_text="第二點要改的字😀結尾", new_text="第二點已改好😀結尾", **box)
    assert out["text"] == "第一點保留\n第二點已改好😀結尾"
    bold = _on(deck, slide, lambda s: [r.Text for r in s.Shapes(n - 1).TextFrame.TextRange.Runs() if r.Font.Bold])
    assert bold == ["第二點"]
    with pytest.raises(ValueError, match="one paragraph"):
        selection.ppt_replace_text(old_text="第一點保留\n第二點", new_text="x", **box)
    cell = {**box, "shape_path": str(n - 1)}
    assert selection.ppt_replace_text(old_text="舊", new_text="新", row=1, col=0, **cell)["text"] == "新內容"
    with pytest.raises(ValueError, match="row and col"):
        selection.ppt_replace_text(old_text="新", new_text="舊", **cell)


def test_apply_template_and_new_file(deck, slide, tmp_path, monkeypatch):
    monkeypatch.setattr(config, "TEMPLATES_DIR", tmp_path)

    def make():
        app = get_active_app("PowerPoint.Application")
        p = app.Presentations.Add(0)
        p.SlideMaster.Name = "公司"
        p.SlideMaster.Theme.ThemeColorScheme.Colors(5).RGB = 0x0000C8
        p.SlideMaster.Theme.ThemeFontScheme.MajorFont(1).Name = "Georgia"
        p.PageSetup.SlideWidth = 720
        for ext, kind in (("pptx", 24), ("potx", 26)):
            p.SaveCopyAs(str(tmp_path / f"公司.{ext}"), kind)
        p.Saved = -1
        p.Close()

    run_com(make)
    title = lambda: _on(deck, slide, lambda s: s.Shapes(1).TextFrame.TextRange.Text)  # noqa: E731
    before, count = title(), _count(deck)
    for file in ("公司.potx", "公司.pptx"):
        out = templates.ppt_apply_template(file, pres_name=deck[1])
        accent, font = run_com(lambda: (deck[0].SlideMaster.Theme.ThemeColorScheme.Colors(5).RGB, deck[0].SlideMaster.Theme.ThemeFontScheme.MajorFont(1).Name))
        assert (accent, font) == (0x0000C8, "Georgia") and title() == before and _count(deck) == count
        assert "720x540" in out["note"] and len(out["slide_layouts"]) == min(count, 60)

    made = templates.new_file("powerpoint", "公司", with_window=False)

    def close():
        app = get_active_app("PowerPoint.Application")
        p = next(p for p in app.Presentations if p.Name == made["name"])
        path, accent = p.Path, p.SlideMaster.Theme.ThemeColorScheme.Colors(5).RGB
        p.Saved = -1
        p.Close()
        return path, accent

    assert run_com(close) == ("", 0x0000C8)


def test_slides_for_mentions(deck, slide):
    assert {"label": f"第 {slide + 1} 張 測試標題", "insert": f"@第 {slide + 1} 張投影片", "kind": "投影片"} in places.listing("powerpoint", deck[1])


def test_icon_from_the_icon_service(deck, slide):
    """Uses the internet."""
    out = ppt_icons.ppt_add_icon(slide, "rocket", 100, 200, size=72, color="#C00000", pres_name=deck[1])
    assert out["icon"].startswith("rocket-") and out["format"] == "svg" and out["other_icons"] == []
    shape = _on(deck, slide, lambda s: [(sh.Left, sh.Top, sh.Width, sh.Height, sh.AlternativeText) for sh in s.Shapes][int(out["shape_path"])])
    assert shape == (100, 200, 72, 72, "rocket")
    assert ppt_icons.search("chart", "filled")[0].startswith("chart-")
    people = ppt_icons.ppt_add_icon(slide, "people", 200, 200, style="filled", pres_name=deck[1])
    assert people["icon"].startswith("people-") and len(people["other_icons"]) == 8
    ppt_icons.ppt_add_icon(slide, people["other_icons"][0], 300, 200, pres_name=deck[1])
    with pytest.raises(ValueError, match="No icon found"):
        ppt_icons.ppt_add_icon(slide, "qzxqzx", 0, 0, pres_name=deck[1])
    assert not list((config.DATA_DIR / "icons").iterdir())


def test_icon_falls_back_to_png(deck, slide, tmp_path):
    good, bad = tmp_path / "i.png", tmp_path / "missing.svg"
    Image.new("RGBA", (40, 40), (0, 0, 0, 0)).save(good)
    out = run_com(ppt_icons._insert_sync, [str(bad), str(good)], "x", "x", slide, (0, 0, 40, 40), deck[1])
    assert out["format"] == "png"


def test_only_an_untouched_new_presentation_is_reused():
    app = run_com(get_active_app, "PowerPoint.Application")
    pres = run_com(lambda: app.Presentations.Add(0))
    try:
        unused = lambda: run_com(lambda: powerpoint._is_unused(pres))  # noqa: E731
        assert unused()
        run_com(lambda: pres.Slides.AddSlide(1, pres.SlideMaster.CustomLayouts(1)) and None)
        assert unused()
        run_com(lambda: setattr(pres.Slides(1).Shapes(1).TextFrame.TextRange, "Text", "標題"))
        assert not unused()
    finally:
        run_com(lambda: (setattr(pres, "Saved", -1), pres.Close()))
