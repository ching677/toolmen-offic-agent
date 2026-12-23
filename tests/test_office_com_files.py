"""Live tests of saving, PDF export, links, breaks and slide import. They use only files they create themselves."""

from __future__ import annotations

import gc
import json
import uuid

import pymupdf
import pytest

from src import tool_registry
from src.com_worker import run_com
from src.config import WORKSPACE_DIR
from src.office import files, links, ppt_slides, word_layout
from src.office.common import get_active_app, get_or_launch_app

pytest.importorskip("win32com.client")
MODULES = (files, links, word_layout, ppt_slides)


def call(tool, **args):
    out = tool_registry.execute_tool(tool, args)
    assert not out["is_error"], (tool, out["text"])
    return json.loads(out["text"])


def fails(tool, **args):
    out = tool_registry.execute_tool(tool, args)
    assert out["is_error"], (tool, out["text"])
    return out["text"]


@pytest.fixture
def folder():
    import shutil

    path = WORKSPACE_DIR / f"_test_{uuid.uuid4().hex[:8]}"
    path.mkdir(parents=True)
    yield path
    shutil.rmtree(path, ignore_errors=True)


def _host(prog_id, collection):
    """An app in which a test makes its own files. It is quit afterwards only if it was not running before."""
    names = []

    def start():
        app, new = get_or_launch_app(prog_id)
        return new

    launched = run_com(start)

    def do(fn, name=None):
        def inner():
            app, _ = get_or_launch_app(prog_id)
            return fn(app if name is None else getattr(app, collection)(name))
        return run_com(inner)

    def stop():
        app = get_active_app(prog_id)
        items = getattr(app, collection)
        for i in range(items.Count, 0, -1):
            if str(items(i).Name) in names:
                items(i).Saved = True
                items(i).Close(*([] if collection == "Presentations" else [False]))
        if launched and not items.Count:
            app.Quit()

    do.names = names
    return do, stop


@pytest.fixture(scope="module")
def word():
    do, stop = _host("Word.Application", "Documents")

    def new(*paragraphs):
        def make(app):
            doc = app.Documents.Add()
            doc.Content.Text = "\r".join(paragraphs)
            return str(doc.Name)
        do.names.append(do(make))
        return do.names[-1]

    do.new = new
    yield do
    run_com(stop)
    run_com(gc.collect)


@pytest.fixture(scope="module")
def excel():
    do, stop = _host("Excel.Application", "Workbooks")

    def new():
        do.names.append(do(lambda app: str(app.Workbooks.Add().Name)))
        return do.names[-1]

    do.new = new
    yield do
    run_com(stop)
    run_com(gc.collect)


@pytest.fixture(scope="module")
def ppt():
    if run_com(lambda: get_active_app("PowerPoint.Application") is not None):
        pytest.skip("PowerPoint is in use")
    do, stop = _host("PowerPoint.Application", "Presentations")

    def new(*titles):
        def make(app):
            pres = app.Presentations.Add(-1)
            for i, title in enumerate(titles):
                pres.Slides.AddSlide(i + 1, pres.SlideMaster.CustomLayouts(6)).Shapes.Title.TextFrame.TextRange.Text = title
            return str(pres.Name)
        name = do(make)
        do.names.append(name)
        return name

    do.new = new
    yield do
    run_com(stop)
    run_com(gc.collect)


# --- save and export ----------------------------------------------------------


def test_word_save(word, folder):
    name = word.new("第一段", "第二段")
    assert "path is required" in fails("word_save", doc_name=name)
    saved = call("word_save", path=str(folder / "履歷"), doc_name=name)
    word.names.append(saved["name"])
    assert saved["name"] == "履歷.docx" and saved["saved"] and (folder / "履歷.docx").is_file()

    word(lambda d: d.Content.InsertAfter("新增"), "履歷.docx")
    assert not word(lambda d: bool(d.Saved), "履歷.docx")
    copy = call("word_save", action="save_copy", path="履歷_v2", doc_name="履歷.docx")  # next to the open file
    assert copy["path"] == str((folder / "履歷_v2.docx").resolve())
    assert not word(lambda d: bool(d.Saved), "履歷.docx")  # the open file is as it was
    import docx

    assert "新增" in docx.Document(folder / "履歷_v2.docx").paragraphs[-1].text
    assert "新增" not in docx.Document(folder / "履歷_v2.docx").paragraphs[0].text
    assert call("word_save", doc_name="履歷.docx")["saved"]

    pdf = call("word_save", action="export_pdf", doc_name="履歷.docx")
    assert pdf["pages"] == 1 and pdf["path"].endswith("履歷.pdf")
    assert "第一段" in pymupdf.open(pdf["path"])[0].get_text()
    before = (folder / "履歷_v2.docx").read_bytes()
    assert "already exists" in fails("word_save", action="save_copy", path="履歷_v2.docx", doc_name="履歷.docx")
    assert (folder / "履歷_v2.docx").read_bytes() == before
    call("word_save", action="save_copy", path="履歷_v2.docx", overwrite=True, doc_name="履歷.docx")
    assert "open file itself" in fails("word_save", action="save_copy", path="履歷.docx", overwrite=True, doc_name="履歷.docx")
    assert "Use save_copy" in fails("word_save", path="別名", doc_name="履歷.docx")
    assert "not .xlsx" in fails("word_save", action="save_copy", path="a.xlsx", doc_name="履歷.docx")
    for bad in (r"C:\Windows\a.docx", r"..\..\..\..\a.docx"):
        assert "not allowed" in fails("word_save", action="save_copy", path=bad, doc_name="履歷.docx")


def test_excel_save(excel, folder):
    name = excel.new()
    excel(lambda b: [setattr(b.Worksheets(1).Range("A1"), "Value", "表一"), b.Worksheets.Add()] and None, name)
    excel(lambda b: [setattr(b.Worksheets(1), "Name", "第二"), setattr(b.Worksheets("第二").Range("A1"), "Value", "表二")] and None, name)
    saved = call("excel_save", path=str(folder / "表.xlsx"), workbook_name=name)
    excel.names.append(saved["name"])
    assert saved["saved"] and saved["name"] == "表.xlsx"
    assert call("excel_save", action="save_copy", path="副本", workbook_name="表.xlsx")["path"].endswith("副本.xlsx")
    assert call("excel_save", action="export_pdf", workbook_name="表.xlsx")["pages"] == 2
    one = call("excel_save", action="export_pdf", path="一張.pdf", sheet="第二", workbook_name="表.xlsx")
    assert one["pages"] == 1 and "表二" in pymupdf.open(one["path"])[0].get_text()
    assert excel(lambda b: bool(b.Application.DisplayAlerts), "表.xlsx")


def test_ppt_save(ppt, folder):
    name = ppt.new("第一張", "第二張")
    saved = call("ppt_save", path=str(folder / "簡報"), pres_name=name)
    ppt.names.append(saved["name"])
    assert saved["saved"] and saved["name"] == "簡報.pptx"
    assert call("ppt_save", action="save_copy", path="副本", pres_name="簡報.pptx")["path"].endswith("副本.pptx")
    assert call("ppt_save", action="export_pdf", pres_name="簡報.pptx")["pages"] == 2
    assert ppt(lambda p: str(p.Name), "簡報.pptx") == "簡報.pptx"


# --- links ------------------------------------------------------------------------


def test_word_links(word):
    name = word.new("請看公司網站", "第二段", "結尾")
    one = call("word_hyperlinks", action="add", paragraph_index=0, text="公司網站", url="www.example.com/a", doc_name=name)
    assert one == {"text": "公司網站", "url": "https://www.example.com/a", "place": ""}
    two = call("word_hyperlinks", action="add", paragraph_index=1, new_text="回到開頭", to_paragraph=0, doc_name=name)
    assert two["text"] == "回到開頭" and two["place"].startswith("_Link")
    listed = call("word_hyperlinks", doc_name=name)["links"]
    assert [(x["index"], x["paragraph_index"]) for x in listed] == [(0, 0), (1, 1)]
    call("word_hyperlinks", action="edit", index=0, url="someone@example.com", new_text="寫信", doc_name=name)
    assert call("word_hyperlinks", doc_name=name)["links"][0]["url"] == "mailto:someone@example.com"
    call("word_hyperlinks", action="remove", index=0, doc_name=name)
    assert [x["text"] for x in call("word_hyperlinks", doc_name=name)["links"]] == ["回到開頭"]
    assert word(lambda d: d.Paragraphs(1).Range.Text, name) == "請看寫信\r"
    assert word(lambda d: d.Paragraphs(2).Range.Text, name).startswith("第二段")
    assert "Not a web" in fails("word_hyperlinks", action="add", paragraph_index=0, text="請看", url="javascript:alert(1)", doc_name=name)
    assert "not both" in fails("word_hyperlinks", action="add", paragraph_index=0, text="請看", doc_name=name)
    assert "does not contain" in fails("word_hyperlinks", action="add", paragraph_index=0, text="沒有", url="https://a.tw", doc_name=name)


def test_excel_links(excel):
    name = excel.new()
    excel(lambda b: setattr(b.Worksheets(1), "Name", "它's 表"), name)
    excel(lambda b: setattr(b.Worksheets(1).Range("A1"), "Formula", "=1+1"), name)
    add = lambda **a: call("excel_hyperlinks", action="add", sheet=0, workbook_name=name, **a)  # noqa: E731
    assert add(cell="A1", url="https://example.com")["cell"] == "A1"
    assert excel(lambda b: b.Worksheets(1).Range("A1").Formula, name) == "=1+1"
    assert add(cell="B2", to_cell="它's 表!C3", new_text="看細節")["place"] == "'它''s 表'!C3"
    assert add(cell="B3", to_cell="D4")["text"]
    assert excel(lambda b: b.Worksheets(1).Range("B2").Value, name) == "看細節"
    assert "Use edit" in fails("excel_hyperlinks", action="add", sheet=0, cell="A1", url="https://a.tw", workbook_name=name)
    call("excel_hyperlinks", action="edit", sheet=0, cell="B2", url="https://a.tw", workbook_name=name)
    links_now = {x["cell"]: (x["url"], x["place"]) for x in call("excel_hyperlinks", workbook_name=name)["links"]}
    assert links_now["B2"] == ("https://a.tw/", "") and len(links_now) == 3, links_now
    call("excel_hyperlinks", action="remove", sheet=0, cell="B2", workbook_name=name)
    assert call("excel_hyperlinks", workbook_name=name)["total"] == 2
    assert excel(lambda b: b.Worksheets(1).Range("B2").Value, name) == "看細節"


def test_ppt_links(ppt):
    name = ppt.new("前往網站", "第二張")
    out = call("ppt_hyperlinks", action="add", slide_index=0, shape=0, text="網站", url="https://example.com", pres_name=name)
    assert out["links"][0]["text"] == "網站" and out["links"][0]["url"].startswith("https://example.com")
    out = call("ppt_hyperlinks", action="add", slide_index=1, shape=0, to_slide=0, pres_name=name)
    assert out["links"][0]["to_slide"] == 0 and not out["links"][0]["url"]
    call("ppt_hyperlinks", action="edit", slide_index=0, index=0, to_slide=1, pres_name=name)
    listed = call("ppt_hyperlinks", pres_name=name)["links"]
    assert [x.get("to_slide") for x in listed] == [1, 0]
    call("ppt_hyperlinks", action="remove", slide_index=0, index=0, pres_name=name)
    assert call("ppt_hyperlinks", pres_name=name)["total"] == 1
    assert ppt(lambda p: p.Slides(1).Shapes(1).TextFrame.TextRange.Text, name) == "前往網站"


# --- breaks -------------------------------------------------------------------------


def test_breaks(word):
    name = word.new("一", "二", "三", "四")
    out = call("word_breaks", action="insert", paragraph_index=1, doc_name=name)
    assert [b["kind"] for b in out["breaks"]] == ["page"] and out["breaks"][0]["followed_by"].startswith("二")
    assert word(lambda d: d.ComputeStatistics(2), name) == 2
    call("word_breaks", action="insert", paragraph_index=2, kind="section_continuous", doc_name=name)
    call("word_breaks", action="insert", paragraph_index=0, kind="column", doc_name=name)
    kinds = [b["kind"] for b in call("word_breaks", doc_name=name)["breaks"]]
    assert sorted(kinds) == ["column", "page", "section_continuous"], kinds
    for _ in kinds:
        call("word_breaks", action="delete", index=0, doc_name=name)
    assert call("word_breaks", doc_name=name)["total"] == 0
    assert word(lambda d: d.Content.Text.replace("\r", ""), name) == "一二三四"


@pytest.mark.parametrize("first, last, want", [(1, 1, "plp"), (0, 1, "lp"), (3, 3, "pl"), (0, 3, "l")])
def test_isolate(word, first, last, want):
    name = word.new("一", "二", "三", "四")
    out = call("word_breaks", action="isolate", paragraph_index=first, end_paragraph=last, doc_name=name)
    assert "".join(s["orientation"][0] for s in out["sections"]) == want
    text = word(lambda d: d.Sections(1 + out["section_index"]).Range.Text, name)
    assert text.strip("\r\x0c") == "\r".join("一二三四"[first : last + 1])
    again = call("word_breaks", action="isolate", paragraph_index=out["sections"][out["section_index"]]["first_paragraph"],
                 orientation="portrait", doc_name=name) if first == last else None
    assert again is None or len(again["sections"]) == len(want)  # no second set of breaks


def test_isolate_a_table(word):
    name = word.new("前", "後")
    call("word_write_table", action="insert", rows=2, cols=2, data=[["a", "b"], ["c", "d"]], after_paragraph=0, doc_name=name)
    out = call("word_breaks", action="isolate", paragraph_index=1, doc_name=name)
    assert [s["orientation"] for s in out["sections"]] == ["portrait", "landscape", "portrait"]
    assert word(lambda d: (d.Tables.Count, d.Sections(2).Range.Tables.Count, d.Tables(1).Rows.Count), name) == (1, 1, 2)
    assert "inside a table" in fails("word_breaks", action="insert", paragraph_index=out["sections"][1]["first_paragraph"] + 3, doc_name=name)


# --- slides from another deck ----------------------------------------------------------


@pytest.mark.parametrize("keep", [False, True])
def test_import_slides(ppt, folder, keep):
    source = ppt.new("甲", "乙", "丙")
    ppt(lambda p: setattr(p.SlideMaster.Background.Fill.ForeColor, "RGB", 0x0000FF), source)
    target = ppt.new("原本一", "原本二")
    titles = [s["title"] for s in call("ppt_import_slides", source=source, pres_name=target)["slides"]]
    assert titles == ["甲", "乙", "丙"]
    out = call("ppt_import_slides", action="insert", source=source, slides=[2, 0], position=1, keep_design=keep, pres_name=target)
    assert [s["title"] for s in out["inserted"]] == ["丙", "甲"] and out["slide_count"] == 4
    colors = ppt(lambda p: [int(s.Background.Fill.ForeColor.RGB) for s in p.Slides], target)
    assert [c == 0x0000FF for c in colors] == [False, keep, keep, False]
    assert ppt(lambda p: p.Designs.Count, target) == (2 if keep else 1)
    assert ppt(lambda app: app.Presentations.Count) == 2 and ppt(lambda p: p.Slides.Count, source) == 3

    saved = call("ppt_save", action="save_copy", path=str(folder / "來源"), pres_name=source)["path"]
    assert call("ppt_import_slides", action="insert", source=saved, slides=[1], pres_name=target)["inserted"][0]["slide_index"] == 4
    assert "itself" in fails("ppt_import_slides", source=target, pres_name=target)
    assert "out of range" in fails("ppt_import_slides", action="insert", source=source, slides=[0, 9], pres_name=target)
    assert ppt(lambda p: p.Slides.Count, target) == 5


def test_schemas_match_functions():
    for module in MODULES:
        names = {s["function"]["name"] for s in module.SCHEMAS}
        assert names == set(module.HANDLERS) and module.READ_ONLY <= names
        for schema in module.SCHEMAS:
            name = schema["function"]["name"]
            fn = getattr(module, f"_{name}_sync", None) or getattr(module, name)
            assert set(schema["function"]["parameters"]["properties"]) == set(fn.__code__.co_varnames[: fn.__code__.co_argcount]), name
