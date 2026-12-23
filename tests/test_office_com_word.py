"""Live tests of the Word review and reference tools. They use only documents they create themselves."""

from __future__ import annotations

import gc
import json
from pathlib import Path

import pytest
from PIL import Image

from src import config, tool_registry
from src.com_worker import run_com
from src.office import places, selection, templates, word, word_refs, word_review
from src.office.common import get_or_launch_app

pytest.importorskip("win32com.client")


@pytest.fixture(scope="module", autouse=True)
def word_app():
    """Quit Word afterwards only if it was not running, and only if nobody opened a file meanwhile."""

    def start():
        app, new = get_or_launch_app("Word.Application")
        if new:
            app.Visible = False  # quicker, and a click in the window cannot make Word refuse a call
        return new, _labels(app)

    launched, labels = run_com(start)
    yield

    def close() -> None:
        app, _ = get_or_launch_app("Word.Application")
        scratch = app.Documents.Add()  # Word only gives up a label while a document is open
        for i in range(app.CaptionLabels.Count, 0, -1):
            if app.CaptionLabels(i).Name not in labels:
                app.CaptionLabels(i).Delete()
        scratch.Close(False)
        if launched and app.Documents.Count == 0:
            app.Quit(False)
        elif launched:
            app.Visible = True

    run_com(close)
    run_com(gc.collect)


def _labels(app) -> list[str]:
    return [app.CaptionLabels(i).Name for i in range(1, app.CaptionLabels.Count + 1)]


@pytest.fixture
def new_doc():
    names: list[str] = []

    def make(*paragraphs: str) -> str:
        def create() -> str:
            app, _ = get_or_launch_app("Word.Application")
            doc = app.Documents.Add()
            names.append(doc.Name)
            if paragraphs:
                doc.Content.Text = "\r".join(paragraphs)
            return doc.Name

        return run_com(create)

    make.names = names
    yield make

    def close() -> None:
        app, _ = get_or_launch_app("Word.Application")
        for name in names:
            app.Documents(name).Close(False)

    run_com(close)


def on(name: str, fn):
    """Run fn(doc) on the COM thread for one of the test's own documents."""

    def call():
        app, _ = get_or_launch_app("Word.Application")
        return fn(app.Documents(name))

    return run_com(call)


def texts(name: str) -> list[str]:
    return [p["text"] for p in word.word_get_document_text(doc_name=name)["paragraphs"]]


def numbers(name: str) -> list[str]:
    return on(name, lambda d: [p.Range.ListFormat.ListString for p in d.Paragraphs])


def style(name: str, index: int, builtin: int) -> None:
    def do(d):
        d.Paragraphs(index + 1).Style = d.Styles(builtin)

    on(name, do)


def track(name: str, value: bool = True) -> None:
    on(name, lambda d: setattr(d, "TrackRevisions", value))


# --- comments ---


def test_comments(new_doc):
    name = new_doc("第一段中文內容", "第二段")
    word.word_write_table(data=[["甲", "乙"], ["丙", "丁"]], doc_name=name)
    word.word_add_comment(0, "請補充資料", doc_name=name)
    word.word_add_comment(1, "用詞再確認", doc_name=name)
    cell = next(i for i, t in enumerate(texts(name)) if t == "丁")
    word.word_add_comment(cell, "表格裡的註解", doc_name=name)

    listed = word_review.word_comments(doc_name=name)
    assert [c["text"] for c in listed["comments"]] == ["請補充資料", "用詞再確認", "表格裡的註解"]
    assert [c["paragraph_index"] for c in listed["comments"]] == [0, 1, cell]
    assert listed["comments"][0]["anchor"] == "第一段中文內容"

    word_review.word_comments(action="reply", indices=[1, 3], text="已補充", doc_name=name)
    listed = word_review.word_comments(doc_name=name)["comments"]
    assert [[r["text"] for r in c["replies"]] for c in listed] == [["已補充"], [], ["已補充"]]
    assert on(name, lambda d: d.Comments(2).Ancestor.Index) == 1  # a threaded reply, not a new comment

    # Answering a reply stays in the same thread.
    word_review.word_comments(action="reply", indices=[listed[0]["replies"][0]["index"]], text="謝謝", doc_name=name)
    listed = word_review.word_comments(doc_name=name)["comments"]
    assert [r["text"] for r in listed[0]["replies"]] == ["已補充", "謝謝"]

    word_review.word_comments(action="resolve", indices=[listed[0]["index"], listed[1]["index"]], doc_name=name)
    assert on(name, lambda d: d.Comments(1).Done) is True
    open_only = word_review.word_comments(include_resolved=False, doc_name=name)
    assert [c["text"] for c in open_only["comments"]] == ["表格裡的註解"] and open_only["resolved_not_shown"] == 2
    word_review.word_comments(action="reopen", indices=[1], doc_name=name)
    assert on(name, lambda d: d.Comments(1).Done) is False

    # A parent together with one of its replies, and another thread.
    out = word_review.word_comments(action="delete", indices=[1, 2, listed[1]["index"]], doc_name=name)
    assert out["comment_count"] == 2
    left = word_review.word_comments(doc_name=name)["comments"]
    assert [c["text"] for c in left] == ["表格裡的註解"] and len(left[0]["replies"]) == 1

    with pytest.raises(ValueError, match="No comment with index"):
        word_review.word_comments(action="resolve", indices=[9], doc_name=name)
    with pytest.raises(ValueError, match="text is required"):
        word_review.word_comments(action="reply", indices=[1], doc_name=name)
    with pytest.raises(FileNotFoundError):
        word_review.word_comments(doc_name="沒有這個檔案.docx")
    assert word_review.word_comments(max_results=0, doc_name=name)["truncated"] is True


# --- tracked changes ---


def _tracked_doc(new_doc) -> str:
    name = new_doc("第一段文字內容", "第二段", "第三段", "結尾")
    word.word_write_table(data=[["甲", "乙"], ["丙", "丁"]], doc_name=name)
    track(name)

    def edit(d):
        d.Range(0, 2).Delete()  # 第一
        d.Range(4, 6).Bold = True  # 字內
        d.Paragraphs(2).Range.InsertBefore("新增")
        d.Tables(1).Cell(1, 1).Range.InsertBefore("插入")
        d.Tables(1).Cell(2, 2).Range.Text = "改"
        d.Tables(1).Rows.Add()
        d.Sections(1).Footers(1).Range.Text = "頁尾"

    on(name, edit)
    return name


def test_revisions_list(new_doc):
    name = _tracked_doc(new_doc)
    listed = word_review.word_revisions(doc_name=name)
    got = [(r["type"], r["text"], r["paragraph_index"]) for r in listed["revisions"]]
    all_texts = texts(name)
    assert got[:3] == [("delete", "第一", 0), ("format", "字內", 0), ("insert", "新增", 1)]
    assert ("insert", "插入", all_texts.index("插入甲")) in got
    assert ("insert", "改") in [g[:2] for g in got] and ("delete", "丁") in [g[:2] for g in got]
    assert listed["revisions"][-1]["location"] == "footer" and listed["revisions"][-1]["paragraph_index"] is None
    assert listed["revisions"][2]["context"].startswith("第一段文字內容[…]第二段")
    assert listed["tracking"] is True and listed["total"] == len(got)
    assert listed["revisions"][0]["author"] and listed["revisions"][0]["date"]


def test_revisions_accept_reject_several(new_doc):
    name = _tracked_doc(new_doc)
    items = word_review.word_revisions(doc_name=name)["revisions"]
    index = {(r["type"], r["text"]): r["index"] for r in items}
    total = len(items)

    # Every other one, given out of order: the ones in between must survive untouched.
    chosen = [index["insert", "改"], index["delete", "第一"], index["insert", "新增"]]
    out = word_review.word_revisions(action="accept", indices=chosen, doc_name=name)
    assert (out["processed"], out["remaining"]) == (3, total - 3)
    assert "note" not in out
    after = word_review.word_revisions(doc_name=name)["revisions"]
    assert [(r["type"], r["text"]) for r in after] == [(r["type"], r["text"]) for r in items if r["index"] not in chosen]
    assert texts(name)[0] == "段文字內容" and texts(name)[1] == "新增第二段"

    index = {(r["type"], r["text"]): r["index"] for r in after}
    row = next(r["index"] for r in after if r["type"] == "insert" and r["text"] == "")
    out = word_review.word_revisions(
        action="reject", indices=[index["insert", "插入"], index["format", "字內"], row], doc_name=name
    )
    assert out["remaining"] == total - 6
    assert on(name, lambda d: (d.Tables(1).Rows.Count, d.Tables(1).Cell(1, 1).Range.Text, d.Range(2, 4).Bold)) == (2, "甲\r\x07", 0)
    assert out["tracking"] is True and on(name, lambda d: d.TrackRevisions) is True

    out = word_review.word_revisions(action="reject", all=True, doc_name=name)
    assert out["remaining"] == 0
    assert on(name, lambda d: d.Tables(1).Cell(2, 2).Range.Text) == "改丁\r\x07"
    assert on(name, lambda d: d.Sections(1).Footers(1).Range.Text) == "\r"


def test_revisions_by_author_and_errors(new_doc):
    name = new_doc()
    body = "".join(
        f'<w:p><w:r><w:t>第{i}段</w:t></w:r><w:ins w:id="{i}" w:author="{who}" w:date="2026-01-02T03:04:00Z">'
        f"<w:r><w:t>{who}加</w:t></w:r></w:ins></w:p>"
        for i, who in enumerate(["王小明", "Amy", "王小明", "Amy"], 1)
    )
    word.word_insert_ooxml(ooxml=body, doc_name=name)
    listed = word_review.word_revisions(author="王小明", doc_name=name)
    assert listed["total"] == 2 and {r["author"] for r in listed["revisions"]} == {"王小明"}
    out = word_review.word_revisions(action="reject", author="王小明", doc_name=name)
    assert (out["processed"], out["remaining"], out["tracking"]) == (2, 2, False)
    joined = "\n".join(texts(name))
    assert "王小明加" not in joined and joined.count("Amy加") == 2
    out = word_review.word_revisions(action="accept", all=True, doc_name=name)
    assert out["remaining"] == 0 and "\n".join(texts(name)).count("Amy加") == 2

    with pytest.raises(ValueError, match="indices, author, or all"):
        word_review.word_revisions(action="accept", doc_name=name)
    with pytest.raises(ValueError, match="no tracked change"):
        word_review.word_revisions(action="accept", indices=[1], doc_name=name)
    with pytest.raises(ValueError, match="Unsupported action"):
        word_review.word_revisions(action="merge", doc_name=name)


def test_one_undo_step_and_goto(new_doc):
    name = _tracked_doc(new_doc)
    before = word_review.word_revisions(doc_name=name)["total"]
    word_review.word_revisions(action="accept", indices=[1, 2, 3], doc_name=name)
    on(name, lambda d: d.Undo(1))
    assert word_review.word_revisions(doc_name=name)["total"] == before

    assert word_review.goto(2, name)["text"] == "第三段"
    assert on(name, lambda d: d.ActiveWindow.Selection.Text) == "第三段\r"
    assert word_review.goto_revision(3, name)["text"] == "新增"
    assert on(name, lambda d: d.ActiveWindow.Selection.Text) == "新增"
    with pytest.raises(ValueError, match="out of range"):
        word_review.goto(999, name)


# --- notes and bookmarks ---


def test_notes(new_doc):
    name = new_doc("這裡引用文獻，然後繼續。", "第二段")
    word.word_write_table(data=[["格子", "乙"]], doc_name=name)
    add = lambda **k: word_refs.word_notes(action="add", doc_name=name, **k)  # noqa: E731
    assert add(paragraph_index=1, text="段尾註腳")["index"] == 1
    assert add(paragraph_index=0, after_text="文獻", text="王小明（2025）")["index"] == 1
    cell = texts(name).index("格子")
    assert add(paragraph_index=cell, text="表格註腳")["index"] == 3
    assert add(paragraph_index=0, kind="endnote", text="章節附註")["index"] == 1
    listed = word_refs.word_notes(doc_name=name)["notes"]
    assert [(n["kind"], n["text"], n["paragraph_index"]) for n in listed] == [
        ("footnote", "王小明（2025）", 0), ("footnote", "段尾註腳", 1), ("footnote", "表格註腳", cell), ("endnote", "章節附註", 0),
    ]
    assert listed[0]["after"].endswith("文獻")

    word_refs.word_notes(action="edit", index=2, text="改過的註腳", doc_name=name)
    assert on(name, lambda d: d.Footnotes(2).Range.Text) == "改過的註腳"
    assert word_refs.word_notes(action="delete", index=1, doc_name=name)["count"] == 2
    assert on(name, lambda d: d.Paragraphs(1).Range.Text).startswith("這裡引用文獻，")
    # Text right behind a note's mark can still be found.
    add(paragraph_index=1, after_text="第二", text="中間")
    assert word_refs.word_notes(kind="footnote", doc_name=name)["notes"][0]["text"] == "中間"

    with pytest.raises(ValueError, match="does not contain"):
        add(paragraph_index=0, after_text="沒有這個", text="x")
    with pytest.raises(ValueError, match="No endnote"):
        word_refs.word_notes(action="edit", kind="endnote", index=5, text="x", doc_name=name)
    track(name)
    assert "Track changes" in word_refs.word_notes(action="delete", index=1, doc_name=name)["note"]


def test_bookmarks(new_doc):
    name = new_doc("甲方：全新股份有限公司", "乙方")
    word_refs.word_bookmarks(action="add", name="甲方名稱", paragraph_index=0, text="全新股份有限公司", doc_name=name)
    word_refs.word_bookmarks(action="add", name="Party_B", paragraph_index=1, doc_name=name)
    assert word_refs.word_bookmarks(doc_name=name)["bookmarks"] == [
        {"name": "甲方名稱", "paragraph_index": 0, "text": "全新股份有限公司"},
        {"name": "Party_B", "paragraph_index": 1, "text": "乙方"},
    ]
    assert on(name, lambda d: d.Bookmarks("甲方名稱").Range.Text) == "全新股份有限公司"
    with pytest.raises(ValueError, match="already exists"):
        word_refs.word_bookmarks(action="add", name="Party_B", paragraph_index=0, doc_name=name)
    with pytest.raises(ValueError, match="starts with a letter"):
        word_refs.word_bookmarks(action="add", name="1 bad", paragraph_index=0, doc_name=name)
    word_refs.word_bookmarks(action="delete", name="Party_B", doc_name=name)
    assert on(name, lambda d: d.Bookmarks.Exists("Party_B")) is False
    with pytest.raises(ValueError, match="not found"):
        word_refs.word_bookmarks(action="delete", name="Party_B", doc_name=name)


# --- captions and cross-references ---


def _picture(tmp_path: Path, name: str, after: int) -> None:
    file = tmp_path / "pic.png"
    Image.new("RGB", (120, 60), (37, 99, 235)).save(str(file))

    def add(d):
        rng = d.Paragraphs(after + 1).Range
        rng.InsertParagraphAfter()
        para = d.Paragraphs(after + 2)
        d.InlineShapes.AddPicture(str(file), False, True, para.Range)
        d.Paragraphs(after + 2).Alignment = 1

    on(name, add)


def test_captions(new_doc, tmp_path):
    name = new_doc("前言", "中段", "結尾")
    _picture(tmp_path, name, 1)
    add = lambda **k: word_refs.word_captions(action="add", doc_name=name, **k)  # noqa: E731
    first = add(label="圖", text="流程說明", image_index=0, font_zh="標楷體", font_en="Times New Roman", font_size=10)
    assert first["caption"] == "圖 1 流程說明" and first["paragraph_index"] == 3
    look = on(name, lambda d: (lambda p: (p.Alignment, p.Range.Font.NameFarEast, p.Range.Font.Size, p.Style.NameLocal, d.Styles(-35).NameLocal))(d.Paragraphs(4)))
    assert look[:3] == (1, "標楷體", 10) and look[3] == look[4]
    assert on(name, lambda d: d.Paragraphs(3).KeepWithNext) == -1

    # One in front renumbers the one behind.
    assert add(label="圖", text="：前面的圖", paragraph_index=0, position="above")["caption"] == "圖 1：前面的圖"
    assert texts(name)[:3] == ["圖 1：前面的圖", "前言", "中段"] and "圖 2 流程說明" in texts(name)

    # Tables: above by default, also as the very first thing in the document, with merged cells.
    word.word_write_table(data=[["甲", "乙"], ["丙", "丁"]], doc_name=name)
    assert add(label="表", text="產量", table_index=0)["caption"] == "表 1 產量"
    all_texts = texts(name)
    assert all_texts[all_texts.index("甲") - 1] == "表 1 產量"
    assert add(label="Table", text="below", table_index=0, position="below")["caption"] == "Table 1 below"
    assert texts(name)[all_texts.index("丁") + 2] == "Table 1 below"
    assert add(label="My Label", paragraph_index=0)["caption"] == "My Label 1"

    listed = word_refs.word_captions(doc_name=name)["captions"]
    assert [(c["label"], c["number"]) for c in listed] == [("圖", "1"), ("My_Label", "1"), ("圖", "2"), ("表", "1"), ("Table", "1")]
    assert [c["index"] for c in word_refs.word_captions(label="圖", doc_name=name)["captions"]] == [1, 2]
    for c in listed:
        assert texts(name)[c["paragraph_index"]] == c["text"]

    with pytest.raises(ValueError, match="exactly one"):
        add(label="圖", text="x")
    with pytest.raises(ValueError, match="table_index 7"):
        add(label="表", table_index=7)

    # A bookmark at the start of the text behind the table does not take in the caption.
    other = new_doc("前", "後面文字")
    word.word_write_table(data=[["甲", "乙"]], after_paragraph=0, doc_name=other)
    behind = texts(other).index("後面文字")
    word_refs.word_bookmarks(action="add", name="後面", paragraph_index=behind, doc_name=other)
    word_refs.word_captions(action="add", label="表", text="下方", table_index=0, position="below", doc_name=other)
    assert texts(other)[behind:] == ["表 1 下方", "後面文字"]
    assert on(other, lambda d: d.Bookmarks("後面").Range.Text) == "後面文字"

    other = new_doc()

    def table_first(d):
        t = d.Tables.Add(d.Range(0, 0), 2, 2)
        t.Cell(1, 1).Merge(t.Cell(2, 1))

    on(other, table_first)
    made = word_refs.word_captions(action="add", label="表", text="開頭", table_index=0, doc_name=other)
    assert (made["caption"], made["paragraph_index"]) == ("表 1 開頭", 0)
    assert on(other, lambda d: (d.Tables.Count, d.Paragraphs(1).Range.Information(12))) == (1, False)


def test_caption_keeps_neighbours(new_doc):
    """Bookmarks around the target, and the text style next to it, stay as they were."""
    name = new_doc("前面", "標題文字", "後面")
    style(name, 1, -2)
    word_refs.word_bookmarks(action="add", name="標記", paragraph_index=1, doc_name=name)
    word_refs.word_captions(action="add", label="圖", text="上", paragraph_index=1, position="above", doc_name=name)
    word_refs.word_captions(action="add", label="圖", text="下", paragraph_index=2, position="below", doc_name=name)
    assert texts(name) == ["前面", "圖 1 上", "標題文字", "圖 2 下", "後面"]
    assert on(name, lambda d: d.Bookmarks("標記").Range.Text) == "標題文字"
    styles = on(name, lambda d: [p.Style.NameLocal for p in d.Paragraphs])
    normal, heading, caption = on(name, lambda d: [d.Styles(i).NameLocal for i in (-1, -2, -35)])
    assert styles == [normal, caption, heading, caption, normal]


def test_cross_references(new_doc):
    name = new_doc("第一章", "如[圖1]所示，[圖1]很清楚，見第[N]圖與[頁]頁。", "圖片一", "圖片二", "看「[章]」與[書籤]、[註]", "尾段")
    style(name, 0, -2)
    for at, text in ((2, "流程"), (4, "結構")):
        word_refs.word_captions(action="add", label="圖", text=text, paragraph_index=at, font_size=8, doc_name=name)
    word_refs.word_bookmarks(action="add", name="條款", paragraph_index=7, text="尾段", doc_name=name)
    word_refs.word_notes(action="add", paragraph_index=0, text="腳註", doc_name=name)

    listed = word_refs.word_cross_reference(doc_name=name)
    assert [i["text"] for i in listed["caption:圖"]] == ["圖 1 流程", "圖 2 結構"]
    assert listed["bookmark"][0]["text"] == "條款" and len(listed["heading"]) == 1 and len(listed["footnote"]) == 1

    ins = lambda **k: word_refs.word_cross_reference(action="insert", doc_name=name, **k)  # noqa: E731
    assert ins(target_type="caption", label="圖", target="圖 1", placeholder="[圖1]")["inserted"] == 2
    assert ins(target_type="caption", label="圖", target=2, show="number", paragraph_index=1, placeholder="[N]")["result"] == "2"
    assert ins(target_type="caption", label="圖", target="結構", show="page", placeholder="[頁]")["result"] == "1"
    assert texts(name)[1] == "如圖 1所示，圖 1很清楚，見第2圖與1頁。"
    ins(target_type="heading", target=1, placeholder="[章]")
    ins(target_type="bookmark", target="條款", placeholder="[書籤]")
    ins(target_type="footnote", target=1, placeholder="[註]")
    ins(target_type="caption", label="圖", target=2, show="full_text", paragraph_index=7)
    assert texts(name)[6] == "看「第一章」與尾段、1"
    assert texts(name)[7] == "尾段圖 2 結構"
    # The reference looks like its surroundings, not like the 8 pt caption.
    assert on(name, lambda d: {f.Result.Font.Size for f in d.Paragraphs(2).Range.Fields if f.Type == 3}) == {
        on(name, lambda d: d.Paragraphs(2).Range.Characters(1).Font.Size)
    }

    # Live: a new first caption moves every number, also the number-only one.
    word_refs.word_captions(action="add", label="圖", text="新的第一張", paragraph_index=0, doc_name=name)
    assert texts(name)[2] == "如圖 2所示，圖 2很清楚，見第3圖與1頁。"

    with pytest.raises(ValueError, match="no automatic number"):
        ins(target_type="heading", target=1, show="number", paragraph_index=2)
    assert texts(name)[2] == "如圖 2所示，圖 2很清楚，見第3圖與1頁。"
    with pytest.raises(ValueError, match="No 圖 caption matches"):
        ins(target_type="caption", label="圖", target="圖 9", paragraph_index=2)
    with pytest.raises(ValueError, match="does not contain"):
        ins(target_type="caption", label="圖", target=1, placeholder="[沒有]")
    with pytest.raises(ValueError, match="cannot show a note's text"):
        ins(target_type="footnote", target=1, show="full_text", paragraph_index=2)


def test_cross_reference_with_tracking_and_in_table(new_doc):
    name = new_doc("圖片")
    word_refs.word_captions(action="add", label="圖", text="甲", paragraph_index=0, doc_name=name)
    word.word_write_table(data=[["見[圖1]", "乙"]], doc_name=name)
    track(name)
    cell = next(i for i, t in enumerate(texts(name)) if t.startswith("見"))
    word_refs.word_cross_reference(
        action="insert", target_type="caption", label="圖", target=1, paragraph_index=cell, placeholder="[圖1]", doc_name=name
    )
    assert on(name, lambda d: d.TrackRevisions) is True
    word_review.word_revisions(action="accept", all=True, doc_name=name)
    assert texts(name)[cell] == "見圖 1"
    assert on(name, lambda d: d.Tables(1).Range.Fields.Count) == 1


# --- numbering ---


def test_numbering_restart_and_continue(new_doc, tmp_path):
    name = new_doc(*"甲乙丙", "說明", *"丁戊己", "結尾")
    num = lambda **k: word_refs.word_numbering(doc_name=name, **k)  # noqa: E731
    num(action="apply", style="numbered", number_format="一、", paragraph_index=0, end_paragraph=2)
    num(action="apply", style="numbered", number_format="一、", paragraph_index=4, end_paragraph=6)
    assert numbers(name) == ["一、", "二、", "三、", "", "一、", "二、", "三、", ""]
    listed = num()
    assert [[i["paragraph_index"] for i in li["items"]] for li in listed["lists"]] == [[0, 1, 2], [4, 5, 6]]
    assert [(i["issue"], i["paragraph_index"]) for i in listed["issues"]] == [("restart", 4)]

    num(action="continue_previous", paragraph_index=4)
    assert numbers(name) == ["一、", "二、", "三、", "", "四、", "五、", "六、", ""]
    assert num()["issues"] == [] and len(num()["lists"]) == 1
    with pytest.raises(ValueError, match="already continues"):
        num(action="continue_previous", paragraph_index=5)

    num(action="restart_at", paragraph_index=5, value=8)
    assert numbers(name) == ["一、", "二、", "三、", "", "四、", "八、", "九、", ""]
    gap = num()["issues"]
    assert [(i["issue"], i["paragraph_index"], i["expected"]) for i in gap] == [("gap", 5, 5)]

    # Still so in the saved file.
    file = str(tmp_path / "numbers.docx")

    def save(d) -> str:
        d.SaveAs2(file, 12)
        return d.Name

    new_doc.names[:] = [on(name, save)]

    def read():
        app, _ = get_or_launch_app("Word.Application")
        copy_path = str(tmp_path / "copy.docx")
        Path(copy_path).write_bytes(Path(file).read_bytes())
        d = app.Documents.Open(copy_path, False, True, False)
        try:
            return [p.Range.ListFormat.ListString for p in d.Paragraphs]
        finally:
            d.Close(False)

    assert run_com(read) == ["一、", "二、", "三、", "", "四、", "八、", "九、", ""]


def test_numbering_interrupted_list(new_doc):
    """Plain paragraphs between the items, and items in table cells, stay one list."""
    name = new_doc("a1", "a2", "插話", "a3", "a4", "插話", "a5", "a6", "尾")
    num = lambda **k: word_refs.word_numbering(doc_name=name, **k)  # noqa: E731
    num(action="apply", style="numbered", paragraph_index=0, end_paragraph=7)
    num(action="remove", paragraph_index=2)
    num(action="remove", paragraph_index=5)
    assert numbers(name) == ["1.", "2.", "", "3.", "4.", "", "5.", "6.", ""]
    num(action="restart_at", paragraph_index=3)
    assert numbers(name) == ["1.", "2.", "", "1.", "2.", "", "3.", "4.", ""]
    num(action="continue_previous", paragraph_index=3)
    assert numbers(name) == ["1.", "2.", "", "3.", "4.", "", "5.", "6.", ""]
    assert len(num()["lists"]) == 1

    word.word_write_table(data=[["甲", "乙"], ["丙", "丁"]], doc_name=name)
    first = texts(name).index("甲")
    num(action="apply", style="numbered", paragraph_index=first, end_paragraph=first + 4)
    num(action="continue_previous", paragraph_index=first)
    assert [n for n in numbers(name)[first:] if n] == ["7.", "8.", "9.", "10."]
    num(action="restart_at", paragraph_index=first + 1, value=3)
    assert [n for n in numbers(name)[first:] if n] == ["7.", "3.", "4.", "5."]


def test_numbering_apply_and_remove(new_doc):
    name = new_doc("緒論", "背景", "範圍", "內文", "方法", "項目一", "項目二", "1. 手打標題")
    for at, builtin in ((0, -2), (1, -3), (2, -4), (4, -2), (7, -2)):
        style(name, at, builtin)
    num = lambda **k: word_refs.word_numbering(doc_name=name, **k)  # noqa: E731
    out = num(action="apply", style="headings")
    assert numbers(name) == ["1", "1.1", "1.1.1", "", "2", "", "", "3"]
    assert out["also_typed_by_hand"] == [7]
    # Linked to the styles: a new heading gets its number by itself.
    style(name, 3, -3)
    assert numbers(name)[3] == "1.2"
    listed = num()
    assert listed["issues"] == [] and [i["level"] for i in listed["lists"][0]["items"]] == [1, 2, 3, 2, 1, 1]

    num(action="apply", style="bulleted", paragraph_index=5, end_paragraph=6)
    assert [li["type"] for li in num()["lists"]] == ["number", "bullet"]
    assert on(name, lambda d: d.Paragraphs(6).Range.ListFormat.ListType) == 2
    num(action="apply", style="numbered", number_format="(1)", paragraph_index=5, end_paragraph=6)
    assert numbers(name)[5:7] == ["(1)", "(2)"]
    assert num(action="remove", paragraph_index=5, end_paragraph=6)["changed"] == 2
    assert numbers(name)[5:7] == ["", ""]
    num(action="remove", style="headings")
    assert not any(numbers(name))

    word.word_write_table(data=[["甲", "乙"], ["丙", "丁"]], doc_name=name)
    first = texts(name).index("甲")
    num(action="apply", style="numbered", paragraph_index=first, end_paragraph=first + 4)
    assert [n for n in numbers(name)[first:] if n] == ["1.", "2.", "3.", "4."]

    with pytest.raises(ValueError, match="not automatically numbered"):
        num(action="restart_at", paragraph_index=3)
    with pytest.raises(ValueError, match="number_format is a sample"):
        num(action="apply", style="numbered", number_format="*", paragraph_index=3)
    with pytest.raises(ValueError, match="style is required"):
        num(action="apply", paragraph_index=3)
    with pytest.raises(ValueError, match="out of range"):
        num(action="apply", style="numbered", paragraph_index=300)


# --- checking and updating ---


def _issues(name: str) -> list[tuple[str, int | None]]:
    return [(i["issue"], i.get("paragraph_index")) for i in word_refs.word_check_document(doc_name=name)["issues"]]


def test_check_document(new_doc):
    name = new_doc(
        "圖片甲", "圖片乙", "見[1]，另見圖 2 與圖 9，代表 1 個地圖一張。", "錯誤! 找不到參照來源。", "結尾"
    )
    for at, text in ((0, "甲"), (2, "乙")):
        word_refs.word_captions(action="add", label="圖", text=text, paragraph_index=at, doc_name=name)
    body = 4
    assert texts(name)[body].startswith("見[1]")
    word_refs.word_cross_reference(
        action="insert", target_type="caption", label="圖", target=1, placeholder="[1]", doc_name=name
    )
    before = on(name, lambda d: (d.Content.Text, d.Fields.Count))
    found = word_refs.word_check_document(doc_name=name)
    assert _issues(name) == [
        ("broken reference", 5), ("typed reference", body), ("reference without caption", body), ("caption not referenced", 3),
    ]
    assert [i["text"] for i in found["issues"][1:3]] == ["圖 2", "圖 9"]
    assert found["issues"][3]["detail"] == "only mentioned as typed text"
    assert on(name, lambda d: (d.Content.Text, d.Fields.Count)) == before  # nothing changed

    # The referenced caption goes away: numbers are outdated and the reference has no target.
    on(name, lambda d: d.Paragraphs(2).Range.Delete())
    kinds = _issues(name)
    assert ("broken reference", body - 1) in kinds and ("stale field", 2) in kinds
    out = word_refs.word_update_fields(doc_name=name)
    assert out["broken_count"] == 1 and out["updated"]["body"] == 2
    kinds = _issues(name)
    assert ("broken reference", body - 1) in kinds and not any(k == "stale field" for k, _ in kinds)
    assert word_refs.word_check_document(max_results=1, doc_name=name)["truncated"] is True


def test_check_toc_and_numbering_gap(new_doc):
    name = new_doc("第一章", "內文", "第二章", "甲", "乙", "丙")
    style(name, 0, -2)
    style(name, 2, -2)
    word.word_update_toc(action="insert", after_paragraph=1, doc_name=name)
    assert _issues(name) == []
    at = texts(name).index("甲")
    word_refs.word_numbering(action="apply", style="numbered", paragraph_index=at, end_paragraph=at + 2, doc_name=name)
    word_refs.word_numbering(action="restart_at", paragraph_index=at + 2, value=5, doc_name=name)
    style(name, texts(name).index("乙"), -2)
    kinds = [k for k, _ in _issues(name)]
    assert "stale field" in kinds and "numbering gap" in kinds
    word_refs.word_update_fields(doc_name=name)
    assert "stale field" not in [k for k, _ in _issues(name)]


def test_update_fields_everywhere(new_doc):
    name = new_doc("內文甲")

    def add(d):
        d.Variables.Add("ver", "一版")
        d.Fields.Add(d.Range(0, 0), -1, "DOCVARIABLE ver", False)
        d.Footnotes.Add(d.Range(d.Content.End - 1, d.Content.End - 1)).Range.Text = "註"
        section = d.Sections(1)
        for rng in (d.Footnotes(1).Range, section.Headers(1).Range, section.Footers(1).Range):
            rng.Collapse(1)
            d.Fields.Add(rng, -1, "DOCVARIABLE ver", False)
        d.Fields.Add(d.Range(0, 0), -1, "SEQ x", False)
        d.Variables("ver").Value = "二版"

    on(name, add)
    out = word_refs.word_update_fields(doc_name=name)
    assert out["updated"] == {"body": 2, "footnotes": 1, "header": 1, "footer": 1} and out["broken_count"] == 0
    shown = on(
        name,
        lambda d: [d.Fields(2).Result.Text, d.Footnotes(1).Range.Fields(1).Result.Text]
        + [r.Fields(1).Result.Text for r in (d.Sections(1).Headers(1).Range, d.Sections(1).Footers(1).Range)],
    )
    assert shown == ["二版"] * 4


def test_schemas_match_functions():
    for module in (word_review, word_refs):
        names = {s["function"]["name"] for s in module.SCHEMAS}
        assert names == set(module.HANDLERS) and module.READ_ONLY <= names
        for schema in module.SCHEMAS:
            sync = getattr(module, f"_{schema['function']['name']}_sync")
            wanted = sync.__code__.co_varnames[: sync.__code__.co_argcount]
            assert set(schema["function"]["parameters"]["properties"]) == set(wanted)


def test_revisions_nested_and_moved(new_doc):
    """A deletion inside somebody else's insertion, and the two halves of a move."""
    who = 'w:author="{}" w:date="2026-01-02T03:04:00Z"'.format
    run = "<w:r><w:t>{}</w:t></w:r>".format
    nested = (
        f'<w:p>{run("頭")}<w:ins w:id="1" {who("王")}>{run("甲")}</w:ins>'
        f'<w:ins w:id="2" {who("王")}><w:del w:id="3" {who("Amy")}><w:r><w:delText>乙</w:delText></w:r></w:del></w:ins>'
        f'<w:ins w:id="4" {who("王")}>{run("丙")}</w:ins></w:p>'
    )
    name = new_doc()
    word.word_insert_ooxml(ooxml=nested, doc_name=name)
    assert word_review.word_revisions(action="reject", author="Amy", doc_name=name)["remaining"] == 1
    assert texts(name)[0] == "頭甲乙丙"
    assert word_review.word_revisions(action="reject", indices=[1], doc_name=name)["remaining"] == 0
    assert texts(name)[0] == "頭"

    moved = (
        f'<w:p><w:moveFromRangeStart w:id="70" w:name="m1" {who("A")}/><w:moveFrom w:id="71" {who("A")}>{run("搬移句")}'
        f'</w:moveFrom><w:moveFromRangeEnd w:id="70"/>{run("原處")}</w:p>'
        f'<w:p>{run("新處")}<w:moveToRangeStart w:id="72" w:name="m1" {who("A")}/><w:moveTo w:id="73" {who("A")}>'
        f'{run("搬移句")}</w:moveTo><w:moveToRangeEnd w:id="72"/></w:p>'
    )
    name = new_doc()
    word.word_insert_ooxml(ooxml=moved, doc_name=name)
    out = word_review.word_revisions(action="accept", indices=[1, 2], doc_name=name)
    assert out["remaining"] == 0 and out["resolved_with_another_change"] == [1]
    assert [t for t in texts(name) if t] == ["原處", "新處搬移句"]


def test_chapter_captions_with_field_codes_shown(new_doc):
    """圖 1-1: the chapter belongs to the number, and displayed field codes do not confuse the tools."""
    name = new_doc("第一章", "圖 ", "見X")
    style(name, 0, -2)
    word_refs.word_numbering(action="apply", style="headings", doc_name=name)

    def add(d):
        at = d.Paragraphs(2).Range.Start + 2
        d.Fields.Add(d.Range(at, at), -1, r"SEQ 圖 \* ARABIC \s 1", False)
        d.Range(at, at).InsertBefore("-")
        d.Fields.Add(d.Range(at, at), -1, r"STYLEREF 1 \s", False)
        d.ActiveWindow.View.ShowFieldCodes = True

    on(name, add)
    assert word_refs.word_captions(doc_name=name)["captions"][0]["number"] == "1-1"
    out = word_refs.word_cross_reference(
        action="insert", target_type="caption", label="圖", target=1, show="number", placeholder="X", doc_name=name
    )
    assert out["result"] == "1-1"
    assert word_refs.word_check_document(doc_name=name)["issues"] == []
    on(name, lambda d: setattr(d.ActiveWindow.View, "ShowFieldCodes", False))
    assert texts(name) == ["第一章", "圖 1-1", "見1-1"]


def test_table_before_a_heading_is_plain_text(new_doc):
    name = new_doc("前言", "第二章", "內文")
    style(name, 1, -2)
    word.word_write_table(data=[["尾"]], doc_name=name)
    made = word.word_write_table(data=[["a", "b"]], after_paragraph=0, doc_name=name)
    assert made["table_index"] == 0  # it is the first of the two
    levels = on(name, lambda d: [int(p.OutlineLevel) for p in d.Tables(1).Range.Paragraphs])
    assert set(levels) == {10} and on(name, lambda d: int(d.Tables(1).Range.Next(4, 1).Paragraphs(1).OutlineLevel)) == 1


# --- Selected text and templates ---


def select(name: str, start: int, end: int) -> None:
    on(name, lambda d: d.ActiveWindow.Selection.SetRange(start, end))


def test_selection_is_read_per_paragraph(new_doc):
    name = new_doc("第一段文字", "第二段文字", "第三段")
    select(name, 3, 3)
    assert selection.read("word", name) == []  # a cursor is not a selection
    assert word.word_get_info(name)["selection"]["has_selection"] is False
    select(name, 2, 9)
    assert selection.read("word", name) == [
        {"place": "第 1 段（p0）", "text": "段文字"}, {"place": "第 2 段（p1）", "text": "第二段"},
    ]
    many = new_doc(*["很長的段落"] * 30)
    on(many, lambda d: d.Content.Select())
    assert selection.read("word", many) == [{"first": 0, "last": 29}]


def test_replacing_keeps_formatting_and_the_rest(new_doc):
    long = "這是一段超過二百五十五個字的文字，" * 20
    name = new_doc("開頭粗體，中間要改的字，結尾斜體", long + "結束")
    on(name, lambda d: setattr(d.Range(2, 4).Font, "Bold", True))
    on(name, lambda d: setattr(d.Range(14, 16).Font, "Italic", True))
    out = selection.word_replace_text(0, "粗體，中間要改的字，結尾", "粗體，中間已經改好的內容，結尾", doc_name=name)
    assert out["text"] == "開頭粗體，中間已經改好的內容，結尾斜體"
    assert on(name, lambda d: (d.Range(2, 4).Font.Bold, d.Range(17, 19).Font.Italic, d.Range(8, 12).Font.Bold)) == (-1, -1, 0)
    assert selection.word_replace_text(1, long, "短", doc_name=name)["text"] == "短結束"
    on(name, lambda d: d.Undo(1))
    assert on(name, lambda d: len(d.Paragraphs(2).Range.Text)) == len(long) + 3


def test_replacing_never_drops_a_footnote_or_breaks_a_field(new_doc):
    name = new_doc("有註腳的句子在這裡", "見第頁的說明")
    on(name, lambda d: d.Footnotes.Add(d.Range(3, 3), Text="註") and None)
    with pytest.raises(ValueError, match="footnote"):
        selection.word_replace_text(0, "有註腳的句子", "完全改寫", doc_name=name)
    assert selection.word_replace_text(0, "句子在這裡", "句子在此", doc_name=name)["text"] == "有註腳的句子在此"
    on(name, lambda d: d.Fields.Add(d.Range(d.Paragraphs(2).Range.Start + 2, d.Paragraphs(2).Range.Start + 2), -1, "PAGE") and None)
    with pytest.raises(ValueError, match="fields"):
        selection.word_replace_text(1, "的說明", "的解釋", doc_name=name)
    assert on(name, lambda d: (d.Footnotes.Count, d.Fields.Count)) == (1, 1)


@pytest.fixture
def school(tmp_path, monkeypatch):
    """A template with its own fonts, margins, theme, logo and footer, as .dotx and .docx."""
    monkeypatch.setattr(config, "TEMPLATES_DIR", tmp_path)
    logo = tmp_path / "logo.png"
    Image.new("RGB", (30, 30), (200, 0, 0)).save(logo)

    def make():
        app, _ = get_or_launch_app("Word.Application")
        d = app.Documents.Add()
        for style, size in ((-1, 13), (-2, 20)):
            d.Styles(style).Font.NameFarEast = "標楷體"
            d.Styles(style).Font.Size = size
        d.Styles(-1).ParagraphFormat.FirstLineIndent = 26
        d.PageSetup.LeftMargin = 100
        d.DocumentTheme.ThemeFontScheme.MajorFont(1).Name = "Georgia"
        header = d.Sections(1).Headers(1)
        header.Range.Text = "學校頁首"
        header.Shapes.AddPicture(str(logo), False, True, 10, 10, 30, 30)
        d.Sections(1).Footers(1).Range.Text = "學校頁尾"
        d.Content.Text = "範本說明"
        d.SaveAs2(str(tmp_path / "學校.dotx"), 14)
        d.SaveAs2(str(tmp_path / "學校.docx"), 12)
        d.Close(False)

    run_com(make)
    return tmp_path


@pytest.mark.parametrize("file", ["學校.dotx", "學校.docx"])
def test_apply_template(new_doc, school, file, monkeypatch):
    opened = []
    copy = templates._copy_headers
    monkeypatch.setattr(templates, "_copy_headers", lambda doc, tpl: (opened.append((tpl.ReadOnly, tpl.Windows(1).Visible)), copy(doc, tpl)))
    name = new_doc("標題", "內文一", "內文二")

    def prepare(d):
        d.Paragraphs(1).Style = d.Styles(-2)
        r = d.Paragraphs(3).Range
        r.Font.NameFarEast, r.Font.Size = "微軟正黑體", 9
        r.Words(1).Font.Bold = True
        d.Paragraphs(3).Alignment = 1
        d.Sections(1).Headers(1).Range.Text = "舊頁首"

    on(name, prepare)
    look = lambda: on(name, lambda d: [(p.Range.Font.NameFarEast, p.Range.Font.Size) for p in d.Paragraphs])  # noqa: E731
    out = templates.word_apply_template(file, doc_name=name)
    assert look() == [("標楷體", 20), ("標楷體", 13), ("微軟正黑體", 9)] and "1 paragraphs" in out["note"]
    assert on(name, lambda d: (round(d.PageSetup.LeftMargin), d.DocumentTheme.ThemeFontScheme.MajorFont(1).Name)) == (100, "Georgia")
    assert on(name, lambda d: d.Sections(1).Headers(1).Range.Text) == "舊頁首\r"

    out = templates.word_apply_template(file, header_footer=True, clear_manual_format=True, doc_name=name)
    assert look() == [("標楷體", 20), ("標楷體", 13), ("標楷體", 13)] and "note" not in out
    assert on(name, lambda d: (d.Paragraphs(3).Range.Words(1).Font.Bold, d.Paragraphs(3).Alignment)) == (-1, 1)
    assert on(name, lambda d: d.Content.Text) == "標題\r內文一\r內文二\r"
    parts = on(name, lambda d: (d.Sections(1).Headers(1).Range.Text, d.Sections(1).Footers(1).Range.Text, d.Sections(1).Headers(1).Shapes.Count))
    assert parts == ("學校頁首\r", "學校頁尾\r", 1)
    templates.word_apply_template(file, header_footer=True, doc_name=name)  # twice must not double the logo
    assert on(name, lambda d: d.Sections(1).Headers(1).Shapes.Count) == 1
    assert opened == [(True, False)] * 2  # never editable or on screen


def test_landscape_pages_stay_landscape(new_doc, school):
    name = new_doc("直向", "橫向")

    def split(d):
        d.Range(3, 3).InsertBreak(2)
        d.Sections(2).PageSetup.Orientation = 1

    on(name, split)
    assert templates.word_apply_template("學校", doc_name=name)["page_setup"] == {"sections_changed": 1, "kept_other_orientation": [1]}
    assert on(name, lambda d: d.Sections(2).PageSetup.PageWidth > d.Sections(2).PageSetup.PageHeight)


def test_new_document_from_template(new_doc, school):
    before = (school / "學校.dotx").read_bytes()
    out = tool_registry.execute_tool("word_open_or_new", {"template": "學校"})
    assert not out["is_error"], out["text"]
    name = json.loads(out["text"])["name"]
    new_doc.names.append(name)
    assert on(name, lambda d: (d.Path, d.Content.Text)) == ("", "範本說明\r")
    assert (school / "學校.dotx").read_bytes() == before


def test_headings_for_mentions(new_doc):
    name = new_doc("第一章", "內文", "方法")
    for i in (1, 3):
        on(name, lambda d, i=i: setattr(d.Paragraphs(i), "Style", d.Styles(-2)))
    assert [p["insert"] for p in places.listing("word", name)] == ["@標題「第一章」", "@標題「方法」"]


def test_new_file_twice_gives_one_blank_document(new_doc):
    first = word.word_open_or_new()["name"]
    new_doc.names.append(first)
    assert word.word_open_or_new()["name"] == first
    on(first, lambda d: setattr(d.Content, "Text", "寫了內容"))
    second = word.word_open_or_new()["name"]
    new_doc.names.append(second)
    assert second != first
