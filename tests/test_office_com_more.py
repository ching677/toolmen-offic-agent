"""Live tests of effects, print setup, visual formats, compare, forms, mail merge and equations, on files they create themselves."""

from __future__ import annotations

import datetime as dt

import docx
import openpyxl
import pymupdf
import pytest

from src import permissions
from src.office.word_math import linear

from tests.office_live import _excel, _ppt, _word, call, excel, fails, folder, ppt, word  # noqa: F401

pytest.importorskip("win32com.client")

# --- PowerPoint -----------------------------------------------------------------


def test_effects(ppt):  # noqa: F811
    name = ppt.new("一", "二")
    ppt(lambda p: setattr(p.Slides(1).Shapes.AddTextbox(1, 50, 200, 300, 100).TextFrame.TextRange, "Text", "甲\r乙\r丙"), name)
    out = call("ppt_effects", action="transition", effect="push_left", duration=0.5, advance_after=3, pres_name=name)
    assert [(s["transition"], s["duration"], s["advance_after"]) for s in out["slides"]] == [("push_left", 0.5, 3)] * 2
    out = call("ppt_effects", action="transition", slide_indices=[1], effect="none", advance_after=-1, pres_name=name)
    assert out["slides"] == [{"slide_index": 1, "transition": "none", "animations": []}]

    out = call("ppt_effects", action="animate", slide_indices=[0], shapes=[1], effect="fade", by_paragraph=True, duration=0.3, pres_name=name)
    made = out["slides"][0]["animations"]
    assert [a["paragraph"] for a in made] == [0, 1, 2] and {a["effect"] for a in made} == {"fade"} and {a["duration"] for a in made} == {0.3}
    out = call("ppt_effects", action="animate", slide_indices=[0], shapes=[0], effect="wipe", direction="left", start="after_previous", exit=True, pres_name=name)
    last = out["slides"][0]["animations"][-1]
    assert (last["effect"], last["start"], last["exit"], last["shape_index"]) == ("wipe", "after_previous", True, 0)
    out = call("ppt_effects", action="remove", slide_indices=[0], shapes=[1], pres_name=name)
    assert [a["shape_index"] for a in out["slides"][0]["animations"]] == [0]
    assert "one slide" in fails("ppt_effects", action="animate", shapes=[0], pres_name=name)
    assert "direction works" in fails("ppt_effects", action="animate", slide_indices=[0], shapes=[0], direction="up", pres_name=name)


# --- Excel --------------------------------------------------------------------------


def test_visual_formats(excel):  # noqa: F811
    name = excel.new()
    excel(lambda b: setattr(b.Worksheets(1).Range("A1:D3"), "Formula", ((1, 5, 3, 4), (2, 2, 9, 1), (3, 8, 2, 7))), name)
    do = lambda **a: call("excel_visual_format", sheet=0, workbook_name=name, **a)  # noqa: E731
    assert do(action="color_scale", range_addr="A1:A3")["formats"] == [{"kind": "color_scale", "range": "A1:A3"}]
    do(action="color_scale", range_addr="B1:B3", colors=["#FFFFFF", "#2563EB"])
    do(action="data_bar", range_addr="C1:C3", colors=["#2563EB"])
    do(action="icon_set", range_addr="D1:D3", icons="traffic_lights", reverse=True)
    call("excel_manage_cells", sheet=0, range_addr="D1:D3", action="conditional_format", operator="gt", formula1=5, bold=True, workbook_name=name)
    out = do(action="sparkline", range_addr="F1:F3", data_range="A1:D3", sparkline="column")
    assert out["sparklines"][0]["kind"] == "column"
    listed = do()
    assert sorted(f["kind"] for f in listed["formats"]) == ["color_scale", "color_scale", "data_bar", "icon_set"] and len(listed["sparklines"]) == 1
    assert excel(lambda b: b.Worksheets(1).Range("B1").FormatConditions(1).ColorScaleCriteria(2).FormatColor.Color, name) == 0xEB6325
    for action, extra, want in (("sparkline", {"range_addr": "F1:F2", "data_range": "A1:D3"}, "each cell draws"),
                                ("sparkline", {"range_addr": "A1", "data_range": "B1:D1"}, "not empty"),
                                ("color_scale", {"range_addr": "A1", "colors": ["#fff"]}, "2 or 3")):
        assert want in fails("excel_visual_format", action=action, sheet=0, workbook_name=name, **extra)
    left = do(action="clear", range_addr="A1:F3")
    assert left["formats"] == [] and left["sparklines"] == []
    assert excel(lambda b: b.Worksheets(1).Range("D1:D3").FormatConditions.Count, name) == 1  # the ordinary rule stays


def test_page_setup(excel, folder):  # noqa: F811
    name = excel.new()
    excel(lambda b: setattr(b.Worksheets(1).Range("A1:P120"), "Value", "資料"), name)
    excel(lambda b: setattr(b.Worksheets(1).Range("A1"), "Value", "標題列"), name)
    do = lambda **a: call("excel_page_setup", sheet=0, workbook_name=name, **a)  # noqa: E731
    before = do()["pages"]
    out = do(action="set", print_area="A1:P120", title_rows="1:1", orientation="landscape", paper="A4", fit_wide=1,
             margins_cm={"left": 1, "right": 1}, center_horizontally=True, header="A&B", footer="第 {page} 頁，共 {pages} 頁")
    assert out["pages"] < before and (out["fit_wide"], out["fit_tall"]) == (1, 0)
    assert (out["print_area"], out["title_rows"], out["orientation"], out["paper"]) == ("A1:P120", "1:1", "landscape", "A4")
    assert out["margins_cm"]["left"] == 1 and out["header"] == "A&&B" and out["footer"] == "第 &P 頁，共 &N 頁"
    pdf = pymupdf.open(call("excel_save", action="export_pdf", path=str(folder / "p.pdf"), workbook_name=name)["path"])
    texts = [p.get_text() for p in pdf]
    assert len(texts) == out["pages"] and all("標題列" in t and "A&B" in t for t in texts) and f"第 2 頁，共 {len(texts)} 頁" in texts[1]
    out = do(action="set", print_area="", title_rows="", scale=100)
    assert out["print_area"] == out["title_rows"] == "" and out["scale"] == 100
    assert "either scale" in fails("excel_page_setup", action="set", sheet=0, scale=50, fit_wide=1, workbook_name=name)


# --- Word -----------------------------------------------------------------------------


def test_compare(word, folder):  # noqa: F811
    old = folder / "舊版.docx"
    d = docx.Document()
    for text in ("第一段", "這段會改", "最後"):
        d.add_paragraph(text)
    d.save(old)
    name = word.new("第一段", "這段已經改了", "最後", "多一段")
    out = call("word_compare", original=str(old), doc_name=name)
    word.names.append(out["name"])
    assert out["inserted"] and out["deleted"] and out["differences"] >= 3
    shown = word(lambda app: [str(w.Caption) for w in app.Windows])  # the comparison itself reports no windows
    assert out["name"] in shown and "舊版.docx" not in word(lambda app: [str(d.Name) for d in app.Documents])
    old.rename(folder / "可以改名.docx").rename(old)  # the older version was closed again
    assert word(lambda d: d.Revisions.Count, name) == 0 and docx.Document(old).paragraphs[1].text == "這段會改"
    assert call("word_revisions", doc_name=out["name"])["total"] == out["differences"]
    assert "same document" in fails("word_compare", original=name, doc_name=name)
    card = permissions.approval("word_compare", {"original": "舊版.docx"}, "word", {}, ask=False)
    assert card["title"] == "比較兩份文件" and card["key"] == "open"


def test_form_fields(word):  # noqa: F811
    name = word.new("姓名：", "部門：", "同意：", "日期：", "舊欄位：")

    def build(doc):
        def at(i):
            end = doc.Paragraphs(i).Range.End - 1
            return doc.Range(end, end)
        for i, kind, title in ((1, 1, "姓名"), (2, 4, "部門"), (3, 8, "同意"), (4, 6, "日期")):
            cc = doc.ContentControls.Add(kind, at(i))
            cc.Title = title
            if kind == 4:
                for option in ("業務", "研發"):
                    cc.DropdownListEntries.Add(option, option)
        doc.FormFields.Add(at(5), 70).Name = "old1"

    word(build, name)
    listed = call("word_form_fields", doc_name=name)["fields"]
    assert [(f["kind"], f["title"]) for f in listed] == [("text", "姓名"), ("dropdown", "部門"), ("checkbox", "同意"), ("date", "日期"), ("text", "old1")]
    assert listed[0]["value"] == "" and listed[0]["hint"] and "研發" in listed[1]["options"]
    values = [{"title": "姓名", "value": "王小明"}, {"title": "部門", "value": "研發"}, {"index": 2, "value": "是"},
              {"title": "日期", "value": "2026/12/23"}, {"title": "old1", "value": "舊的"}]
    out = call("word_form_fields", action="fill", values=values, doc_name=name)
    assert [f["value"] for f in out["fields"]] == ["王小明", "研發", True, "2026/12/23", "舊的"]
    bad = [{"title": "姓名", "value": "改掉"}, {"title": "部門", "value": "沒有這個"}]
    assert "not a choice" in fails("word_form_fields", action="fill", values=bad, doc_name=name)
    assert "Titles:" in fails("word_form_fields", action="fill", values=[{"title": "x", "value": 1}], doc_name=name)
    assert call("word_form_fields", doc_name=name)["fields"][0]["value"] == "王小明"  # nothing was half done


def test_mail_merge(word, folder):  # noqa: F811
    book = openpyxl.Workbook()
    ws = book.active
    ws.append(["姓名", "分數", "通過率", "備註"])
    for row in (["王小明", 1234.5, 0.875, "很好^t\n第二行"], ["陳/美", 90, 1, None], ["王小明", 70, 0.5, "x" * 300]):
        ws.append(row)
    for r in (2, 3, 4):
        ws[f"B{r}"].number_format, ws[f"C{r}"].number_format = "#,##0.0", "0%"
    book.save(folder / "名單.xlsx")
    name = word.new("{{姓名}} 您好，{{ 姓名 }}", "分數 {{分數}}，{{通過率}}", "{{備註}}")
    word(lambda d: setattr(d.Sections(1).Headers(1).Range, "Text", "給 {{姓名}}"), name)
    word(lambda d: setattr(d.Paragraphs(1).Range.Words(3).Font, "Bold", True), name)
    name = call("word_save", path=str(folder / "邀請函"), doc_name=name)["name"]
    word.names.append(name)
    before = word(lambda d: d.Content.Text, name)

    seen = call("word_mail_merge", data="名單.xlsx", doc_name=name)
    assert sorted(seen["fields"]) == ["備註", "分數", "姓名", "通過率"] and seen["row_count"] == 3 and not seen["fields_without_column"]
    assert seen["empty_values"] == [{"row": 1, "field": "備註"}] and seen["first_rows"][0]["分數"] == "1,234.5"
    out = call("word_mail_merge", data="名單.xlsx", action="run", file_name="{{姓名}}_邀請", doc_name=name)
    assert out["files"] == ["王小明_邀請.docx", "陳_美_邀請.docx", "王小明_邀請_2.docx"] and out["folder"].endswith("邀請函_合併")
    from pathlib import Path

    first = docx.Document(Path(out["folder"]) / out["files"][0])
    assert [p.text for p in first.paragraphs] == ["王小明 您好，王小明", "分數 1,234.5，88%", "很好^t\n第二行"]
    assert first.sections[0].header.paragraphs[0].text == "給 王小明"
    assert docx.Document(Path(out["folder"]) / out["files"][2]).paragraphs[2].text == "x" * 300
    one = call("word_mail_merge", data="名單.xlsx", action="run", output="one_pdf", rows=[1, 0], doc_name=name)
    assert one["pages"] == 2 and one["folder"].endswith("邀請函_合併_2")
    assert "陳/美" in pymupdf.open(Path(one["folder"]) / one["files"][0])[0].get_text()
    assert word(lambda d: d.Content.Text, name) == before and word(lambda d: bool(d.Saved), name)
    word(lambda d: d.Content.InsertAfter("{{電話}}"), name)
    assert "No column for: 電話" in fails("word_mail_merge", data="名單.xlsx", action="run", doc_name=name)


EQUATIONS = [
    r"E = mc^2", r"x=\frac{-b\pm\sqrt{b^2-4ac}}{2a}", r"\sum_{i=1}^{n} x_i^2 + \int_0^1 f(x)\,dx",
    r"\text{Attention}(Q,K,V)=\text{softmax}\left(\frac{QK^T}{\sqrt{d_k}}\right)V", r"\lim_{x\to 0}\frac{\sin x}{x}=1",
    r"A=\begin{pmatrix}1&2\\3&4\end{pmatrix}", r"\hat{y}=\mathbf{W}x+b,\ x\in\mathbb{R}^{n\times d}",
    r"f(x)=\begin{cases}x&x>0\\0&x\le 0\end{cases}", r"\sqrt[3]{x}+\vec{v}\cdot\bar{u}", r"\mathcal{L}=-\sum_{c} y_c\log p_c",
]


def test_equations(word):  # noqa: F811
    name = word.new("前文", "其中 [式1] 是能量", "後文")
    call("word_equation", action="add", equation="$E=mc^2$", paragraph_index=1, placeholder="[式1]", doc_name=name)
    assert word(lambda d: (d.Paragraphs.Count, d.Paragraphs(2).Range.Text.startswith("其中 "), d.Paragraphs(2).Range.Text.strip().endswith("是能量")), name) == (3, True, True)
    for text in reversed(EQUATIONS):
        call("word_equation", action="add", equation=text, after_paragraph=1, doc_name=name)
    out = call("word_equation", doc_name=name)
    assert out["total"] == len(EQUATIONS) + 1 and [e["paragraph_index"] for e in out["equations"]] == list(range(1, len(EQUATIONS) + 2))
    xml = word(lambda d: d.Content.WordOpenXML, name)
    for tag in ("m:f>", "m:rad>", "m:nary>", "m:limLow>", "m:m>", "m:acc>", "m:d>", "m:sSup>", "m:sSubSup>"):
        assert tag in xml, tag
    assert "\\" not in "".join(e["text"] for e in out["equations"])
    assert call("word_equation", action="delete", index=0, doc_name=name)["total"] == len(EQUATIONS)
    last = word(lambda d: d.Paragraphs.Count, name) - 1
    out = call("word_equation", action="add", equation=r"\mathbf{W}x", after_paragraph=last, doc_name=name)  # at the very end
    assert out["added"]["paragraph_index"] == last + 1 and "bold" in out["note"]
    assert "not supported" in fails("word_equation", action="add", equation=r"\foo{x}", after_paragraph=0, doc_name=name)
    assert "never closed" in fails("word_equation", action="add", equation=r"\frac{a}{b", after_paragraph=0, doc_name=name)


@pytest.mark.parametrize("value, fmt, want", [
    (0.875, "0%", "88%"), (2.5, "0", "3"), (1234.5, "#,##0.00", "1,234.50"), (0.1 + 0.2, "General", "0.3"), (90, "General", "90"),
    (1e6, "#,##0", "1,000,000"), (None, "General", ""), (dt.datetime(2026, 1, 5), "yyyy/m/d", "2026/01/05"), ("  文字 ", "@", "文字"),
])
def test_values_look_like_in_excel(value, fmt, want):
    from types import SimpleNamespace

    from src.office.word_forms import _shown

    assert _shown(SimpleNamespace(value=value, number_format=fmt)) == want


def test_linear_format():
    assert linear("a+b") == "a+b" and linear(r"\alpha_{12}") == "α_(12)" and linear("x^2y") == "x^2 y"
    assert linear(r"\sum_{i}^n \frac{a}{b}") == "∑_(i)^(n)▒〖(a)/(b)〗" and linear(r"\sin x") == "sin\u2061x"
