from __future__ import annotations

from pathlib import Path

import pytest
from PIL import Image

from src.com_worker import run_com
from src.config import UPLOADS_DIR
from src.office import excel, powerpoint, word
from src.office.common import get_or_launch_app

_PNG_MAGIC = b"\x89PNG\r\n\x1a\n"


def _assert_valid_png(path_str: str) -> None:
    p = Path(path_str)
    assert p.exists() and p.stat().st_size > 100
    assert p.read_bytes()[:8] == _PNG_MAGIC


def test_word_com_live_smoke():
    created_paths: list[str] = []

    def _open():
        app, launched = get_or_launch_app("Word.Application")
        doc = app.Documents.Add()
        return app, doc, launched, doc.Name

    app_ref, doc_ref, launched, doc_name = run_com(_open)
    try:
        # 1. Style update with CJK + Latin font separation
        st = word.word_manage_styles(
            action="update",
            style_name="Normal",
            font_zh="標楷體",
            font_en="Times New Roman",
            font_size=12,
            doc_name=doc_name,
        )
        assert st["style"]["font_zh"] == "標楷體"
        assert st["style"]["font_en"] == "Times New Roman"

        # 2. Centered title followed by default-alignment body paragraph (must NOT inherit center!)
        word.word_write_paragraphs(
            operations=[
                {
                    "op": "append",
                    "text": "測試標題 Title",
                    "alignment": "center",
                    "font_zh": "標楷體",
                    "font_en": "Times New Roman",
                    "font_size": 16,
                    "bold": True,
                },
                {
                    "op": "append",
                    "text": "這是一段內文，若Energy過管理測試。",
                    "font_zh": "標楷體",
                    "font_en": "Times New Roman",
                    "font_size": 12,
                },
            ],
            doc_name=doc_name,
        )
        paras = word.word_get_document_text(doc_name=doc_name)["paragraphs"]
        assert len(paras) >= 2
        assert paras[0]["alignment"] == "center"
        assert paras[1]["alignment"] == "left"
        assert paras[1]["font_zh"] == "標楷體"
        assert paras[1]["font_en"] == "Times New Roman"

        # 3. Search and replace typo fix
        sr = word.word_search_replace(find_text="若Energy過", replace_text="若能藉由", doc_name=doc_name)
        assert sr["found_and_replaced"] is True
        after = word.word_get_document_text(doc_name=doc_name)["paragraphs"]
        assert "若能藉由" in after[1]["text"]

        # 4. Insert table + merge cells + verify structure handles merged cells safely
        tbl = word.word_write_table(
            action="insert",
            data=[["項目", "數值", "備註"], ["產量", "120", "正常"], ["庫存", "50", "安全"]],
            font_zh="標楷體",
            font_en="Times New Roman",
            doc_name=doc_name,
        )
        assert tbl["rows"] == 3 and tbl["cols"] == 3
        merged = word.word_table_merge(table_index=0, start_row=0, start_col=1, end_row=0, end_col=2, doc_name=doc_name)
        assert merged["merged"] is True
        struct = word.word_get_document_structure(doc_name=doc_name)
        assert len(struct["tables"]) == 1

        # 5. Inline run formatting, page setup, header/footer + page number, insert image, TOC
        fr = word.word_format_runs(
            paragraph_index=1,
            targets=[{"substring": "若能藉由", "bold": True, "color": "#CC0000", "highlight_color": "yellow"}],
            doc_name=doc_name,
        )
        assert fr["spans_formatted"] >= 1

        ps = word.word_page_setup(orientation="portrait", paper_size="A4", margin_top_cm=2.0, margin_left_cm=2.0, doc_name=doc_name)
        assert ps["sections"][0]["orientation"] == "portrait"

        hf = word.word_header_footer(
            action="set",
            header_text="測試頁首",
            footer_text="第",
            add_page_number=True,
            doc_name=doc_name,
        )
        assert "測試頁首" in hf["header"]
        hf_read = word.word_header_footer(action="read", doc_name=doc_name)
        assert "測試頁首" in hf_read["header"]

        UPLOADS_DIR.mkdir(parents=True, exist_ok=True)
        img_file = UPLOADS_DIR / "_live_test_img.png"
        Image.new("RGB", (80, 40), (37, 99, 235)).save(str(img_file))
        created_paths.append(str(img_file))
        ins_img = word.word_insert_image(image_path="uploads/_live_test_img.png", width_pt=80, caption="圖1 測試圖片", doc_name=doc_name)
        assert ins_img["inserted"] is True

        toc_ins = word.word_update_toc(action="insert", doc_name=doc_name)
        assert toc_ins["toc_count"] >= 1
        toc_upd = word.word_update_toc(action="update", doc_name=doc_name)
        assert toc_upd["updated_count"] >= 1

        # 6. Screenshot via ExportAsFixedFormat -> PNG
        shot = word.word_screenshot(pages="1", dpi=120, doc_name=doc_name)
        assert len(shot["images"]) == 1
        _assert_valid_png(shot["images"][0]["path"])
        created_paths.append(shot["images"][0]["path"])
    finally:
        def _cleanup():
            try:
                doc_ref.Close(False)
            except Exception:
                pass
            if launched:
                try:
                    app_ref.Quit()
                except Exception:
                    pass

        run_com(_cleanup)
        for p in created_paths:
            Path(p).unlink(missing_ok=True)


def test_powerpoint_com_live_smoke():
    created_paths: list[str] = []

    def _open():
        app, launched = get_or_launch_app("PowerPoint.Application")
        pres = app.Presentations.Add(-1)
        return app, pres, launched, pres.Name

    app_ref, pres_ref, launched, pres_name = run_com(_open)
    try:
        added = powerpoint.ppt_manage_slides(action="add", pres_name=pres_name)
        idx = added["slide_index"]
        powerpoint.ppt_add_element(
            slide_index=idx,
            element_type="textbox",
            left=60,
            top=60,
            width=400,
            height=80,
            text="簡報測試 Hello",
            font_zh="標楷體",
            font_en="Times New Roman",
            font_size=24,
            bold=True,
            alignment="left",
            pres_name=pres_name,
        )
        read = powerpoint.ppt_read_slide(slide_index=idx, pres_name=pres_name)
        assert any("簡報測試" in e.get("text", "") for e in read["elements"])
        tb = next(e for e in read["elements"] if "簡報測試" in e.get("text", ""))
        assert tb["font_zh"] == "標楷體"
        assert tb["font_en"] == "Times New Roman"

        verify = powerpoint.ppt_verify_slides(slide_indices=[idx], pres_name=pres_name)
        assert verify["checked_slides"] == 1

        # Multi-paragraph bulleted edit
        powerpoint.ppt_edit_slide_text(
            slide_index=idx,
            edits=[
                {
                    "shape_index": 0,
                    "paragraphs": [
                        {"text": "第一點項目", "bullet": True, "indent_level": 1, "font_zh": "標楷體", "font_size": 18, "bold": True},
                        {"text": "次階層補充", "bullet": True, "indent_level": 2, "font_zh": "標楷體", "font_size": 14},
                    ],
                }
            ],
            pres_name=pres_name,
        )

        # GroupShape recursive read + edit via shape_path
        def _make_group():
            sl = pres_ref.Slides(idx + 1)
            s1 = sl.Shapes.AddTextbox(1, 60, 200, 180, 50)
            s1.TextFrame.TextRange.Text = "群組內文字"
            s2 = sl.Shapes.AddShape(1, 260, 200, 100, 50)
            sl.Shapes.Range([s1.Name, s2.Name]).Group()

        run_com(_make_group)
        shapes = powerpoint.ppt_list_slide_shapes(slide_index=idx, pres_name=pres_name)["shapes"]
        child = next(s for s in shapes if "." in s["shape_path"] and s["has_text"])
        powerpoint.ppt_edit_slide_text(
            slide_index=idx,
            edits=[{"shape_path": child["shape_path"], "text": "群組文字已更新", "font_zh": "標楷體"}],
            pres_name=pres_name,
        )
        read_after = powerpoint.ppt_read_slide(slide_index=idx, pres_name=pres_name)
        assert any("群組文字已更新" in e.get("text", "") for e in read_after["elements"])

        # Chart with legend, data labels, and series color
        ch = powerpoint.ppt_edit_chart(
            slide_index=idx,
            action="add",
            chart_type="column",
            categories=["Q1", "Q2"],
            series=[{"name": "營收", "values": [10, 25]}],
            left=420,
            top=180,
            width=300,
            height=200,
            title="季報",
            has_legend=True,
            has_data_labels=True,
            series_colors=["#2563EB"],
            pres_name=pres_name,
        )
        assert ch["action"] == "add"

        shot = powerpoint.ppt_screenshot(slide_indices=[idx], width=800, height=450, pres_name=pres_name)
        assert len(shot["images"]) == 1
        _assert_valid_png(shot["images"][0]["path"])
        created_paths.append(shot["images"][0]["path"])
    finally:
        def _cleanup():
            try:
                pres_ref.Close()
            except Exception:
                pass
            if launched:
                try:
                    app_ref.Quit()
                except Exception:
                    pass

        run_com(_cleanup)
        for p in created_paths:
            Path(p).unlink(missing_ok=True)


def test_excel_com_live_smoke():
    created_paths: list[str] = []

    def _open():
        app, launched = get_or_launch_app("Excel.Application")
        wb = app.Workbooks.Add()
        return app, wb, launched, wb.Name, wb.ActiveSheet.Name

    app_ref, wb_ref, launched, wb_name, sheet_name = run_com(_open)
    try:
        res = excel.excel_set_cell_range(
            sheet=sheet_name,
            start_cell="A1",
            values=[["項目", "金額"], ["A", 100], ["B", 250], ["總計", "=SUM(B2:B3)"]],
            bold=False,
            borders=True,
            workbook_name=wb_name,
        )
        assert res["blocked"] is False and res["used_formula_mode"] is True

        # Overwrite protection must block when allow_overwrite=False
        blocked = excel.excel_set_cell_range(
            sheet=sheet_name,
            start_cell="A1",
            values=[["覆寫"]],
            allow_overwrite=False,
            workbook_name=wb_name,
        )
        assert blocked["blocked"] is True

        ranges = excel.excel_get_cell_ranges(
            sheet=sheet_name,
            ranges=["A1:B4"],
            include_formulas=True,
            workbook_name=wb_name,
        )
        vals = ranges["ranges"]["A1:B4"]["values"]
        forms = ranges["ranges"]["A1:B4"]["formulas"]
        assert vals[3][1] == 350
        assert forms[3][1].upper() == "=SUM(B2:B3)"

        csv_out = excel.excel_get_range_as_csv(sheet=sheet_name, workbook_name=wb_name)
        assert "項目,金額" in csv_out["csv"] and "350" in csv_out["csv"]

        # Per-cell styles & notes
        styled = excel.excel_set_cell_range(
            sheet=sheet_name,
            start_cell="D1",
            cells=[
                [{"value": "分類", "style": {"bold": True, "fill_color": "#D9E1F2"}}, {"value": "金額", "style": {"bold": True, "fill_color": "#D9E1F2"}}],
                [{"value": "甲"}, {"value": 100, "note": "第一筆備註"}],
                [{"value": "乙"}, {"value": 200}],
                [{"value": "甲"}, {"value": 50}],
            ],
            workbook_name=wb_name,
        )
        assert styled["blocked"] is False

        # Merge/unmerge, conditional format, data validation
        assert excel.excel_manage_cells(sheet=sheet_name, range_addr="A6:B6", action="merge", workbook_name=wb_name)["action"] == "merge"
        assert excel.excel_manage_cells(sheet=sheet_name, range_addr="A6:B6", action="unmerge", workbook_name=wb_name)["action"] == "unmerge"
        assert excel.excel_manage_cells(
            sheet=sheet_name,
            range_addr="E2:E4",
            action="conditional_format",
            operator="ge",
            formula1=100,
            fill_color="#FFE699",
            bold=True,
            workbook_name=wb_name,
        )["action"] == "conditional_format"
        assert excel.excel_manage_cells(
            sheet=sheet_name,
            range_addr="D6:D8",
            action="data_validation",
            options=["甲", "乙", "丙"],
            workbook_name=wb_name,
        )["type"] == "list"

        # PivotTable
        pv = excel.excel_manage_objects(
            sheet=sheet_name,
            action="add_pivot",
            data_range="D1:E4",
            dest_cell="G1",
            name="TestPivot1",
            rows=["分類"],
            values=[{"field": "金額", "summarize_by": "sum"}],
            workbook_name=wb_name,
        )
        assert pv["name"] == "TestPivot1"
        objs = excel.excel_manage_objects(sheet=sheet_name, action="list", workbook_name=wb_name)
        assert any(p["name"] == "TestPivot1" for p in objs["pivot_tables"])

        shot = excel.excel_screenshot(sheet=sheet_name, range_addr="A1:E4", include_headers=True, dpi=120, workbook_name=wb_name)
        assert len(shot["images"]) == 1
        _assert_valid_png(shot["images"][0]["path"])
        created_paths.append(shot["images"][0]["path"])
    finally:
        def _cleanup():
            try:
                wb_ref.Close(False)
            except Exception:
                pass
            if launched:
                try:
                    app_ref.Quit()
                except Exception:
                    pass

        run_com(_cleanup)
        for p in created_paths:
            Path(p).unlink(missing_ok=True)


def test_chat_edits_its_own_file_not_the_active_one():
    from src.scope import _resolve_sync, bind_tool_call

    def _open_two():
        app, launched = get_or_launch_app("Word.Application")
        return app, launched, app.Documents.Add(), app.Documents.Add()

    app, launched, mine, other = run_com(_open_two)
    try:
        run_com(lambda: mine.Activate())
        doc = run_com(_resolve_sync, "word", "")
        assert doc == {"name": run_com(lambda: mine.Name), "path": ""}
        run_com(lambda: other.Activate())  # the user moves to another window while the AI works
        args = bind_tool_call(
            "word_write_paragraphs", {"operations": [{"op": "append", "text": "only here"}]}, "word", doc
        )
        word.word_write_paragraphs(**args)
        assert "only here" in run_com(lambda: mine.Content.Text)
        assert "only here" not in run_com(lambda: other.Content.Text)
    finally:
        run_com(lambda: (mine.Close(0), other.Close(0), app.Quit(0) if launched else None))


@pytest.mark.parametrize("host", ["word", "powerpoint", "excel"])
def test_backup_and_restore(host, tmp_path, monkeypatch):
    from src import backup, config

    monkeypatch.setattr(config, "DATA_DIR", tmp_path / "data")
    path = str(tmp_path / f"報告 1{backup._EXT[host]}")
    prog_id = {"word": "Word", "powerpoint": "PowerPoint", "excel": "Excel"}[host] + ".Application"

    def _create():
        app, launched = get_or_launch_app(prog_id)
        if host == "word":
            app.Documents.Add().SaveAs2(path)
        elif host == "powerpoint":
            pres = app.Presentations.Add()
            pres.Slides.Add(1, 1)
            pres.SaveAs(path)
        else:
            app.Workbooks.Add().SaveAs(path)
        return launched

    def _text(identity, new=None):
        def run():
            _, d = backup._FIND[host](identity)
            if host == "word":
                if new is not None:
                    d.Content.Text = new
                return str(d.Content.Text).strip()
            if host == "powerpoint":
                rng = d.Slides(1).Shapes(1).TextFrame.TextRange
                if new is not None:
                    rng.Text = new
                return str(rng.Text)
            if new is not None:
                d.Worksheets(1).Range("A1").Value = new
            return str(d.Worksheets(1).Range("A1").Value)

        return run_com(run)

    launched = run_com(_create)
    opened = [path]
    doc = {"name": path.rsplit("\\", 1)[-1], "path": path}
    try:
        _text(path, "使用者還沒存檔的內容")
        copy = backup.snapshot("chat", host, doc)
        assert not run_com(lambda: backup._FIND[host](path)[1].Saved)  # still the user's unsaved file
        _text(path, "AI 改壞了")
        run_com(lambda: backup._FIND[host](path)[1].Save())
        _text(path, "AI 改壞了又改")

        done = backup.restore("chat", host, doc, copy)
        assert done["in_place"] and _text(path) == "使用者還沒存檔的內容"
        assert backup.restore("chat", host, doc, done["before"])["in_place"] and _text(path) == "AI 改壞了又改"

        # The chat moved to another file: that file must not be overwritten.
        other = {"name": "別的檔案", "path": "C:\\elsewhere\\x"}
        moved = backup.restore("chat", host, doc, {**copy, **other})
        new = moved["name"]
        opened += [new]
        assert not moved["in_place"] and _text(new) == "使用者還沒存檔的內容" and _text(path) == "AI 改壞了又改"

        # A file that was never saved opens as a new window too.
        unsaved = {"name": new, "path": ""}
        again = backup.restore("chat", host, unsaved, backup.snapshot("chat", host, unsaved))
        opened += [again["name"]]
        assert not again["in_place"] and _text(again["name"]) == "使用者還沒存檔的內容"
    finally:

        def _close():
            app = backup._app(host)  # looked up here: a reference kept elsewhere stops Office from quitting
            items = {"word": "Documents", "powerpoint": "Presentations", "excel": "Workbooks"}[host]
            # If this test started the app, everything in it is ours.
            count = getattr(app, items).Count
            docs = [getattr(app, items)(i + 1) for i in range(count)] if launched else [backup._FIND[host](n)[1] for n in opened]
            for d in docs:
                d.Saved = True
                d.Close()
            if launched:
                app.Quit()

        run_com(_close)


def test_certificate_border_and_ooxml_fragment():
    """In a document that was never saved, where a user's chat failed at both."""

    def _new():
        app, launched = get_or_launch_app("Word.Application")
        return app.Documents.Add().Name, launched

    name, launched = run_com(_new)
    try:
        word.word_write_paragraphs(operations=[{"op": "append", "text": "獎狀"}], doc_name=name)
        done = word.word_page_border(style="double", color="#B8860B", width_pt=6, doc_name=name)
        assert done["color"] == "#B8860B" and done["sections"] == [0]

        def _border():
            b = word._get_word_and_doc(name)[1].Sections(1).Borders(-1)
            return b.LineStyle, b.LineWidth / 8, b.Color

        assert run_com(_border) == (7, done["width_pt"], 0x0B86B8)
        shot = word.word_screenshot(doc_name=name, dpi=60)["images"][0]["path"]
        with Image.open(shot) as img:
            left = [img.convert("RGB").getpixel((x, img.height // 2)) for x in range(img.width // 8)]
        Path(shot).unlink()
        assert any(r > b + 60 for r, _, b in left)  # gold at the page edge

        fragment = '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>插入的段落</w:t></w:r></w:p>'
        for mode in ("before", "after"):
            word.word_insert_ooxml(ooxml=fragment, target_paragraph=0, mode=mode, doc_name=name)
        paras = word.word_get_document_text(doc_name=name)["paragraphs"]
        assert [p["text"] for p in paras] == ["插入的段落", "插入的段落", "獎狀"]
        word.word_insert_ooxml(ooxml=fragment, mode="after", doc_name=name)  # end of the document
        paras = word.word_get_document_text(doc_name=name)["paragraphs"]
        assert [p["text"] for p in paras[2:]] == ["獎狀", "插入的段落"]
        assert paras[2]["alignment"] != "center" and paras[3]["alignment"] == "center"

        for style in word._PAGE_BORDER_STYLES:  # every style must accept some width; "none" is checked below
            word.word_page_border(style=style, width_pt=6, doc_name=name)
        word.word_page_border(style="none", doc_name=name)
        assert run_com(_border)[0] == 0
    finally:

        def _close():
            app, doc = word._get_word_and_doc(name)
            doc.Close(0)
            if launched:
                app.Quit(0)

        run_com(_close)
