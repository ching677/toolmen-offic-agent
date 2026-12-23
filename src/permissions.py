"""Which tool calls change a file, which always need a confirmation, and what to show the user."""

from __future__ import annotations

from typing import Any

from . import connectors
from .office_js_bridge import host_for_tool
from .scope import CROSS_APP_READS, HOST_LABELS, other_file
from .tool_registry import FEATURES, TOOL_SCHEMAS

READ_ONLY = CROSS_APP_READS | {"word_get_ooxml", "ppt_verify_slides"}.union(*(m.READ_ONLY for m in FEATURES))
MANY_CELLS = 50
_READ_ACTIONS = {"list", "get", "read"}
_DEFAULT_ACTION = {
    s["function"]["name"]: s["function"]["parameters"].get("properties", {}).get("action", {}).get("default")
    for s in TOOL_SCHEMAS
}


def action_of(name: str, args: dict[str, Any]) -> str:
    return str(args.get("action") or _DEFAULT_ACTION.get(name) or "").lower()


def opens_file(name: str) -> bool:
    return name.endswith("_open_or_new") or name == "word_compare"


def leaves_open_file(name: str) -> bool:
    """Writes files, but the open one keeps its content."""
    return name.endswith("_save") or name == "word_mail_merge"


def changes_file(name: str, args: dict[str, Any]) -> bool:
    if host_for_tool(name, args) is None or name in READ_ONLY or opens_file(name):
        return False
    return action_of(name, args) not in _READ_ACTIONS and not args.get("dry_run")


def _op_kind(op: Any) -> str:
    return str(op.get("op") or op.get("action") or "append").lower() if isinstance(op, dict) else ""


def risk(name: str, args: dict[str, Any]) -> str | None:
    """Why this call needs a confirmation in every mode, or None."""
    action = action_of(name, args)
    if name == "office_exec_com":
        return "執行 AI 自己寫的程式碼，可以存取這台電腦"
    if name == "word_revisions" and action in ("accept", "reject"):
        return "接受或拒絕修訂後，修訂記錄就會消失"
    if name == "word_comments" and action == "delete":
        return "刪除註解"
    if name == "word_insert_ooxml" and args.get("target_paragraph") is None and args.get("mode", "replace") == "replace":
        return "取代整份文件的內容"
    if name == "word_write_paragraphs":
        deleted = sum(_op_kind(op) == "delete" for op in args.get("operations") or [])
        if deleted >= 5:
            return f"一次刪除 {deleted} 個段落"
    if name == "ppt_manage_slides" and action == "delete":
        return "刪除投影片"
    if name == "excel_modify_workbook_structure" and action == "delete":
        return "刪除工作表"
    if name == "excel_modify_sheet_structure" and action in ("delete_rows", "delete_cols"):
        return "刪除整列或整欄"
    if name == "excel_remove_duplicates" and not args.get("dry_run"):
        return "移除重複的資料列"
    if name == "excel_clear_range" and not args.get("range_addr"):
        return "清除整張工作表"
    if name == "excel_set_cell_range" and args.get("allow_overwrite"):
        # Small edits of filled cells are everyday work, and the file is backed up first.
        cells = sum(len(row) for row in args.get("values") or args.get("cells") or [] if isinstance(row, list))
        if cells >= MANY_CELLS:
            return f"一次覆蓋 {cells} 個儲存格"
    if name.endswith("_save") and args.get("overwrite"):
        return "取代已經存在的檔案"
    if name == "excel_import_csv" and args.get("allow_overwrite"):
        return "匯入的資料會覆蓋已經有內容的儲存格"
    return None


def approval(
    name: str, args: dict[str, Any], host: str | None, session: dict[str, Any], ask: bool
) -> dict[str, Any] | None:
    """The confirmation this call needs, or None. `key` is what "always in this chat" would allow."""
    allowed = session.get("allowed", [])
    if owner := connectors.owner(name):
        slug, label, tool = owner
        key = f"connector:{slug}"
        card = {"title": f"使用「{label}」：{tool}", "lines": describe(name, args)["lines"], "always": f"這個對話都允許用「{label}」"}
        return None if key in allowed else {**card, "risk": None, "key": key}
    reason, card = risk(name, args), describe(name, args)
    if name == "save_skill":  # it steers later chats, so the user reads it first
        return {**card, "risk": "之後的對話都可以用這個技能，請先看過內容", "key": name}
    if host and opens_file(name):
        if "open" in allowed:
            return None
        return {**_open_card(name, args), "risk": None, "key": "open", "always": "這個對話都允許開檔案"}
    other = other_file(name, args, host) if changes_file(name, args) else None
    if other:
        app, file = other
        card["title"] += f"（{HOST_LABELS[app]}：{file['name']}）"
        key = "file:" + (file["path"] or file["name"]).lower()
        if reason or key not in allowed:
            return {**card, "risk": reason, "key": key, "always": f"這個對話都允許改「{file['name']}」"}
        return None
    if reason or (ask and "edits" not in allowed and changes_file(name, args)):
        return {**card, "risk": reason, "key": "edits", "always": "這個對話都允許"}
    return None


def _open_card(name: str, args: dict[str, Any]) -> dict[str, Any]:
    app = HOST_LABELS[host_for_tool(name, args)]
    if name == "word_compare":
        versions = f"{args.get('original', '')} ↔ {args.get('revised') or '目前的檔案'}"
        return {"title": "比較兩份文件", "lines": [versions, "差異會顯示在一個新的 Word 檔案，兩份原檔都不變"]}
    if path := str(args.get("path") or ""):
        return {"title": f"打開 {app} 檔案", "lines": [path]}
    template = args.get("template")
    return {"title": f"開一個新的 {app} 檔案", "lines": [f"範本：{template}" if template else "空白檔案，不會動到現在的檔案"]}


_LABELS = {
    "word_write_paragraphs": "修改段落",
    "word_write_table": "修改表格",
    "word_search_replace": "尋找並取代",
    "word_replace_text": "改寫文字",
    "word_apply_template": "套用範本",
    "word_format_runs": "修改文字格式",
    "word_manage_styles": "修改樣式",
    "word_insert_ooxml": "插入內容",
    "word_insert_image": "插入圖片",
    "word_header_footer": "修改頁首頁尾",
    "word_page_setup": "修改版面設定",
    "word_page_border": "設定頁面框線",
    "word_table_merge": "合併儲存格",
    "word_update_toc": "更新目錄",
    "word_set_track_changes": "切換追蹤修訂",
    "word_add_comment": "新增註解",
    "word_comments": "處理註解",
    "word_revisions": "處理追蹤修訂",
    "word_notes": "修改註腳",
    "word_bookmarks": "修改書籤",
    "word_captions": "加入圖表編號",
    "word_cross_reference": "加入交互參照",
    "word_numbering": "修改編號",
    "word_update_fields": "更新編號與參照",
    "ppt_edit_slide_text": "修改投影片文字",
    "ppt_replace_text": "改寫文字",
    "ppt_apply_template": "套用範本",
    "ppt_add_element": "加入物件",
    "ppt_delete_shape": "刪除物件",
    "ppt_manage_slides": "調整投影片",
    "ppt_edit_master": "修改母片",
    "ppt_edit_chart": "修改圖表",
    "ppt_add_slides": "新增投影片",
    "ppt_build_slides": "製作多張投影片",
    "ppt_create_deck": "製作整份簡報",
    "ppt_set_shape": "修改物件外觀",
    "ppt_connect": "加入連接線",
    "ppt_arrange": "排列物件",
    "ppt_diagram": "加入圖解",
    "ppt_add_icon": "加入圖示",
    "save_skill": "存成技能",
    "word_save": "檔案",
    "ppt_save": "檔案",
    "excel_save": "檔案",
    "word_hyperlinks": "超連結",
    "ppt_hyperlinks": "超連結",
    "excel_hyperlinks": "超連結",
    "word_breaks": "分頁與分節",
    "ppt_import_slides": "從別的簡報帶入投影片",
    "ppt_effects": "切換與動畫",
    "word_compare": "比較兩份文件",
    "word_form_fields": "填寫表單欄位",
    "word_mail_merge": "依名單製作文件",
    "word_equation": "數學公式",
    "excel_visual_format": "視覺化格式",
    "excel_page_setup": "列印設定",
    "excel_set_cell_range": "寫入儲存格",
    "excel_clear_range": "清除儲存格",
    "excel_copy_to": "複製範圍",
    "excel_modify_sheet_structure": "調整列與欄",
    "excel_modify_workbook_structure": "調整工作表",
    "excel_manage_objects": "加入圖表或表格",
    "excel_manage_cells": "修改儲存格規則",
    "excel_import_csv": "匯入 CSV",
    "excel_sort": "排序",
    "excel_filter": "篩選",
    "excel_remove_duplicates": "移除重複",
    "excel_edit_chart": "修改圖表",
    "excel_edit_pivot": "修改樞紐分析表",
    "office_exec_com": "執行程式碼",
}
_ACTIONS = {
    "add": "新增",
    "insert": "插入",
    "update": "更新",
    "edit": "修改",
    "delete": "刪除",
    "remove": "移除",
    "accept": "接受",
    "reject": "拒絕",
    "reply": "回覆",
    "resolve": "標示為已解決",
    "reopen": "重新開啟",
    "replace": "取代",
    "append": "加在最後",
    "format": "調整格式",
    "move": "移動",
    "duplicate": "複製",
    "rename": "重新命名",
    "delete_rows": "刪除列",
    "delete_cols": "刪除欄",
    "insert_rows": "插入列",
    "insert_cols": "插入欄",
    "save": "存檔",
    "save_copy": "另存一份",
    "export_pdf": "匯出 PDF",
    "isolate": "獨立成一節",
    "transition": "切換效果",
    "animate": "加入動畫",
    "fill": "填寫",
    "run": "開始製作",
    "set": "設定",
    "color_scale": "色階",
    "data_bar": "資料橫條",
    "icon_set": "圖示",
    "sparkline": "走勢圖",
    "clear": "清除",
}
_HIDDEN = {"action", "doc_name", "pres_name", "workbook_name", "document", "app_name", "allow_overwrite"}


def _short(value: Any, limit: int = 160) -> str:
    text = " ".join(str(value).split())
    return text if len(text) <= limit else text[:limit] + "…"


def describe(name: str, args: dict[str, Any]) -> dict[str, Any]:
    """Title and a few plain lines for the confirmation card, and the code when code will run."""
    action = action_of(name, args)
    title = _LABELS.get(name, name) + (f"：{_ACTIONS.get(action, action)}" if action else "")
    lines: list[str] = []
    if name == "word_write_paragraphs":
        for op in args.get("operations") or []:
            if not isinstance(op, dict):
                continue
            kind = _op_kind(op)
            place = f"第 {op['index'] + 1} 段" if isinstance(op.get("index"), int) else ""
            lines.append(_short(f"{_ACTIONS.get(kind, kind)}{place}" + (f"：{op['text']}" if op.get("text") else "")))
    elif name == "word_search_replace":
        lines.append(_short(f"「{args.get('find_text', '')}」→「{args.get('replace_text', '')}」"))
    elif name in ("word_replace_text", "ppt_replace_text"):
        where = f"第 {args.get('paragraph_index', 0) + 1} 段" if "paragraph_index" in args else f"第 {args.get('slide_index', 0) + 1} 張"
        lines += [_short(f"{where}原文：{args.get('old_text', '')}", 300), _short(f"改成：{args.get('new_text', '')}", 300)]
    elif name == "office_exec_com":
        return {"title": title, "lines": [], "code": str(args.get("code") or "")}
    else:
        for key, value in args.items():
            if key in _HIDDEN or value is None or value == "":
                continue
            if isinstance(value, list):
                value = f"{len(value)} 項：" + "、".join(_short(v, 60) for v in value[:3])
            lines.append(_short(f"{key}：{value}"))
    extra = len(lines) - 8
    return {"title": title, "lines": lines[:8] + ([f"還有 {extra} 項"] if extra > 0 else [])}
