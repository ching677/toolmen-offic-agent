"""Compare two documents, fill in form fields, and make one file per row of a list."""

from __future__ import annotations

import csv
import datetime as dt
import re
import tempfile
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from typing import Any, Callable

from ..com_worker import run_com
from .files import PDF, user_path
from .schema import tool
from .word import _begin_undo, _end_undo, _get_word_and_doc
from .word_review import one_line, paragraph_index, plain, stories

# --- compare ------------------------------------------------------------------


def _word_compare_sync(original: str, revised: str | None = None, doc_name: str | None = None) -> dict[str, Any]:
    app, doc = _get_word_and_doc(doc_name)
    opened: list[Any] = []

    def get(name: str) -> Any:
        wanted = name.strip().lower()
        for d in app.Documents:
            if wanted in (str(d.Name).lower(), str(d.FullName).lower()):
                return d
        path = user_path(name, doc, must_exist=True)
        if path.suffix.lower() not in (".docx", ".docm", ".doc", ".dotx", ".rtf"):
            raise ValueError(f"Not a Word file: {path.name}")
        for d in app.Documents:
            if str(d.FullName).lower() == str(path).lower():
                return d
        # FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, …, Visible
        found = app.Documents.Open(str(path), False, True, False, "", "", False, "", "", 0, 0, False)
        opened.append(found)
        return found

    try:
        old, new = get(original), get(revised) if revised else doc
        if str(old.FullName) == str(new.FullName):
            raise ValueError("Both names are the same document")
        names = [str(old.Name), str(new.Name)]
        # New document, word by word, comparing everything, without asking about changes tracked already.
        result = app.CompareDocuments(old, new, 2, 1, True, True, True, True, True, True, True, True, True, True, "修訂版", True)
    finally:
        for d in opened:
            d.Close(False)
    kinds: dict[str, int] = {}
    for r in result.Revisions:
        kind = {1: "inserted", 2: "deleted"}.get(int(r.Type), "format_or_style")
        kinds[kind] = kinds.get(kind, 0) + 1
    return {
        "name": str(result.Name), "original": names[0], "revised": names[1], "differences": sum(kinds.values()), **kinds,
        "note": f"A new unsaved document shows the differences as tracked changes. Read them with word_revisions, doc_name={result.Name}.",
    }


# --- form fields ----------------------------------------------------------------

CONTROLS = {0: "text", 1: "text", 2: "picture", 3: "combo", 4: "dropdown", 6: "date", 8: "checkbox"}
LEGACY = {70: "text", 71: "checkbox", 83: "dropdown"}
_TRUE = {"true", "yes", "1", "x", "是", "v", "✓", "☑", "on"}
_FALSE = {"false", "no", "0", "", "否", "☐", "off"}


def _fields(doc: Any) -> list[tuple[str, Any]]:
    """Content controls in reading order, then old-style form fields."""
    return [("control", doc.ContentControls(i)) for i in range(1, int(doc.ContentControls.Count) + 1)] + [
        ("legacy", doc.FormFields(i)) for i in range(1, int(doc.FormFields.Count) + 1)
    ]


def _field(doc: Any, i: int, family: str, f: Any) -> dict[str, Any]:
    kind = (CONTROLS if family == "control" else LEGACY).get(int(f.Type), "other")
    out: dict[str, Any] = {"index": i, "kind": kind, "paragraph_index": paragraph_index(doc, f.Range)}
    if family == "control":
        out["title"] = str(f.Title or f.Tag or "")
        out["value"] = bool(f.Checked) if kind == "checkbox" else "" if f.ShowingPlaceholderText else one_line(plain(f.Range))
        if f.ShowingPlaceholderText and kind != "checkbox":
            out["hint"] = one_line(plain(f.Range), 80)
        if f.LockContents:
            out["locked"] = True
        if kind in ("combo", "dropdown"):
            out["options"] = [str(f.DropdownListEntries(k).Text) for k in range(1, int(f.DropdownListEntries.Count) + 1)]
    else:
        out["title"] = str(f.Name or "")
        out["value"] = bool(f.CheckBox.Value) if kind == "checkbox" else str(f.Result).strip()
        if kind == "dropdown":
            out["options"] = [str(f.DropDown.ListEntries(k).Name) for k in range(1, int(f.DropDown.ListEntries.Count) + 1)]
    return out


def _tick(value: Any) -> bool:
    text = str(value).strip().lower()
    if text not in _TRUE | _FALSE:
        raise ValueError(f"A checkbox takes true or false, not {value!r}")
    return text in _TRUE


def _word_form_fields_sync(action: str = "list", values: list[dict[str, Any]] | None = None, doc_name: str | None = None) -> dict[str, Any]:
    act = str(action).strip().lower()
    app, doc = _get_word_and_doc(doc_name)
    fields = _fields(doc)
    known = [_field(doc, i, *f) for i, f in enumerate(fields)]
    if act == "list":
        return {"name": doc.Name, "total": len(known), "fields": known}
    if act != "fill":
        raise ValueError(f"Unsupported action: {action}. Use list or fill.")
    if not values:
        raise ValueError("values is required: [{index or title, value}]")
    plan = []
    for v in values:  # everything is checked before the first field changes
        if v.get("index") is not None:
            hits = [k for k in known if k["index"] == int(v["index"])]
        else:
            hits = [k for k in known if k["title"] and k["title"].lower() == str(v.get("title", "")).strip().lower()]
        name = v.get("title") or v.get("index")
        if not hits:
            raise ValueError(f"No field {name!r}. Titles: {', '.join(k['title'] for k in known if k['title']) or 'none'}")
        value = v.get("value")
        for k in hits:  # several fields may share a title: the same name on every page
            if k.get("locked"):
                raise PermissionError(f"Field {name!r} is locked against changes")
            if k["kind"] in ("picture", "other"):
                raise ValueError(f"Field {name!r} is a {k['kind']} field and cannot be filled with text")
            if k["kind"] == "checkbox":
                value = _tick(value)
            elif k["kind"] == "dropdown" and str(value) not in k["options"]:
                raise ValueError(f"{value!r} is not a choice of {name!r}. Choices: {', '.join(k['options'])}")
            plan.append((k, value))
    undo = _begin_undo(app, "Fill form")
    try:
        for k, value in plan:
            family, f = fields[k["index"]]
            if k["kind"] == "checkbox":
                if family == "control":
                    f.Checked = value
                else:
                    f.CheckBox.Value = value
            elif k["kind"] == "dropdown":
                n = k["options"].index(str(value)) + 1
                if family == "control":
                    f.DropdownListEntries(n).Select()
                else:
                    f.DropDown.Value = n
            elif family == "control":
                f.Range.Text = str(value)
            else:
                f.Result = str(value)
        return {"filled": len(plan), "fields": [_field(doc, k["index"], *fields[k["index"]]) for k, _ in plan]}
    finally:
        _end_undo(undo)


# --- one file per row ---------------------------------------------------------------

PLACEHOLDER = re.compile(r"\{\{\s*([^{}\r\n]{1,100}?)\s*\}\}")
MAX_ROWS = 500


def _shown(cell: Any) -> str:
    """A cell as the reader sees it, for the common formats."""
    value, fmt = cell.value, str(cell.number_format or "")
    if value is None:
        return ""
    if isinstance(value, dt.datetime):
        return value.strftime("%Y/%m/%d" if value.time() == dt.time() else "%Y/%m/%d %H:%M")
    if isinstance(value, dt.date):
        return value.strftime("%Y/%m/%d")
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        percent = "%" in fmt
        number = Decimal(repr(value)) * (100 if percent else 1)
        if "0" not in fmt:  # General
            return f"{value:.15g}"
        places = len(m[1]) if (m := re.search(r"\.(0+)", fmt)) else 0
        number = number.quantize(Decimal(1).scaleb(-places), ROUND_HALF_UP)  # as Excel rounds
        return (f"{number:,}" if "#,##" in fmt else f"{number}") + ("%" if percent else "")
    return str(value).strip()


def read_rows(path: Path, sheet: str | None) -> tuple[list[str], list[dict[str, str]]]:
    """Header names and the filled rows of a list."""
    if path.suffix.lower() == ".csv":
        raw = path.read_bytes()
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("cp950")
        table = [[c.strip() for c in row] for row in csv.reader(text.splitlines())]
    elif path.suffix.lower() in (".xlsx", ".xlsm"):
        import openpyxl

        book = openpyxl.load_workbook(path, data_only=True)
        try:
            if sheet and sheet not in book.sheetnames:
                raise ValueError(f"No sheet {sheet!r}. Sheets: {', '.join(book.sheetnames)}")
            table = [[_shown(c) for c in row] for row in (book[sheet] if sheet else book.worksheets[0]).iter_rows()]
        finally:
            book.close()
    else:
        raise ValueError(f"The list must be an .xlsx or .csv file, not {path.name}")
    table = [row for row in table if any(row)]
    if len(table) < 2:
        raise ValueError(f"{path.name} needs a header row and at least one row below it")
    header = table[0]
    names = [h for h in header if h]
    if len(set(names)) != len(names):
        raise ValueError(f"Two columns have the same name in {path.name}: {', '.join(sorted({n for n in names if names.count(n) > 1}))}")
    return names, [{h: v for h, v in zip(header, row) if h} for row in table[1:]]


def _template_sync(doc_name: str | None, copy: str) -> tuple[str, list[str], str]:
    import pythoncom

    _, doc = _get_word_and_doc(doc_name)
    fields: list[str] = []
    for story in stories(doc):
        fields += PLACEHOLDER.findall(plain(story))
    doc._oleobj_.QueryInterface(pythoncom.IID_IPersistFile).Save(copy, False)
    return str(doc.Name), list(dict.fromkeys(fields)), str(user_path("x", doc).parent)


def _make_sync(template: str, row: dict[str, str], dest: str, pdf: bool) -> None:
    app, _ = _get_word_and_doc(None)
    doc = app.Documents.Add(template, False, 0, False)  # not visible
    try:
        for story in stories(doc):
            for mark in {m[0] for m in PLACEHOLDER.finditer(plain(story))}:
                value = row[PLACEHOLDER.fullmatch(mark)[1]].replace("\r\n", "\v").replace("\n", "\v")
                rng = story.Duplicate
                while rng.Find.Execute(mark.replace("^", "^^"), True, False, False, False, False, True, 0):
                    rng.Text = value
                    rng.SetRange(int(rng.End), int(story.End))
        if pdf:
            doc.ExportAsFixedFormat(dest, PDF["word"])
        else:
            doc.SaveAs2(dest, 16)
    finally:
        doc.Close(False)


def _file_name(pattern: str, row: dict[str, str], used: set[str]) -> str:
    name = PLACEHOLDER.sub(lambda m: row.get(m[1], ""), pattern)
    name = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", name).strip(" .")[:80] or "file"
    base, n = name, 2
    while name.lower() in used:
        name, n = f"{base}_{n}", n + 1
    used.add(name.lower())
    return name


def word_mail_merge(
    data: str,
    action: str = "list",
    sheet: str | None = None,
    rows: list[int] | None = None,
    output: str = "docx",
    file_name: str | None = None,
    folder: str | None = None,
    doc_name: str | None = None,
) -> dict[str, Any]:
    act = str(action).strip().lower()
    if act not in ("list", "run"):
        raise ValueError(f"Unsupported action: {action}. Use list or run.")
    if output not in ("docx", "pdf", "one_pdf"):
        raise ValueError("output must be docx, pdf or one_pdf")

    def locate() -> Path:
        _, doc = _get_word_and_doc(doc_name)
        return user_path(data, doc, must_exist=True)

    source = run_com(locate)
    columns, table = read_rows(source, sheet)
    with tempfile.TemporaryDirectory(prefix="toolmen-", ignore_cleanup_errors=True) as tmp:
        template = str(Path(tmp) / "template.docx")
        name, fields, here = run_com(_template_sync, doc_name, template)
        missing = [f for f in fields if f not in columns]
        if act == "list":
            return {
                "document": name, "fields": fields, "columns": columns, "fields_without_column": missing, "row_count": len(table),
                "first_rows": [{"row": i, **r} for i, r in enumerate(table[:3])],
                "empty_values": [{"row": i, "field": f} for i, r in enumerate(table) for f in fields if f in r and not r[f]][:20],
            }
        if not fields:
            raise ValueError("The document has no {{field}} marks. Write {{column name}} where each value belongs.")
        if missing:
            raise ValueError(f"No column for: {', '.join(missing)}. Columns: {', '.join(columns)}. Nothing was made.")
        wanted = range(len(table)) if rows is None else [int(i) for i in rows]
        if bad := [i for i in wanted if not 0 <= i < len(table)]:
            raise ValueError(f"No such rows: {bad}; the list has rows 0 to {len(table) - 1}")
        if not 0 < len(wanted) <= MAX_ROWS:
            raise ValueError(f"{len(wanted)} rows; make 1 to {MAX_ROWS} files at a time")
        pattern = file_name or f"{{{{{fields[0]}}}}}_{Path(name).stem}"
        if unknown := [f for f in PLACEHOLDER.findall(pattern) if f not in columns]:
            raise ValueError(f"file_name uses unknown columns: {', '.join(unknown)}")

        target = run_com(lambda: user_path(folder or str(Path(here) / f"{Path(name).stem}_合併"), _get_word_and_doc(doc_name)[1]))
        base, n = target, 2
        while target.exists() and any(target.iterdir()):  # never mix with, or replace, what is there
            target, n = base.with_name(f"{base.name}_{n}"), n + 1
        target.mkdir(parents=True, exist_ok=True)

        used: set[str] = set()
        made = []
        for i in wanted:
            ext = ".docx" if output == "docx" else ".pdf"
            dest = (Path(tmp) if output == "one_pdf" else target) / (_file_name(pattern, table[i], used) + ext)
            run_com(_make_sync, template, table[i], str(dest), ext == ".pdf", timeout=120.0)
            made.append(dest)
        if output == "one_pdf":
            import pymupdf

            whole = target / f"{Path(name).stem}.pdf"
            with pymupdf.open() as merged:
                for part in made:
                    with pymupdf.open(part) as pdf:
                        merged.insert_pdf(pdf)
                merged.save(whole)
                return {"folder": str(target), "files": [whole.name], "rows": len(made), "pages": merged.page_count}
    return {"folder": str(target), "count": len(made), "files": [p.name for p in made[:20]]}


def word_compare(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_compare_sync, timeout=180.0, **kwargs)


def word_form_fields(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_form_fields_sync, **kwargs)


SCHEMAS = [
    tool(
        "word_compare",
        "Compare two versions of a document. A new document shows the differences as tracked changes; both versions stay as they are.",
        {
            "original": {"type": "string", "description": "Older version: name of an open document, or a file path"},
            "revised": {"type": "string", "description": "Newer version; default the open document"},
            "doc_name": {"type": "string"},
        },
        ["original"],
    ),
    tool(
        "word_form_fields",
        "List or fill in form fields: text, date, dropdown and checkbox. For blanks that are only lines or empty cells use the paragraph and table tools.",
        {
            "action": {"type": "string", "enum": ["list", "fill"], "default": "list"},
            "values": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "index": {"type": "integer", "description": "0-based, from list"},
                        "title": {"type": "string", "description": "Instead of index; fills every field with this title"},
                        "value": {"description": "Text, a listed option, or true/false for a checkbox"},
                    },
                },
            },
            "doc_name": {"type": "string"},
        },
    ),
    tool(
        "word_mail_merge",
        "Make one file for each row of an Excel or CSV list, such as invitations or certificates. The open document is the template: write {{column name}} "
        "where a value belongs. list shows fields, columns and what is missing; check it with the user, then run. Existing files are never replaced.",
        {
            "data": {"type": "string", "description": ".xlsx or .csv file: name next to the document, or a path. Unsaved changes are not seen"},
            "action": {"type": "string", "enum": ["list", "run"], "default": "list"},
            "sheet": {"type": "string", "description": "Default the first sheet"},
            "rows": {"type": "array", "items": {"type": "integer"}, "description": "0-based rows below the header; default all"},
            "output": {"type": "string", "enum": ["docx", "pdf", "one_pdf"], "default": "docx", "description": "one_pdf puts all in a single PDF"},
            "file_name": {"type": "string", "description": "e.g. {{姓名}}_證書"},
            "folder": {"type": "string", "description": "Default a new folder next to the document"},
            "doc_name": {"type": "string"},
        },
        ["data"],
    ),
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {
    "word_compare": word_compare, "word_form_fields": word_form_fields, "word_mail_merge": word_mail_merge,
}
READ_ONLY: set[str] = set()
