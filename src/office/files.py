"""Save the open file, save a copy of it, or export it as PDF."""

from __future__ import annotations

import os
import shutil
import tempfile
from pathlib import Path
from typing import Any, Callable

from .. import config
from ..com_worker import run_com
from .excel import _get_excel_and_wb, _get_sheet
from .powerpoint import _get_ppt_and_pres
from .schema import tool
from .word import _get_word_and_doc

_FIND = {"word": _get_word_and_doc, "powerpoint": _get_ppt_and_pres, "excel": _get_excel_and_wb}
_NEW = {"word": (".docx", 16), "powerpoint": (".pptx", 24), "excel": (".xlsx", 51)}  # extension and SaveAs format
PDF = {"word": 17, "powerpoint": 32, "excel": 0}


def _user_folder(name: str) -> Path:
    """Desktop, Personal (Documents) or Downloads: OneDrive or the user may have moved them."""
    import winreg

    fallback = Path.home() / {"Personal": "Documents", "Desktop": "Desktop"}.get(name, "Downloads")
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders") as key:
            return Path(os.path.expandvars(winreg.QueryValueEx(key, name)[0]))
    except OSError:
        return fallback


def _local_folder(doc: Any) -> Path | None:
    """Folder of the open file, or None when it was never saved or lives on the web."""
    folder = str(doc.Path or "")
    return Path(folder) if folder and "://" not in folder else None


def allowed_folders(doc: Any = None) -> list[Path]:
    """Where these tools may read and write: the app's own folders, the open file's, and the user's usual ones."""
    usual = [_user_folder(n) for n in ("Personal", "Desktop", "{374DE290-123F-4565-9164-39C4925E467B}")]
    own = _local_folder(doc) if doc is not None else None
    return [*([own] if own else []), *usual, config.WORKSPACE_DIR, config.UPLOADS_DIR]


def user_path(path: str, doc: Any = None, must_exist: bool = False) -> Path:
    """A path the user named. A bare name means the open file's folder, or Documents."""
    raw = str(path or "").strip().strip('"')
    if not raw or "\x00" in raw:
        raise ValueError("path is empty")
    folders = allowed_folders(doc)
    p = Path(os.path.expandvars(raw))
    first = p.parts[0].lower() if p.parts else ""
    if first in ("uploads", "workspace"):
        target = (config.UPLOADS_DIR if first == "uploads" else config.WORKSPACE_DIR).joinpath(*p.parts[1:])
    elif p.is_absolute():
        target = p
    elif must_exist:
        target = next((f / p for f in folders if (f / p).is_file()), folders[0] / p)
    else:
        target = folders[0] / p
    open_folder = config.is_open_folder(target)
    target = target.resolve()
    if not open_folder and not any(target.is_relative_to(f.resolve()) for f in folders):
        if config.any_folder.get():
            raise ValueError(f"{target} cannot be used. Allowed are {config.MCP_FOLDERS}")
        raise ValueError(
            "That folder is not allowed. Use the open file's folder, Documents, Desktop, Downloads, uploads/ or workspace/: "
            + ", ".join(str(f) for f in folders)
        )
    if must_exist and not target.is_file():
        raise FileNotFoundError(f"File not found: {target}")
    return target


def _write(doc: Any, host: str, dest: Path, pdf: bool, sheet: Any) -> None:
    text = str(dest)
    if pdf and host == "word":
        doc.ExportAsFixedFormat(text, PDF[host])
    elif pdf and host == "powerpoint":
        doc.SaveCopyAs(text, PDF[host])
    elif pdf:
        (doc if sheet is None else _get_sheet(doc, sheet)).ExportAsFixedFormat(PDF[host], text)
    elif host == "word":  # Document.SaveCopyAs does not work in Word 2019
        import pythoncom

        doc._oleobj_.QueryInterface(pythoncom.IID_IPersistFile).Save(text, False)
    else:
        doc.SaveCopyAs(text)


def _save_sync(
    host: str, action: str, path: str | None, overwrite: bool, sheet: Any, identity: str | None
) -> dict[str, Any]:
    app, doc = _FIND[host](identity)
    act = str(action).strip().lower()
    if act not in ("save", "save_copy", "export_pdf"):
        raise ValueError(f"Unsupported action: {action}. Use save, save_copy or export_pdf.")
    new_ext, new_format = _NEW[host]

    if act == "save" and doc.Path:
        if path:
            raise ValueError("This file already has a name. Use save_copy to write it under another one.")
        if doc.ReadOnly:
            raise PermissionError("This file is open read-only and cannot be saved. Use save_copy with another name.")
        doc.Save()
        return {"name": doc.Name, "path": str(doc.FullName), "saved": bool(doc.Saved)}

    ext = ".pdf" if act == "export_pdf" else (Path(str(doc.Name)).suffix.lower() if doc.Path else "") or new_ext
    if not path:
        if act != "export_pdf":
            raise ValueError("path is required: ask the user what to call the file and where to put it")
        path = Path(str(doc.Name)).stem + ".pdf"
    dest = user_path(path, doc)
    if dest.suffix.lower() != ext:
        if dest.suffix.lower() in (".pdf", ".docx", ".doc", ".docm", ".pptx", ".ppt", ".pptm", ".xlsx", ".xls", ".xlsm", ".csv"):
            raise ValueError(f"This action writes a {ext} file, not {dest.suffix}")
        dest = dest.with_name(dest.name + ext)
    if doc.Path and str(dest).lower() == str(doc.FullName).lower():
        raise ValueError("That is the open file itself. Use save.")
    if dest.exists() and not overwrite:
        raise FileExistsError(f"{dest} already exists; nothing was written. Pick another name, or pass overwrite=true if the user agrees.")
    dest.parent.mkdir(parents=True, exist_ok=True)

    if act == "save":
        alerts = app.DisplayAlerts
        app.DisplayAlerts = 1 if host == "powerpoint" else 0  # it was checked above; a dialog would block everything
        try:
            (doc.SaveAs2 if host == "word" else doc.SaveAs)(str(dest), new_format)
        finally:
            app.DisplayAlerts = alerts
        return {"name": doc.Name, "path": str(doc.FullName), "saved": bool(doc.Saved)}

    # Through a temporary file: a failed export must not damage the file it was to replace.
    with tempfile.TemporaryDirectory(prefix="toolmen-") as tmp:
        draft = Path(tmp) / ("out" + ext)
        _write(doc, host, draft, act == "export_pdf", sheet)
        try:
            shutil.copyfile(draft, dest)
        except PermissionError as exc:
            raise PermissionError(f"{dest} cannot be written; it may be open in another program") from exc
    out = {"path": str(dest), "size": dest.stat().st_size, "open_file_unchanged": str(doc.Name)}
    if act == "export_pdf":
        import pymupdf

        with pymupdf.open(dest) as pdf:
            out["pages"] = pdf.page_count
    return out


def word_save(action: str = "save", path: str | None = None, overwrite: bool = False, doc_name: str | None = None) -> dict[str, Any]:
    return run_com(_save_sync, "word", action, path, overwrite, None, doc_name, timeout=180.0)


def ppt_save(action: str = "save", path: str | None = None, overwrite: bool = False, pres_name: str | None = None) -> dict[str, Any]:
    return run_com(_save_sync, "powerpoint", action, path, overwrite, None, pres_name, timeout=180.0)


def excel_save(
    action: str = "save", path: str | None = None, overwrite: bool = False, sheet: Any = None, workbook_name: str | None = None
) -> dict[str, Any]:
    return run_com(_save_sync, "excel", action, path, overwrite, sheet, workbook_name, timeout=180.0)


def _schema(name: str, what: str, doc_arg: str, extra: dict[str, Any] | None = None) -> dict[str, Any]:
    return tool(
        name,
        f"Save the open {what}, save a copy under another name (the open file stays as it is), or export it as PDF. "
        "Only when the user asks for it.",
        {
            "action": {"type": "string", "enum": ["save", "save_copy", "export_pdf"], "default": "save"},
            "path": {
                "type": "string",
                "description": "File name (goes next to the open file) or full path. Needed for save_copy and for a file never saved.",
            },
            "overwrite": {"type": "boolean", "default": False, "description": "Replace an existing file"},
            **(extra or {}),
            doc_arg: {"type": "string"},
        },
    )


SCHEMAS = [
    _schema("word_save", "document", "doc_name"),
    _schema("ppt_save", "presentation", "pres_name"),
    _schema("excel_save", "workbook", "workbook_name", {"sheet": {"description": "export_pdf: only this sheet"}}),
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {"word_save": word_save, "ppt_save": ppt_save, "excel_save": excel_save}
READ_ONLY: set[str] = set()
