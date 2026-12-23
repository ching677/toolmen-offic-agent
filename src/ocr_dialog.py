"""The tray's 「OCR 設定」 window. Without the sidebar there is no other place to type these (Windows only)."""

from __future__ import annotations

import ctypes
import io
import logging
import threading
from dataclasses import replace
from typing import Any
from urllib.parse import urlsplit

from openai import APIConnectionError, AuthenticationError, NotFoundError, OpenAI, PermissionDeniedError
from PIL import Image, ImageDraw, ImageFont

from .config import AppConfig, load_config, save_config
from .ocr import call_chandra_ocr

log = logging.getLogger("tray")
TITLE = "OCR 設定"
NO_KEY = "EMPTY"  # what is sent when a server needs no key
URL, KEY, MODEL, STATUS, TEST = 101, 102, 103, 104, 105
WM_TESTED = 0x8000 + 1  # WM_APP + 1

_lock = threading.Lock()
_window = 0


def shown_values(cfg: AppConfig) -> tuple[str, str, str]:
    """What OCR uses now, whether it was set for OCR alone or comes from the sidebar's LiteLLM settings."""
    key = cfg.effective_ocr_api_key()
    return cfg.effective_ocr_base_url(), "" if key == NO_KEY else key, cfg.ocr_model


def values_to_save(url: str, key: str, model: str, cfg: AppConfig) -> dict[str, str]:
    """Only OCR settings, so the sidebar's chat model is never changed. Same as LiteLLM: stay linked to it."""
    url, key, model = url.strip(), key.strip(), model.strip()
    parts = urlsplit(url)
    if parts.scheme not in ("http", "https") or not parts.hostname:
        raise ValueError("網址要以 http:// 或 https:// 開頭")
    if not model:
        raise ValueError("請填入 OCR 模型名稱")
    same_key = key == ("" if cfg.litellm_api_key == NO_KEY else cfg.litellm_api_key.strip())
    return {
        "ocr_base_url": "" if url == cfg.litellm_base_url.strip() else url,
        # An empty value would send LiteLLM's key, also to another server.
        "ocr_api_key": "" if same_key else key or NO_KEY,
        "ocr_model": model,
    }


def try_ocr(cfg: AppConfig) -> tuple[str, list[str]]:
    """(message for the user, model names on the server). Reads a small picture, so it tests the model itself."""
    models: list[str] = []
    try:
        client = OpenAI(base_url=cfg.effective_ocr_base_url(), api_key=cfg.effective_ocr_api_key(), timeout=15.0, max_retries=0)
        try:
            models = sorted(m.id for m in client.models.list().data)
        except (APIConnectionError, AuthenticationError, PermissionDeniedError):
            raise
        except Exception:  # some servers have no model list; the OCR call decides
            pass
        if models and cfg.ocr_model not in models:
            return f"連得上，但伺服器沒有「{cfg.ocr_model}」。請從清單選一個模型。", models
        picture = Image.new("RGB", (640, 160), "white")
        ImageDraw.Draw(picture).text((40, 45), "OCR TEST 2048", font=ImageFont.load_default(60), fill="black")
        png = io.BytesIO()
        picture.save(png, "PNG")
        if "2048" in call_chandra_ocr(png.getvalue(), cfg):
            return "測試成功，可以辨識圖片。按「儲存」後立即生效。", models
        return "連得上，但這個模型沒有讀出測試圖片的文字，可能不是 OCR 模型。", models
    except (AuthenticationError, PermissionDeniedError):
        return "API Key 不正確，或沒有權限使用。", models
    except APIConnectionError:
        return "連不到伺服器，請檢查網址，以及伺服器有沒有開著。", models
    except NotFoundError:
        return "找不到這個模型或網址，請檢查兩者（網址通常以 /v1 結尾）。", models
    except Exception as exc:
        return f"測試失敗：{exc}"[:200], models


def _to_front(hwnd: int) -> None:
    import win32gui

    try:
        win32gui.SetForegroundWindow(hwnd)
    except win32gui.error:  # Windows refuses this at times; the window is topmost, so it is visible anyway
        pass


def _run() -> None:
    import win32con as c
    import win32gui as g

    global _window
    tested: list[tuple[str, list[str]]] = []

    def text(hwnd: int, item: int) -> str:
        return g.GetWindowText(g.GetDlgItem(hwnd, item)) if item == MODEL else g.GetDlgItemText(hwnd, item)

    def typed(hwnd: int, cfg: AppConfig) -> dict[str, str] | None:
        try:
            return values_to_save(text(hwnd, URL), text(hwnd, KEY), text(hwnd, MODEL), cfg)
        except ValueError as exc:
            g.SetDlgItemText(hwnd, STATUS, str(exc))
            return None

    def on_init(hwnd: int, *_: Any) -> int:
        global _window
        _window = hwnd
        for item, value in zip((URL, KEY, MODEL), shown_values(load_config())):
            g.SetWindowText(g.GetDlgItem(hwnd, item), value)
        _to_front(hwnd)
        return 1

    def on_command(hwnd: int, _msg: int, wparam: int, _lparam: int) -> int:
        button = g.LOWORD(wparam)
        if button == c.IDCANCEL:
            g.EndDialog(hwnd, 0)
        elif button in (c.IDOK, TEST):
            cfg = load_config()
            values = typed(hwnd, cfg)
            if values is None:
                return 1
            if button == c.IDOK:
                save_config(values)
                g.EndDialog(hwnd, 1)
                return 1
            g.EnableWindow(g.GetDlgItem(hwnd, TEST), False)
            g.SetDlgItemText(hwnd, STATUS, "測試中，第一次載入模型可能要等一下…")

            def work() -> None:
                tested.append(try_ocr(replace(cfg, **values)))
                try:
                    g.PostMessage(hwnd, WM_TESTED, 0, 0)
                except g.error:  # closed in the meantime
                    pass

            threading.Thread(target=work, name="ocr-test", daemon=True).start()
        return 1

    def on_tested(hwnd: int, *_: Any) -> int:
        message, models = tested.pop()
        combo = g.GetDlgItem(hwnd, MODEL)
        name = g.GetWindowText(combo)
        g.SendMessage(combo, c.CB_RESETCONTENT, 0, 0)
        for model in models:
            g.SendMessage(combo, c.CB_ADDSTRING, 0, model)
        g.SetWindowText(combo, name)
        g.SetDlgItemText(hwnd, STATUS, message)
        g.EnableWindow(g.GetDlgItem(hwnd, TEST), True)
        return 1

    def on_close(hwnd: int, *_: Any) -> int:
        g.EndDialog(hwnd, 0)
        return 1

    shown = c.WS_CHILD | c.WS_VISIBLE
    field = shown | c.WS_TABSTOP | c.WS_BORDER | c.ES_AUTOHSCROLL
    button = shown | c.WS_TABSTOP
    dialog = [
        [
            TITLE,
            (0, 0, 270, 138),
            c.WS_POPUP | c.WS_CAPTION | c.WS_SYSMENU | c.DS_MODALFRAME | c.DS_SETFONT | c.DS_CENTER,
            c.WS_EX_TOPMOST,
            (9, "Microsoft JhengHei UI"),
        ],
        [130, "讀掃描檔 PDF 用的模型。側邊欄和 MCP 共用，不會改到聊天模型。", -1, (10, 8, 250, 10), shown],
        [130, "伺服器網址", -1, (10, 27, 55, 10), shown],
        ["EDIT", "", URL, (68, 25, 192, 13), field],
        [130, "API Key", -1, (10, 46, 55, 10), shown],
        ["EDIT", "", KEY, (68, 44, 192, 13), field | c.ES_PASSWORD],
        [130, "OCR 模型", -1, (10, 65, 55, 10), shown],
        ["COMBOBOX", "", MODEL, (68, 63, 192, 120), shown | c.WS_TABSTOP | c.WS_VSCROLL | c.CBS_DROPDOWN | c.CBS_AUTOHSCROLL],
        [130, "不確定模型名稱時，按「測試」會列出伺服器上的模型。", STATUS, (10, 84, 250, 28), shown],
        [128, "測試", TEST, (68, 116, 60, 15), button],
        [128, "儲存", c.IDOK, (134, 116, 60, 15), button | c.BS_DEFPUSHBUTTON],
        [128, "取消", c.IDCANCEL, (200, 116, 60, 15), button],
    ]
    try:
        # Sharp text on scaled screens, for this window only.
        ctypes.windll.user32.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
        handlers = {c.WM_INITDIALOG: on_init, c.WM_COMMAND: on_command, c.WM_CLOSE: on_close, WM_TESTED: on_tested}
        g.DialogBoxIndirect(g.GetModuleHandle(None), dialog, 0, handlers)
    except Exception:
        log.exception("OCR settings window failed")
    finally:
        _window = 0
        _lock.release()


def open_window() -> None:
    """Show the window without blocking the tray icon; a second click brings it back to the front."""
    if not _lock.acquire(blocking=False):
        if _window:
            _to_front(_window)
        return
    threading.Thread(target=_run, name="ocr-settings", daemon=True).start()
