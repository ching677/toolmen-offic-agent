"""System tray launcher. Entry point of the packaged ToolmenOfficeAgent.exe / .app."""

from __future__ import annotations

import argparse
import ctypes
import json
import logging
import logging.handlers
import os
import shutil
import subprocess
import sys
import threading
import time
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

import uvicorn
from PIL import Image

from src.config import (
    BUNDLE_DIR,
    DATA_DIR,
    IS_FROZEN,
    ROOT_DIR,
    STATIC_DIR,
    UPLOADS_DIR,
    WORKSPACE_DIR,
    ensure_dirs,
    load_config,
    resolve_ssl_files,
    save_config,
)

APP_NAME = "Toolmen Office Agent"
AUTOSTART_NAME = "ToolmenOfficeAgent"
RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"
SIDEBAR_KEY = r"Software\Microsoft\Office\16.0\WEF\Developer"
LOG_FILE = DATA_DIR / "app.log"

log = logging.getLogger("tray")
_mutex_handle: Any = None


def setup_logging() -> None:
    ensure_dirs()
    # A windowed exe has no stdout/stderr; libraries that write to them would crash.
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        handlers=[
            logging.handlers.RotatingFileHandler(
                LOG_FILE, maxBytes=2_000_000, backupCount=1, encoding="utf-8"
            )
        ],
        force=True,
    )


def build_base_url(host: str, port: int, https: bool) -> str:
    if https and host == "127.0.0.1":
        host = "localhost"  # the dev certificate is issued for localhost
    return f"{'https' if https else 'http'}://{host}:{port}"


def build_mcp_json(base_url: str) -> str:
    server = {"type": "http", "url": f"{base_url}/mcp"}
    return json.dumps({"mcpServers": {"toolmen-offic-agent": server}}, indent=2)


def is_first_instance(port: int) -> bool:
    global _mutex_handle
    if sys.platform != "win32":
        return True  # macOS already refuses to open the same .app twice
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.CreateMutexW.restype = ctypes.c_void_p
    _mutex_handle = kernel32.CreateMutexW(None, False, rf"Local\ToolmenOfficeAgent-{port}")
    return ctypes.get_last_error() != 183  # ERROR_ALREADY_EXISTS


def show_message(message: str, error: bool = False) -> None:
    if sys.platform == "win32":
        ctypes.windll.user32.MessageBoxW(None, message, APP_NAME, 0x10 if error else 0x40)


def copy_to_clipboard(text: str) -> None:
    if sys.platform == "win32":
        import win32clipboard

        for attempt in range(20):  # clipboard history and similar tools lock it for a moment
            try:
                win32clipboard.OpenClipboard()
                break
            except win32clipboard.error:
                if attempt == 19:
                    raise
                time.sleep(0.05)
        try:
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardText(text, win32clipboard.CF_UNICODETEXT)
        finally:
            win32clipboard.CloseClipboard()
    else:
        subprocess.run(["pbcopy"], input=text.encode("utf-8"), check=True)


def open_path(path: Path) -> None:
    if sys.platform == "win32":
        os.startfile(path)
    else:
        subprocess.Popen(["open", str(path)])


def autostart_command() -> str:
    exe = Path(sys.executable).resolve()
    if IS_FROZEN:
        return f'"{exe}" --quiet'
    return f'"{Path(sys.executable).with_name("pythonw.exe")}" "{Path(__file__).resolve()}" --quiet'


def is_autostart_enabled() -> bool:
    import winreg

    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY) as key:
            command = winreg.QueryValueEx(key, AUTOSTART_NAME)[0]
            return command.replace("--no-browser", "--quiet") == autostart_command()
    except OSError:
        return False


def set_autostart(enabled: bool) -> None:
    import winreg

    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, RUN_KEY) as key:
        if enabled:
            winreg.SetValueEx(key, AUTOSTART_NAME, 0, winreg.REG_SZ, autostart_command())
        else:
            try:
                winreg.DeleteValue(key, AUTOSTART_NAME)
            except FileNotFoundError:
                pass


def register_sidebar() -> None:
    """Tell Word, PowerPoint and Excel where the sidebar manifests are."""
    import winreg

    folder = ROOT_DIR / "manifests"
    if BUNDLE_DIR != ROOT_DIR:
        shutil.copytree(BUNDLE_DIR / "manifests", folder, dirs_exist_ok=True)
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, SIDEBAR_KEY) as key:
        for manifest in folder.glob("*.xml"):
            addin_id = ET.parse(manifest).getroot().findtext("{*}Id")
            winreg.SetValueEx(key, addin_id, 0, winreg.REG_SZ, str(manifest))


class ServerRunner:
    """Runs uvicorn in a thread so the tray can restart it in HTTP or HTTPS mode."""

    def __init__(self, host: str | None = None, port: int | None = None) -> None:
        self._host = host
        self._port = port
        self._server: uvicorn.Server | None = None
        self._thread: threading.Thread | None = None
        self.base_url = ""
        self.is_https = False

    def start(self, use_https: str | None = None) -> None:
        from src.server import app

        cfg = load_config()
        if use_https:
            cfg.use_https = use_https
        host, port = self._host or cfg.host, self._port or cfg.port
        cert, key = resolve_ssl_files(cfg)

        server = uvicorn.Server(
            uvicorn.Config(
                app,
                host=host,
                port=port,
                ssl_certfile=cert,
                ssl_keyfile=key,
                log_config=None,
                access_log=False,
                timeout_graceful_shutdown=3,  # open sidebars and chats must not block a restart
            )
        )
        thread = threading.Thread(target=server.run, name="uvicorn", daemon=True)
        thread.start()
        deadline = time.monotonic() + 30
        while not server.started:
            if not thread.is_alive() or time.monotonic() > deadline:
                server.should_exit = True
                raise RuntimeError(
                    f"無法在 {host}:{port} 啟動服務，這個 port 可能已被其他程式使用"
                    f"（例如另外執行的 run.py）。\n\n詳細記錄：{LOG_FILE}"
                )
            time.sleep(0.05)

        self._server, self._thread = server, thread
        self.is_https = bool(cert and key)
        self.base_url = build_base_url(host, port, self.is_https)
        log.info("Serving %s (MCP: %s/mcp)", self.base_url, self.base_url)

    def stop(self) -> None:
        if self._server and self._thread:
            self._server.should_exit = True
            self._thread.join(timeout=10)
        self._server = self._thread = None

    def switch(self, https: bool) -> None:
        mode = "true" if https else "false"
        cfg = load_config()
        cfg.use_https = mode
        resolve_ssl_files(cfg)  # raises before anything is stopped or saved if the cert is missing
        self.stop()
        self.start(mode)
        save_config({"use_https": mode})


def build_menu(runner: ServerRunner) -> Any:
    from pystray import Menu, MenuItem

    def action(func: Any) -> Any:
        """Run func(); show its return value, or its error, as a tray notification."""

        def handler(icon: Any, _item: Any) -> None:
            try:
                message = func()
            except Exception as exc:
                log.exception("Tray action failed")
                message = f"操作失敗：{exc}"
            icon.title = f"{APP_NAME}\n{runner.base_url}"
            icon.update_menu()
            if message:
                icon.notify(message, APP_NAME)

        return handler

    def copy(text: str) -> str:
        copy_to_clipboard(text)
        return "已複製到剪貼簿"

    def switch(https: bool) -> str:
        if runner.is_https != https:
            runner.switch(https)
        return f"目前網址：{runner.base_url}"

    def install_sidebar() -> str:
        try:
            switch(True)
        except FileNotFoundError:
            return "請先安裝 Node.js，再執行：npx office-addin-dev-certs install，完成後重試"
        register_sidebar()
        return "側邊欄已安裝。請重開 Office，到「插入 → 我的增益集」選擇 Toolmen Office Agent"

    def toggle_autostart() -> str:
        enable = not is_autostart_enabled()
        set_autostart(enable)
        return "已開啟開機自動啟動" if enable else "已關閉開機自動啟動"

    return Menu(
        MenuItem("複製 MCP 網址", action(lambda: copy(f"{runner.base_url}/mcp"))),
        MenuItem("複製 MCP JSON 設定", action(lambda: copy(build_mcp_json(runner.base_url)))),
        Menu.SEPARATOR,
        MenuItem(
            "HTTPS 模式（Office 側邊欄用）",
            action(lambda: switch(True)),
            checked=lambda _: runner.is_https,
            radio=True,
        ),
        MenuItem(
            "HTTP 模式（MCP 用）",
            action(lambda: switch(False)),
            checked=lambda _: not runner.is_https,
            radio=True,
        ),
        Menu.SEPARATOR,
        MenuItem("安裝 Office 側邊欄", action(install_sidebar), visible=sys.platform == "win32"),
        Menu.SEPARATOR,
        MenuItem("開啟 uploads 資料夾", action(lambda: open_path(UPLOADS_DIR))),
        MenuItem("開啟 workspace 資料夾", action(lambda: open_path(WORKSPACE_DIR))),
        MenuItem("查看記錄檔", action(lambda: open_path(LOG_FILE))),
        MenuItem(
            "開機自動啟動",
            action(toggle_autostart),
            checked=lambda _: is_autostart_enabled(),
            visible=sys.platform == "win32",
        ),
        Menu.SEPARATOR,
        MenuItem("結束", lambda icon, _item: icon.stop()),
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=f"{APP_NAME} system tray launcher")
    # --no-browser is what older versions wrote to the autostart entry.
    parser.add_argument("--quiet", "--no-browser", action="store_true", help="Start without a notification")
    parser.add_argument("--host", help="Bind host override")
    parser.add_argument("--port", type=int, help="Bind port override")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--https", action="store_const", const="true", dest="use_https")
    mode.add_argument("--http", action="store_const", const="false", dest="use_https")
    args = parser.parse_args()

    port = args.port or load_config().port
    if not is_first_instance(port):
        if not args.quiet:
            show_message("程式已經在執行，請看右下角系統匣的圖示。")
        return

    runner = ServerRunner(args.host, args.port)
    try:
        setup_logging()
        runner.start(args.use_https)

        import pystray

        image = Image.open(STATIC_DIR / "assets" / "app.png")
        icon = pystray.Icon(
            AUTOSTART_NAME, image, f"{APP_NAME}\n{runner.base_url}", menu=build_menu(runner)
        )

        def on_ready(icon: Any) -> None:
            icon.visible = True
            if not args.quiet:
                icon.notify(
                    "已在背景執行，請在 Word、PowerPoint 或 Excel 開啟側邊欄。\n"
                    "第一次使用：右鍵點這個圖示，選「安裝 Office 側邊欄」。",
                    APP_NAME,
                )

        icon.run(on_ready)
    except Exception as exc:
        log.exception("Fatal error")
        show_message(str(exc), error=True)
        sys.exit(1)
    finally:
        runner.stop()


if __name__ == "__main__":
    main()
