from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
from contextvars import ContextVar
from dataclasses import asdict, dataclass, fields
from pathlib import Path
from typing import Any

from dotenv import load_dotenv

IS_FROZEN = bool(getattr(sys, "frozen", False))
if IS_FROZEN:
    if sys.platform == "darwin":
        # Writing inside a .app breaks its signature, and macOS may run it from a read-only copy.
        ROOT_DIR = Path.home() / "Library" / "Application Support" / "ToolmenOfficeAgent"
    elif Path(sys.executable).resolve().parent in Path(sys._MEIPASS).resolve().parents:
        ROOT_DIR = Path(sys.executable).resolve().parent  # folder build: keep data next to the exe
    else:
        # Single-file build: it unpacks to a temp folder and may be run from Downloads.
        ROOT_DIR = Path(os.environ["LOCALAPPDATA"]) / "ToolmenOfficeAgent"
    BUNDLE_DIR = Path(sys._MEIPASS)
else:
    ROOT_DIR = Path(__file__).resolve().parent.parent
    BUNDLE_DIR = ROOT_DIR

DATA_DIR = ROOT_DIR / "data"
UPLOADS_DIR = ROOT_DIR / "uploads"
WORKSPACE_DIR = ROOT_DIR / "workspace"
SKILLS_DIR = ROOT_DIR / "skills"
TEMPLATES_DIR = ROOT_DIR / "templates"
SESSIONS_DIR = DATA_DIR / "sessions"
SCREENSHOTS_DIR = DATA_DIR / "screenshots"
OCR_CACHE_DIR = DATA_DIR / "ocr_cache"
STATIC_DIR = BUNDLE_DIR / "static"
BUNDLED_SKILLS_DIR = BUNDLE_DIR / "skills"
CONFIG_FILE = DATA_DIR / "config.json"


def ensure_dirs() -> None:
    for d in (
        DATA_DIR,
        UPLOADS_DIR,
        WORKSPACE_DIR,
        SKILLS_DIR,
        TEMPLATES_DIR,
        SESSIONS_DIR,
        SCREENSHOTS_DIR,
        OCR_CACHE_DIR,
    ):
        d.mkdir(parents=True, exist_ok=True)
    if not IS_FROZEN:
        STATIC_DIR.mkdir(parents=True, exist_ok=True)
    else:
        if BUNDLED_SKILLS_DIR.exists() and not any(SKILLS_DIR.glob("*.md")):
            for src_file in BUNDLED_SKILLS_DIR.glob("*.md"):
                dst_file = SKILLS_DIR / src_file.name
                if not dst_file.exists():
                    shutil.copy2(src_file, dst_file)
        bundled_env = BUNDLE_DIR / ".env.example"
        if bundled_env.exists() and not (ROOT_DIR / ".env").exists() and not (ROOT_DIR / ".env.example").exists():
            shutil.copy2(bundled_env, ROOT_DIR / ".env.example")


@dataclass
class AppConfig:
    litellm_base_url: str = "http://localhost:4000/v1"
    litellm_api_key: str = ""
    chat_model: str = "gpt-4o"
    ocr_model: str = "chandra"
    ocr_base_url: str = ""
    ocr_api_key: str = ""
    ocr_concurrency: int = 4
    temperature: float = 0.2
    context_tokens: int = 32000
    thinking_effort: str = "none"
    allow_raw_com_exec: bool = False
    permission_mode: str = "auto"
    cross_app_edit: bool = False
    speech_model: str = ""
    speech_base_url: str = ""
    speech_api_key: str = ""
    instructions_word: str = ""
    instructions_powerpoint: str = ""
    instructions_excel: str = ""
    driver_mode: str = "auto"
    use_https: str = "auto"
    ssl_certfile: str = ""
    ssl_keyfile: str = ""
    web_search_provider: str = "duckduckgo"
    web_search_api_key: str = ""
    host: str = "127.0.0.1"
    port: int = 8765
    follow_mode: bool = True
    check_updates: bool = True
    memory_enabled: bool = True
    excel_change_log: bool = False
    theme: str = "dark"

    def effective_ocr_base_url(self) -> str:
        return (self.ocr_base_url or self.litellm_base_url).strip()

    def effective_ocr_api_key(self) -> str:
        return (self.ocr_api_key or self.litellm_api_key or "EMPTY").strip()

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _parse_bool(val: Any, default: bool = False) -> bool:
    if isinstance(val, bool):
        return val
    if val is None:
        return default
    return str(val).strip().lower() in ("1", "true", "yes", "on")


def _parse_float(val: Any, default: float) -> float:
    try:
        return float(val)
    except (TypeError, ValueError):
        return default


def _parse_int(val: Any, default: int) -> int:
    try:
        return int(val)
    except (TypeError, ValueError):
        return default


_ENV_MAP = {
    "litellm_base_url": "LITELLM_BASE_URL",
    "litellm_api_key": "LITELLM_API_KEY",
    "chat_model": "CHAT_MODEL",
    "ocr_model": "OCR_MODEL",
    "ocr_base_url": "OCR_BASE_URL",
    "ocr_api_key": "OCR_API_KEY",
    "ocr_concurrency": "OCR_CONCURRENCY",
    "temperature": "TEMPERATURE",
    "context_tokens": "CONTEXT_TOKENS",
    "thinking_effort": "THINKING_EFFORT",
    "allow_raw_com_exec": "ALLOW_RAW_COM_EXEC",
    "permission_mode": "PERMISSION_MODE",
    "cross_app_edit": "CROSS_APP_EDIT",
    "speech_model": "SPEECH_MODEL",
    "speech_base_url": "SPEECH_BASE_URL",
    "speech_api_key": "SPEECH_API_KEY",
    "driver_mode": "DRIVER_MODE",
    "use_https": "USE_HTTPS",
    "ssl_certfile": "SSL_CERTFILE",
    "ssl_keyfile": "SSL_KEYFILE",
    "web_search_provider": "WEB_SEARCH_PROVIDER",
    "web_search_api_key": "WEB_SEARCH_API_KEY",
    "host": "HOST",
    "port": "PORT",
    "check_updates": "CHECK_UPDATES",
    "memory_enabled": "MEMORY_ENABLED",
    "excel_change_log": "EXCEL_CHANGE_LOG",
}


def load_config() -> AppConfig:
    ensure_dirs()
    load_dotenv(ROOT_DIR / ".env", override=False)

    cfg = AppConfig()
    for field_name, env_name in _ENV_MAP.items():
        env_val = os.getenv(env_name)
        if env_val is not None and env_val != "":
            _set_typed(cfg, field_name, env_val)

    if CONFIG_FILE.exists():
        try:
            saved = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
            if isinstance(saved, dict):
                valid_fields = {f.name for f in fields(AppConfig)}
                for k, v in saved.items():
                    if k in valid_fields:
                        _set_typed(cfg, k, v)
        except Exception:
            pass

    return cfg


def _set_typed(cfg: AppConfig, key: str, value: Any) -> None:
    if key == "temperature":
        cfg.temperature = max(0.0, min(2.0, _parse_float(value, cfg.temperature)))
    elif key == "context_tokens":
        cfg.context_tokens = max(8000, min(2_000_000, _parse_int(value, cfg.context_tokens)))
    elif key == "port":
        cfg.port = _parse_int(value, cfg.port)
    elif key == "ocr_concurrency":
        cfg.ocr_concurrency = max(1, min(16, _parse_int(value, cfg.ocr_concurrency)))
    elif key == "driver_mode":
        d = str(value).strip().lower()
        if d in ("auto", "com", "officejs"):
            cfg.driver_mode = d
    elif key == "use_https":
        u = str(value).strip().lower()
        if u in ("auto", "true", "false"):
            cfg.use_https = u
    elif key in ("allow_raw_com_exec", "follow_mode", "cross_app_edit", "check_updates", "memory_enabled", "excel_change_log"):
        setattr(cfg, key, _parse_bool(value, getattr(cfg, key)))
    elif key == "permission_mode":
        m = str(value).strip().lower()
        if m in ("ask", "auto"):
            cfg.permission_mode = m
    elif key == "web_search_provider":
        p = str(value).strip().lower()
        if p in ("duckduckgo", "brave", "serper"):
            cfg.web_search_provider = p
    elif key == "thinking_effort":
        t = str(value).strip().lower()
        if t in ("none", "low", "medium", "high"):
            cfg.thinking_effort = t
    elif key == "theme":
        t = str(value).strip().lower()
        if t in ("dark", "light"):
            cfg.theme = t
    else:
        setattr(cfg, key, str(value).strip() if value is not None else "")


def save_config(partial: dict[str, Any]) -> AppConfig:
    ensure_dirs()
    cfg = load_config()
    valid_fields = {f.name for f in fields(AppConfig)}
    for k, v in partial.items():
        if k in valid_fields:
            _set_typed(cfg, k, v)
    # Store only what was set here, so everything else can still come from .env.
    try:
        saved = json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        saved = {}
    saved.update({k: getattr(cfg, k) for k in partial if k in valid_fields})
    CONFIG_FILE.write_text(
        json.dumps(saved, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return cfg


def resolve_ssl_files(cfg: AppConfig) -> tuple[str | None, str | None]:
    mode = (cfg.use_https or "auto").strip().lower()
    if mode == "false":
        return None, None

    if cfg.ssl_certfile and cfg.ssl_keyfile:
        cert = Path(cfg.ssl_certfile).expanduser()
        key = Path(cfg.ssl_keyfile).expanduser()
        if cert.exists() and key.exists():
            return str(cert), str(key)
        if mode == "true":
            raise FileNotFoundError(f"Configured SSL files not found: {cert}, {key}")

    dev_dir = Path.home() / ".office-addin-dev-certs"
    cert = dev_dir / "localhost.crt"
    key = dev_dir / "localhost.key"
    if cert.exists() and key.exists():
        return str(cert), str(key)

    if mode == "true":
        raise FileNotFoundError(
            f"HTTPS requested but dev certs not found at {dev_dir}. "
            "Run: npx office-addin-dev-certs install"
        )
    return None, None


def _is_within(path: Path, base: Path) -> bool:
    try:
        path.resolve().relative_to(base.resolve())
        return True
    except ValueError:
        return False


# On for calls that come in over MCP. The agent on the other side works in the user's project folders and can
# reach them without us, so sending it through uploads/ only makes it copy files around. The sidebar stays limited.
any_folder: ContextVar[bool] = ContextVar("any_folder", default=False)
# No macro formats: Office runs the macros of a file that a program opens.
_READABLE = {
    ".pptx", ".potx", ".docx", ".dotx", ".xlsx", ".csv", ".pdf",
    ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp", ".svg",
}  # fmt: skip


MCP_FOLDERS = "full paths on this computer, except Windows, Program Files and AppData (the Temp folder is fine)"


def is_open_folder(path: Path) -> bool:
    """Whether an MCP call may use this full path: a drive of this computer, outside system and program data."""
    if not any_folder.get() or not path.is_absolute() or str(path).startswith(("\\\\", "//")):
        return False  # a network address would send the user's Windows login to that server
    full = path.resolve()
    if _is_within(full, Path(tempfile.gettempdir())):
        return True
    closed = ("SystemRoot", "ProgramFiles", "ProgramFiles(x86)", "ProgramData", "APPDATA", "LOCALAPPDATA")
    return not any(_is_within(full, Path(os.environ[name])) for name in closed if os.environ.get(name))


def safe_resolve_path(
    user_path: str,
    base_dirs: tuple[Path, ...] = (UPLOADS_DIR, WORKSPACE_DIR),
    must_exist: bool = False,
    for_write: bool = False,
) -> Path:
    ensure_dirs()
    raw = (user_path or "").strip()
    if not raw:
        raise ValueError("Path cannot be empty")
    if "\x00" in raw:
        raise ValueError("Invalid null byte in path")

    p = Path(raw)
    if p.is_absolute():
        readable = not for_write and p.suffix.lower() in _READABLE and is_open_folder(p)
        resolved = p.resolve()
        if not readable and not any(_is_within(resolved, b) for b in base_dirs):
            if any_folder.get() and not for_write:
                raise ValueError(f"This file cannot be used: {raw}. Allowed are {MCP_FOLDERS}, of these types: {' '.join(sorted(_READABLE))}")
            allowed = ", ".join(str(b) for b in base_dirs)
            raise ValueError(f"Path outside allowed directories ({allowed}): {raw}")
        if must_exist and not resolved.exists():
            raise FileNotFoundError(f"File not found: {raw}")
        return resolved

    # Normalize forward/back slashes for relative paths like "uploads/a.pdf" or "workspace/b.md"
    rel_parts = Path(raw.replace("\\", "/")).parts
    if ".." in rel_parts:
        raise ValueError(f"Path traversal is not allowed: {raw}")

    if rel_parts and rel_parts[0].lower() in ("uploads", "workspace"):
        target_base = UPLOADS_DIR if rel_parts[0].lower() == "uploads" else WORKSPACE_DIR
        if target_base not in base_dirs:
            raise ValueError(f"Access to {rel_parts[0]}/ is not permitted here: {raw}")
        sub = Path(*rel_parts[1:]) if len(rel_parts) > 1 else Path(".")
        candidate = (target_base / sub).resolve()
        if not _is_within(candidate, target_base):
            raise ValueError(f"Path traversal detected: {raw}")
        if must_exist and not candidate.exists():
            raise FileNotFoundError(f"File not found: {raw}")
        return candidate

    if for_write:
        target_base = WORKSPACE_DIR if WORKSPACE_DIR in base_dirs else base_dirs[0]
        candidate = (target_base / raw.replace("\\", "/")).resolve()
        if not _is_within(candidate, target_base):
            raise ValueError(f"Path traversal detected: {raw}")
        return candidate

    for base in base_dirs:
        candidate = (base / raw.replace("\\", "/")).resolve()
        if not _is_within(candidate, base):
            raise ValueError(f"Path traversal detected: {raw}")
        if candidate.exists():
            return candidate

    if must_exist:
        raise FileNotFoundError(f"File not found in uploads/ or workspace/: {raw}")

    candidate = (base_dirs[0] / raw.replace("\\", "/")).resolve()
    if not _is_within(candidate, base_dirs[0]):
        raise ValueError(f"Path traversal detected: {raw}")
    return candidate
