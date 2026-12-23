from __future__ import annotations

import asyncio
import ipaddress
import socket
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Any, AsyncIterator, Literal
from urllib.parse import urlsplit

from fastapi import FastAPI, File, HTTPException, Query, UploadFile, WebSocket, WebSocketDisconnect
from fastapi.responses import FileResponse, HTMLResponse, PlainTextResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from openai import AsyncOpenAI
from pydantic import BaseModel
from starlette.routing import Route

from . import __version__, assistant_tools, backup, connectors, goto
from .agent import answer_approval, is_running, request_stop, run_agent_turn
from .config import (
    SCREENSHOTS_DIR,
    STATIC_DIR,
    TEMPLATES_DIR,
    UPLOADS_DIR,
    WORKSPACE_DIR,
    ensure_dirs,
    load_config,
    safe_resolve_path,
    save_config,
)
from .driver import get_unified_office_status
from .mcp_mount import mcp_asgi_app, mcp_lifespan
from .office import places, selection, templates, word_review
from .office_js_bridge import office_js_bridge
from .scope import HOST_LABELS, resolve_document, same_document
from .storage import (
    clear_session,
    create_session,
    delete_session,
    delete_skill,
    export_session,
    get_session,
    list_sessions,
    list_skills,
    save_session,
    save_skill,
)
from .tool_registry import execute_tool_async
from .tools_common import list_files

ensure_dirs()
MAX_IMAGES = 4
MAX_AUDIO = 25 * 1024 * 1024  # the usual limit of transcription servers


@asynccontextmanager
async def _lifespan(_app: FastAPI) -> AsyncIterator[None]:
    async with mcp_lifespan():
        try:
            yield
        finally:
            await connectors.close()


app = FastAPI(title="toolmen-offic-agent", version=__version__, lifespan=_lifespan)


def _is_local_host(hostname: str | None) -> bool:
    """IP literals, localhost and this machine's name. Any other name may be DNS rebinding."""
    if not hostname:
        return False
    if hostname in ("localhost", socket.gethostname().lower()):
        return True
    try:
        ipaddress.ip_address(hostname)
        return True
    except ValueError:
        return False


class SameOriginOnly:
    """Stop websites open in the user's browser from calling this unauthenticated server.

    Without it any page could read the API key from /api/config or drive Office through /mcp.
    The web UI and the Office sidebars are same-origin; MCP clients send no Origin header.
    """

    def __init__(self, app: Any) -> None:
        self.app = app

    async def __call__(self, scope: Any, receive: Any, send: Any) -> None:
        if scope["type"] in ("http", "websocket"):
            headers = dict(scope["headers"])
            host = headers.get(b"host", b"").decode("latin-1").lower()
            origin = headers.get(b"origin", b"").decode("latin-1").lower()
            try:
                allowed = _is_local_host(urlsplit(f"//{host}").hostname) and (
                    not origin or urlsplit(origin).netloc == host
                )
            except ValueError:
                allowed = False
            if not allowed:
                if scope["type"] == "websocket":
                    await receive()
                    await send({"type": "websocket.close", "code": 1008})
                else:
                    await PlainTextResponse("Cross-origin request blocked", 403)(scope, receive, send)
                return
        await self.app(scope, receive, send)


app.add_middleware(SameOriginOnly)


# Route /mcp and /mcp/ directly into StreamableHTTPSessionManager (no 307 redirect).
app.router.routes.append(
    Route("/mcp", endpoint=mcp_asgi_app, methods=["GET", "POST", "DELETE"])
)
app.router.routes.append(
    Route("/mcp/", endpoint=mcp_asgi_app, methods=["GET", "POST", "DELETE"])
)

app.mount("/screenshots", StaticFiles(directory=str(SCREENSHOTS_DIR)), name="screenshots")
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


class ChatRequest(BaseModel):
    session_id: str | None = None
    message: str
    images: list[str] = []  # files in uploads/ to show the model
    host: str | None = None
    document_url: str = ""


class StopRequest(BaseModel):
    session_id: str


class SessionCreateRequest(BaseModel):
    name: str | None = None
    host: str | None = None
    document_url: str = ""


class SessionMoveRequest(BaseModel):
    host: str
    document_url: str = ""


class ConnectorRequest(BaseModel):
    setup: str
    name: str = ""
    token: str = ""


class ConnectorChange(BaseModel):
    enabled: bool | None = None  # None: connect again, signing in if needed


class ApprovalRequest(BaseModel):
    session_id: str
    call_id: str
    decision: Literal["once", "always", "deny"]
    note: str = ""


class GotoRequest(BaseModel):
    host: str
    document_url: str = ""
    target: str


class SelectionRequest(BaseModel):
    host: Literal["word", "powerpoint"]
    document_url: str = ""
    action: Literal["polish", "translate", "shorten", "formal"]


class TemplateRequest(BaseModel):
    host: Literal["word", "powerpoint"]
    name: str


class MemoryRequest(BaseModel):
    text: str


class RevisionRequest(BaseModel):
    document_url: str = ""
    action: Literal["accept", "reject", "goto"]
    indices: list[int] | None = None  # None means all


class RestoreRequest(BaseModel):
    backup_id: str


class SkillSaveRequest(BaseModel):
    name: str
    content: str


class TrackChangesRequest(BaseModel):
    enabled: bool


@app.get("/", response_class=HTMLResponse)
async def index(host: str = "") -> HTMLResponse:
    # The manifests open this page as /?host=word (or powerpoint, excel). There is no browser version.
    if host not in HOST_LABELS:
        return HTMLResponse(
            '<!DOCTYPE html><html lang="zh-Hant"><meta charset="UTF-8"><title>Toolmen Office Agent</title>'
            '<body style="font-family:sans-serif;margin:3em"><h2>Toolmen Office Agent 正在執行</h2>'
            "<p>請在 Word、PowerPoint 或 Excel 的「常用 → Open Agent」開啟側邊欄，或從 AI 工具透過 MCP 使用。</p>"
        )
    html_file = STATIC_DIR / "index.html"
    if not html_file.exists():
        return HTMLResponse("<h1>index.html missing</h1>", status_code=500)
    # Office caches scripts; after an update a stale driver would not match this page.
    version = int((STATIC_DIR / "officejs-driver.js").stat().st_mtime)
    html = html_file.read_text(encoding="utf-8")
    html = html.replace("officejs-driver.js", f"officejs-driver.js?v={version}", 1)
    return HTMLResponse(html.replace("{{VERSION}}", __version__))


@app.get("/commands.html", response_class=HTMLResponse)
async def commands_html() -> HTMLResponse:
    f = STATIC_DIR / "commands.html"
    if not f.exists():
        return HTMLResponse("<!DOCTYPE html><html><body></body></html>")
    return HTMLResponse(f.read_text(encoding="utf-8"))


# --- Office.js Dual-Driver WebSocket ---
@app.websocket("/ws/officejs")
async def ws_officejs(websocket: WebSocket) -> None:
    await websocket.accept()
    try:
        while True:
            payload = await websocket.receive_json()
            if not isinstance(payload, dict):
                continue
            if payload.get("type") == "hello":
                try:
                    host = office_js_bridge.register(websocket, payload)
                    await websocket.send_json({"type": "hello_ack", "host": host})
                except ValueError as exc:
                    await websocket.send_json({"type": "error", "error": str(exc)})
            else:
                office_js_bridge.handle_message(websocket, payload)
    except WebSocketDisconnect:
        pass
    finally:
        office_js_bridge.unregister(websocket)


# --- Office Live Status ---
@app.get("/api/office/status")
async def api_office_status() -> dict[str, Any]:
    return await get_unified_office_status(load_config())


async def _document(host: str, url: str) -> dict[str, str] | None:
    try:
        return await resolve_document(load_config(), host, url)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/api/office/document")
async def api_office_document(host: str = Query(...), url: str = Query("")) -> dict[str, Any]:
    return {"host": host, "doc": await _document(host, url)}


@app.post("/api/office/goto")
async def api_office_goto(body: GotoRequest) -> dict[str, Any]:
    doc = await _document(body.host, body.document_url)
    try:
        await asyncio.to_thread(goto.go, body.target, body.host, (doc["path"] or doc["name"]) if doc else None)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"無法跳到這個位置：{exc}") from exc
    return {"ok": True}


@app.get("/api/mentions")
async def api_mentions(host: Literal["word", "powerpoint", "excel"], url: str = Query("")) -> list[dict[str, str]]:
    """What "@" offers: parts of the open file, then uploaded and generated files."""
    files = [{"label": f["path"], "insert": f"@{f['path']}", "kind": "檔案"} for f in list_files("all")["files"][:200]]
    try:
        doc = await _document(host, url)
        parts = await asyncio.to_thread(places.listing, host, (doc["path"] or doc["name"]) if doc else None)
    except Exception:  # Office is busy or closed, or this is a Mac: files still work
        parts = []
    return parts + files


@app.post("/api/office/selection")
async def api_selection_message(body: SelectionRequest) -> dict[str, str]:
    """The chat message for a quick button: what to do, and the text selected right now."""
    doc = await _document(body.host, body.document_url)
    try:
        items = await asyncio.to_thread(selection.read, body.host, (doc["path"] or doc["name"]) if doc else None)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"讀不到選取的文字：{exc}") from exc
    if not items:
        raise HTTPException(status_code=409, detail="沒有選取文字，請先在檔案裡選一段文字")
    return {"message": selection.message(body.action, items)}


async def _word_revisions(document_url: str, **args: Any) -> dict[str, Any]:
    doc = await _document("word", document_url)
    if doc is None:
        raise HTTPException(status_code=409, detail="找不到目前開啟的檔案")
    args["doc_name"] = doc["path"] or doc["name"]
    try:
        if args["action"] == "goto":
            await asyncio.to_thread(word_review.goto_revision, args["indices"][0], args["doc_name"])
            return {"ok": True}
        return await asyncio.to_thread(word_review.HANDLERS["word_revisions"], **args)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/api/office/word/revisions")
async def api_list_revisions(url: str = Query("")) -> dict[str, Any]:
    return await _word_revisions(url, action="list")


@app.post("/api/office/word/revisions")
async def api_change_revisions(body: RevisionRequest) -> dict[str, Any]:
    if body.action == "goto" and not body.indices:
        raise HTTPException(status_code=400, detail="indices is empty")
    target = {"all": True} if body.indices is None else {"indices": body.indices}
    return await _word_revisions(body.document_url, action=body.action, **target)


@app.post("/api/office/word/track-changes")
async def api_word_track_changes(body: TrackChangesRequest) -> dict[str, Any]:
    import json

    res = await execute_tool_async("word_set_track_changes", {"enabled": body.enabled}, load_config())
    if res["is_error"]:
        raise HTTPException(status_code=400, detail=res["text"])
    return json.loads(res["text"])


# --- Config ---
@app.get("/api/config")
async def api_get_config() -> dict[str, Any]:
    return load_config().to_dict()


@app.post("/api/config")
async def api_save_config(payload: dict[str, Any]) -> dict[str, Any]:
    cfg = save_config(payload)
    return cfg.to_dict()


@app.post("/api/config/test")
async def api_test_config() -> dict[str, Any]:
    cfg = load_config()
    if not cfg.litellm_base_url:
        raise HTTPException(status_code=400, detail="LITELLM_BASE_URL is empty")
    try:
        client = AsyncOpenAI(
            base_url=cfg.litellm_base_url,
            api_key=cfg.litellm_api_key or "EMPTY",
            timeout=15.0,
        )
        models = await client.models.list()
        model_ids = [m.id for m in models.data[:200]]
        return {"ok": True, "models": model_ids, "count": len(models.data)}
    except Exception as exc:
        return {"ok": False, "error": f"{type(exc).__name__}: {exc}"}


@app.post("/api/transcribe")
async def api_transcribe(file: UploadFile = File(...)) -> dict[str, str]:
    cfg = load_config()
    if not cfg.speech_model:
        raise HTTPException(status_code=409, detail="還沒有設定語音模型")
    audio = await file.read(MAX_AUDIO + 1)
    if not audio or len(audio) > MAX_AUDIO:
        raise HTTPException(status_code=400, detail="錄音是空的或太長")
    client = AsyncOpenAI(
        base_url=cfg.speech_base_url or cfg.litellm_base_url,
        api_key=cfg.speech_api_key or cfg.litellm_api_key or "EMPTY",
        timeout=60.0,
    )
    try:
        # The prompt makes Whisper models write Traditional Chinese; it does not translate other languages.
        result = await client.audio.transcriptions.create(
            model=cfg.speech_model, file=(file.filename or "voice.webm", audio), prompt="以下是繁體中文的句子。"
        )
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"語音辨識失敗：{exc}"[:300]) from exc
    return {"text": result.text.strip()}


# --- Connectors ---
@app.get("/api/connectors")
async def api_connectors() -> list[dict[str, Any]]:
    return connectors.listing()


@app.post("/api/connectors")
async def api_add_connector(body: ConnectorRequest) -> list[dict[str, Any]]:
    try:
        return await connectors.add(body.setup, body.name, body.token)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.post("/api/connectors/{connector_id}")
async def api_change_connector(connector_id: str, body: ConnectorChange) -> dict[str, Any]:
    try:
        if body.enabled is None:
            return await connectors.connect(connector_id)
        return await connectors.change(connector_id, body.enabled)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail="找不到這個連接器") from exc


@app.delete("/api/connectors/{connector_id}")
async def api_remove_connector(connector_id: str) -> dict[str, bool]:
    try:
        await connectors.remove(connector_id)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail="找不到這個連接器") from exc
    return {"ok": True}


# --- Sessions ---
@app.get("/api/sessions")
async def api_list_sessions() -> list[dict[str, Any]]:
    return list_sessions()


@app.post("/api/sessions")
async def api_create_session(body: SessionCreateRequest | None = None) -> dict[str, Any]:
    if body is None:
        return create_session()
    doc = await _document(body.host, body.document_url) if body.host else None
    return create_session(body.name, body.host, doc)


@app.get("/api/sessions/{session_id}")
async def api_get_session(session_id: str) -> dict[str, Any]:
    try:
        return get_session(session_id)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.delete("/api/sessions/{session_id}")
async def api_delete_session(session_id: str) -> dict[str, Any]:
    try:
        ok = delete_session(session_id)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    if not ok:
        raise HTTPException(status_code=404, detail="Session not found")
    backup.delete_all(session_id)
    return {"deleted": True}


@app.post("/api/sessions/{session_id}/clear")
async def api_clear_session(session_id: str) -> dict[str, Any]:
    if is_running(session_id):  # its next save would bring the messages back
        raise HTTPException(status_code=409, detail="這個對話還在執行，請等它完成")
    try:
        session = clear_session(session_id)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    backup.delete_all(session_id)
    return session


@app.post("/api/sessions/{session_id}/restore")
async def api_restore(session_id: str, body: RestoreRequest) -> dict[str, Any]:
    """Return the chat's file to how it was before one of the AI's replies, or undo such a restore."""
    try:
        session = get_session(session_id)
    except (FileNotFoundError, ValueError) as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    if is_running(session_id):
        raise HTTPException(status_code=409, detail="這個對話還在執行，請等它完成")
    copies = [m.get("backup") for m in session["messages"]] + [session.get("undo_restore")]
    copies += [c for m in session["messages"] for c in m.get("other_backups", [])]
    copy = next((c for c in copies if c and c["id"] == body.backup_id), None)
    if copy is None or not session.get("host") or not session.get("doc"):
        raise HTTPException(status_code=404, detail="找不到這份備份")
    try:
        result = await asyncio.to_thread(backup.restore, session_id, session["host"], session["doc"], copy)
    except Exception as exc:
        raise HTTPException(status_code=409, detail=f"無法復原：{exc}") from exc
    if result["in_place"]:
        backup.mark_restored(session, body.backup_id, result["before"])
        backup.forget_missing(session)
        save_session(session)
    return {**result, "session": session}


@app.post("/api/sessions/{session_id}/export")
async def api_export_session(session_id: str) -> dict[str, str]:
    """Write the chat to workspace/ as Markdown. Office's sidebars cannot always download files."""
    try:
        session = get_session(session_id)
    except (FileNotFoundError, ValueError) as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    return {"path": export_session(session)}


@app.post("/api/sessions/{session_id}/move")
async def api_move_session(session_id: str, body: SessionMoveRequest) -> dict[str, Any]:
    """Attach a chat to the file a sidebar is in, e.g. after that file was renamed or moved."""
    doc = await _document(body.host, body.document_url)
    try:
        session = get_session(session_id)
    except (FileNotFoundError, ValueError) as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    if session.get("host") not in (None, body.host):
        raise HTTPException(status_code=400, detail="只能搬移同一種軟體的對話")
    if doc is None:
        raise HTTPException(status_code=409, detail="找不到目前開啟的檔案")
    if is_running(session_id):  # its final save would undo the move
        raise HTTPException(status_code=409, detail="這個對話還在執行，請等它完成")
    session["host"], session["doc"] = body.host, doc
    return save_session(session)


# --- Chat SSE ---
@app.post("/api/chat")
async def api_chat(body: ChatRequest) -> StreamingResponse:
    if not body.message.strip():
        raise HTTPException(status_code=400, detail="Message cannot be empty")
    # A sidebar says which file it is in; that decides what the chat may edit.
    doc = await _document(body.host, body.document_url) if body.host else None
    session = None
    if body.session_id:
        try:
            session = get_session(body.session_id)
        except FileNotFoundError:
            pass
    if session is not None and is_running(session["id"]):
        raise HTTPException(status_code=409, detail="這個對話還在執行，請等它完成")
    if session is None or (body.host and session.get("host") != body.host):
        session = create_session(host=body.host, doc=doc)
    elif body.host and doc and not same_document(session.get("doc"), doc):
        session["doc"] = doc  # the file was saved under another name
        save_session(session)

    cfg = load_config()
    return StreamingResponse(
        run_agent_turn(session, body.message, cfg, body.images[:MAX_IMAGES]),
        media_type="text/event-stream",
        headers={
            "Cache-Control": "no-cache",
            "Connection": "keep-alive",
            "X-Session-Id": session["id"],
        },
    )


@app.post("/api/chat/approve")
async def api_chat_approve(body: ApprovalRequest) -> dict[str, Any]:
    if not answer_approval(body.session_id, body.call_id, body.decision, body.note.strip()):
        raise HTTPException(status_code=409, detail="這項修改已經不在等待確認")
    return {"ok": True}


@app.post("/api/chat/stop")
async def api_chat_stop(body: StopRequest) -> dict[str, Any]:
    return {"stopped": request_stop(body.session_id)}


# --- Files ---
@app.get("/api/files")
async def api_list_files(folder: str = Query("all")) -> dict[str, Any]:
    return list_files(folder)


@app.post("/api/files/upload")
async def api_upload_file(file: UploadFile = File(...)) -> dict[str, Any]:
    ensure_dirs()
    safe_name = Path(file.filename or "upload.bin").name
    if not safe_name:
        raise HTTPException(status_code=400, detail="Invalid filename")
    dest = (UPLOADS_DIR / safe_name).resolve()
    if dest.parent != UPLOADS_DIR.resolve():
        raise HTTPException(status_code=400, detail="Invalid filename path")
    data = await file.read()
    dest.write_bytes(data)
    return {"name": safe_name, "path": f"uploads/{safe_name}", "size": len(data)}


@app.get("/api/files/download")
async def api_download_file(path: str = Query(...)) -> FileResponse:
    try:
        target = safe_resolve_path(path, base_dirs=(UPLOADS_DIR, WORKSPACE_DIR), must_exist=True)
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    return FileResponse(str(target), filename=target.name)


@app.delete("/api/files")
async def api_delete_file(path: str = Query(...)) -> dict[str, Any]:
    try:
        target = safe_resolve_path(path, base_dirs=(UPLOADS_DIR, WORKSPACE_DIR), must_exist=True)
    except (ValueError, FileNotFoundError) as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    target.unlink()
    return {"deleted": True, "path": path}


# --- Memory ---
@app.get("/api/memory")
async def api_memory() -> list[dict[str, str]]:
    return assistant_tools.notes()


@app.post("/api/memory")
async def api_add_memory(body: MemoryRequest) -> list[dict[str, str]]:
    try:
        assistant_tools.remember(body.text)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=f"沒有儲存：請控制在 {assistant_tools.MAX_NOTE_CHARS} 字、{assistant_tools.MAX_NOTES} 則以內") from exc
    return assistant_tools.notes()


@app.delete("/api/memory/{note_id}")
async def api_forget(note_id: str) -> list[dict[str, str]]:
    assistant_tools.forget(note_id)
    return assistant_tools.notes()


# --- Templates ---
@app.get("/api/templates")
async def api_list_templates(host: str = Query("")) -> list[dict[str, Any]]:
    return templates.listing(host or None)


@app.post("/api/templates")
async def api_add_template(file: UploadFile = File(...)) -> dict[str, Any]:
    ensure_dirs()
    name = Path((file.filename or "").replace("\\", "/")).name
    if Path(name).suffix.lower() not in {e for exts in templates.EXTENSIONS.values() for e in exts}:
        raise HTTPException(status_code=400, detail="範本只支援 .dotx、.docx、.potx、.pptx")
    data = await file.read()
    if not data.startswith(b"PK"):  # also what a password-protected file fails
        raise HTTPException(status_code=400, detail="這個檔案打不開，可能已損壞或有密碼保護")
    (TEMPLATES_DIR / name).write_bytes(data)
    return {"name": name, "size": len(data)}


@app.post("/api/templates/open")
async def api_new_from_template(body: TemplateRequest) -> dict[str, Any]:
    try:
        return await asyncio.to_thread(templates.new_file, body.host, body.name)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"無法用範本開新檔：{exc}") from exc


@app.delete("/api/templates")
async def api_delete_template(name: str = Query(...)) -> dict[str, bool]:
    try:
        templates.path_of(name).unlink()
    except (ValueError, OSError) as exc:
        raise HTTPException(status_code=404, detail="找不到這個範本，或它正在使用中") from exc
    return {"deleted": True}


# --- Skills ---
@app.get("/api/skills")
async def api_list_skills() -> list[dict[str, Any]]:
    return list_skills()


@app.post("/api/skills")
async def api_save_skill(body: SkillSaveRequest) -> dict[str, Any]:
    try:
        return save_skill(body.name, body.content)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.delete("/api/skills/{name}")
async def api_delete_skill(name: str) -> dict[str, Any]:
    try:
        ok = delete_skill(name)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc
    if not ok:
        raise HTTPException(status_code=404, detail="Skill not found")
    return {"deleted": True}
