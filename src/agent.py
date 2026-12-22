from __future__ import annotations

import asyncio
import base64
import io
import json
from typing import Any, AsyncIterator, Awaitable, TypeVar

from openai import AsyncOpenAI, BadRequestError
from PIL import Image, ImageOps

from . import assistant_tools, backup, connectors, deck
from .config import UPLOADS_DIR, AppConfig, load_config, safe_resolve_path
from .context import (
    SUMMARY_PROMPT,
    api_message,
    clean_summary,
    estimate_tokens,
    is_context_error,
    message_tokens,
    shrink_tool_results,
    split_point,
    transcript_chunks,
)
from .driver import effective_driver, get_unified_office_status
from .office import excel_log, templates
from .office_js_bridge import host_for_tool
from .permissions import approval, changes_file, describe
from .prompts import build_system_prompt
from .scope import bind_tool_call, describe_scope, other_file, scope_status, tools_for_host
from .storage import list_skills, save_session
from .tool_registry import execute_tool_async, tool_error
from .tools_common import list_files

MAX_TOOL_TURNS = 25
T = TypeVar("T")

# Active run cancellation events keyed by session_id
_ACTIVE_STOPS: dict[str, asyncio.Event] = {}


# Edits waiting for the user's answer, by session and tool call
_PENDING: dict[tuple[str, str], asyncio.Future[dict[str, Any]]] = {}


def answer_approval(session_id: str, call_id: str, decision: str, note: str = "") -> bool:
    waiting = _PENDING.get((session_id, call_id))
    if waiting is None or waiting.done():
        return False
    waiting.set_result({"decision": decision, "note": note})
    return True


def is_running(session_id: str) -> bool:
    return session_id in _ACTIVE_STOPS


def request_stop(session_id: str) -> bool:
    ev = _ACTIVE_STOPS.get(session_id)
    if ev is None:
        return False
    ev.set()
    return True


def _sse(event: str, data: dict[str, Any]) -> str:
    return f"event: {event}\ndata: {json.dumps(data, ensure_ascii=False)}\n\n"


class _Stopped(Exception):
    pass


async def _unless_stopped(awaitable: Awaitable[T], stop: asyncio.Event) -> T:
    """Wait for the model, but give up at once when the user presses Stop."""
    task, stopped = asyncio.ensure_future(awaitable), asyncio.ensure_future(stop.wait())
    try:
        await asyncio.wait({task, stopped}, return_when=asyncio.FIRST_COMPLETED)
        if stop.is_set():
            raise _Stopped
        return task.result()
    finally:
        for t in (task, stopped):
            if not t.done():
                t.cancel()


async def _summarise(
    client: AsyncOpenAI, cfg: AppConfig, session: dict[str, Any], cut: int, limit: int, stop: asyncio.Event
) -> tuple[int, int]:
    """Fold messages up to `cut` into the session's summary. Returns the tokens used."""
    old = session.get("summary") or {"text": "", "upto": 0}
    text, used_in, used_out = old["text"], 0, 0
    for chunk in transcript_chunks(session["messages"][old["upto"] : cut], limit // 2):
        prompt = (f"<summary_so_far>\n{text}\n</summary_so_far>\n\n" if text else "") + f"<chat>\n{chunk}\n</chat>"
        res = await _unless_stopped(
            client.chat.completions.create(
                model=cfg.chat_model,
                messages=[{"role": "system", "content": SUMMARY_PROMPT}, {"role": "user", "content": prompt}],
                temperature=cfg.temperature,
            ),
            stop,
        )
        text = clean_summary(res.choices[0].message.content)
        if not text:
            raise RuntimeError("the model returned an empty summary")
        if res.usage:
            used_in += res.usage.prompt_tokens or 0
            used_out += res.usage.completion_tokens or 0
    session["summary"] = {"text": text, "upto": cut}
    save_session(session)
    return used_in, used_out


async def _back_up_other(session_id: str, record: dict[str, Any], app: str, file: dict[str, str]) -> None:
    """Copy another app's file once per reply, before its first change."""
    copies = record.setdefault("other_backups", [])
    if any(c["host"] == app and (c["path"] or c["name"]) == (file["path"] or file["name"]) for c in copies):
        return
    try:
        copies.append({**await asyncio.to_thread(backup.snapshot, session_id, app, file), "host": app})
    except Exception as exc:
        record["backup_error"] = str(exc)[:200] or type(exc).__name__


def _image_block(path: str) -> dict[str, Any]:
    """An uploaded picture for the model, scaled down: phone photos would fill a small context."""
    file = safe_resolve_path(path, base_dirs=(UPLOADS_DIR,), must_exist=True)
    with Image.open(file) as original:
        image = ImageOps.exif_transpose(original).convert("RGBA")
    image.thumbnail((1600, 1600))
    flat = Image.new("RGB", image.size, "white")
    flat.paste(image, mask=image.getchannel("A"))
    out = io.BytesIO()
    flat.save(out, "JPEG", quality=88)
    return {"type": "image_url", "image_url": {"url": "data:image/jpeg;base64," + base64.b64encode(out.getvalue()).decode()}}


async def _log_excel_changes(session: dict[str, Any], record: dict[str, Any], request: str) -> None:
    """One row per change of this reply in the workbook's own log sheet, when the user wants that."""
    doc = session.get("doc") or {}
    rows = []
    for tc in record["tool_calls"]:
        name, args = tc["name"], tc["arguments"]
        if tc["is_error"] or host_for_tool(name, args) != "excel":  # refused, failed or another app's
            continue
        if backup.edits_document(name, bind_tool_call(name, args, "excel", doc), "excel", doc):
            card = describe(name, args)
            rows.append((request, "\n".join([card["title"], *card["lines"]])))
    if rows:
        await asyncio.to_thread(excel_log.append, rows, doc.get("path") or doc.get("name"))


async def run_agent_turn(
    session: dict[str, Any],
    user_message: str,
    config: AppConfig | None = None,
    images: list[str] | None = None,
) -> AsyncIterator[str]:
    cfg = config or load_config()
    session_id = session["id"]
    host, doc = session.get("host"), session.get("doc")
    if not cfg.litellm_base_url or not cfg.chat_model:
        yield _sse("error", {"message": "Please configure LiteLLM Base URL and Chat Model in Settings."})
        return

    tools = tools_for_host(host, cfg) + connectors.schemas()
    stop_event = asyncio.Event()
    _ACTIVE_STOPS[session_id] = stop_event
    # Saved after every step, so whatever cuts the turn short, the next one knows what was done.
    record: dict[str, Any] = {
        "role": "assistant",
        "content": "",
        "thinking": "",
        "tool_calls": [],
        "images": [],
        "incomplete": {"reason": "interrupted"},
    }
    turn_input = turn_output = 0

    try:
        messages = session.setdefault("messages", [])
        messages.append({"role": "user", "content": user_message, **({"images": images} if images else {})})
        if session.get("name") in ("New Chat", "", None):
            session["name"] = user_message.strip().replace("\n", " ")[:36] or "New Chat"
        session.pop("undo_restore", None)
        asked = len(messages)
        messages.append(record)
        save_session(session)
        picture_blocks = [await asyncio.to_thread(_image_block, p) for p in images or []]

        try:
            office_status = await get_unified_office_status(cfg)
        except Exception as exc:
            office_status = {"error": str(exc)}
        if host:
            office_status = scope_status(office_status, host, doc, cfg.cross_app_edit)
        system_prompt = build_system_prompt(
            [s for s in list_skills() if not host or s["app"] in ("", host)],
            office_status,
            list_files("all").get("files", []),
            getattr(cfg, f"instructions_{host}", "") if host else "",
            templates.listing(None if cfg.cross_app_edit else host) if effective_driver(cfg) == "com" else [],
            assistant_tools.notes() if cfg.memory_enabled else [],
            user_message,
        )
        if host:
            system_prompt += "\n\n" + describe_scope(host, doc, cfg.cross_app_edit)

        client = AsyncOpenAI(
            base_url=cfg.litellm_base_url,
            api_key=cfg.litellm_api_key or "EMPTY",
            timeout=180.0,
        )
        limit = cfg.context_tokens
        tools_size = estimate_tokens(json.dumps(tools, ensure_ascii=False))

        def history() -> list[dict[str, Any]]:
            summary, system = session.get("summary"), system_prompt
            if summary:
                system += (
                    "\n\n## Summary of the Earlier Conversation\n(Files may have changed since; read before editing.)\n"
                    + summary["text"]
                )
            kept = messages[summary["upto"] if summary else 0 : asked]
            out = [{"role": "system", "content": system}, *map(api_message, kept)]
            if picture_blocks:  # only with the message they came with; later messages just name the files
                out[-1]["content"] = [{"type": "text", "text": out[-1]["content"]}, *picture_blocks]
            return out

        def size(msgs: list[dict[str, Any]]) -> int:
            return tools_size + sum(map(message_tokens, msgs))

        def cut_point() -> int | None:
            start = (session.get("summary") or {"upto": 0})["upto"]
            cut = split_point(messages[:asked], start, limit // 5)
            return cut if cut > start else None

        past = history()
        steps: list[dict[str, Any]] = []  # this turn's tool calls and results
        if size(past) > limit * 0.7 and (cut := cut_point()) is not None:
            yield _sse("notice", {"message": "對話較長，正在整理先前的內容…"})
            try:
                used = await _summarise(client, cfg, session, cut, limit, stop_event)
                turn_input, turn_output = turn_input + used[0], turn_output + used[1]
                past = history()
            except _Stopped:
                raise
            except Exception as exc:  # the full history may still fit
                yield _sse("notice", {"message": f"無法整理先前的內容，改用完整對話（{type(exc).__name__}）"})

        kwargs: dict[str, Any] = {
            "model": cfg.chat_model,
            "tools": tools,
            "tool_choice": "auto",
            "temperature": cfg.temperature,
            "stream": True,
            "stream_options": {"include_usage": True},
        }
        if cfg.thinking_effort and cfg.thinking_effort != "none":
            kwargs["reasoning_effort"] = cfg.thinking_effort

        for turn in range(MAX_TOOL_TURNS):
            context_retries = 0
            while True:
                shrink_tool_results(steps, int(limit * 0.85) - size(past))
                try:
                    stream = await _unless_stopped(
                        client.chat.completions.create(messages=past + steps, **kwargs), stop_event
                    )
                    break
                except BadRequestError as exc:
                    err_txt = str(exc).lower()
                    if is_context_error(exc):
                        if context_retries == 2:
                            raise RuntimeError(
                                "內容超過模型的上下文上限。請到 Settings 把「模型上下文長度」改成模型實際的大小，"
                                "或分段處理文件。"
                            ) from exc
                        context_retries += 1
                        limit = int(min(limit, size(past + steps)) * 0.6)
                        yield _sse("notice", {"message": "超過模型上限，正在縮短內容後重試…"})
                        if (cut := cut_point()) is not None:
                            used = await _summarise(client, cfg, session, cut, limit, stop_event)
                            turn_input, turn_output = turn_input + used[0], turn_output + used[1]
                            past = history()
                        continue
                    # Drop what this model or provider does not accept, then try again.
                    retried = False
                    for option in ("reasoning_effort", "stream_options"):
                        if option in err_txt and kwargs.pop(option, None) is not None:
                            retried = True
                    if ("image" in err_txt or "vision" in err_txt or "content" in err_txt) and _strip_image_messages(past + steps):
                        picture_blocks.clear()
                        yield _sse("thinking", {"delta": "\n[Note: selected chat model rejected image input; continuing text-only.]\n"})
                        retried = True
                    if not retried:
                        raise

            text_parts: list[str] = []
            tc_acc: dict[int, dict[str, str]] = {}
            finish_reason = None
            chunks = aiter(stream)

            while (chunk := await _unless_stopped(anext(chunks, None), stop_event)) is not None:
                if getattr(chunk, "usage", None):
                    turn_input += int(getattr(chunk.usage, "prompt_tokens", 0) or 0)
                    turn_output += int(getattr(chunk.usage, "completion_tokens", 0) or 0)
                if not chunk.choices:
                    continue
                finish_reason = getattr(chunk.choices[0], "finish_reason", None) or finish_reason
                delta = chunk.choices[0].delta

                reasoning = getattr(delta, "reasoning_content", None) or getattr(delta, "reasoning", None)
                if reasoning:
                    record["thinking"] += reasoning
                    yield _sse("thinking", {"delta": reasoning})

                if delta.content:
                    text_parts.append(delta.content)
                    record["content"] += delta.content
                    yield _sse("text", {"delta": delta.content})

                if delta.tool_calls:
                    for tc in delta.tool_calls:
                        idx = tc.index
                        slot = tc_acc.setdefault(idx, {"id": "", "name": "", "arguments": ""})
                        if tc.id:
                            slot["id"] = tc.id
                        if tc.function and tc.function.name:
                            slot["name"] += tc.function.name
                        if tc.function and tc.function.arguments:
                            slot["arguments"] += tc.function.arguments

            if not tc_acc:
                if finish_reason == "length":
                    record["incomplete"] = {"reason": "length"}
                else:
                    del record["incomplete"]
                break

            calls = []
            for i, idx in enumerate(sorted(tc_acc)):
                tc, bad_json = tc_acc[idx], False
                try:
                    args = json.loads(tc["arguments"] or "{}")
                    bad_json = not isinstance(args, dict)
                except json.JSONDecodeError:
                    bad_json = True
                # Broken arguments must not go back to the model or run with half of what it meant.
                calls.append((tc["id"] or f"call_{turn}_{i}", tc["name"], {} if bad_json else args, bad_json))
            steps.append(
                {
                    "role": "assistant",
                    "content": "".join(text_parts) or None,
                    "tool_calls": [
                        {
                            "id": call_id,
                            "type": "function",
                            "function": {"name": name, "arguments": json.dumps(args, ensure_ascii=False)},
                        }
                        for call_id, name, args, _ in calls
                    ],
                }
            )

            pending_images: list[tuple[str, dict[str, Any]]] = []
            for call_id, tool_name, args, bad_json in calls:
                if stop_event.is_set():
                    raise _Stopped
                yield _sse("tool_start", {"id": call_id, "name": tool_name, "arguments": args})
                entry: dict[str, Any] = {
                    "id": call_id,
                    "name": tool_name,
                    "arguments": args,
                    "result": "(interrupted; it may or may not have been applied)",
                    "is_error": True,
                    "images": [],
                }
                record["tool_calls"].append(entry)
                try:
                    if bad_json:
                        raise ValueError(
                            "The tool arguments were not valid JSON, probably cut off. Nothing was run. "
                            "Send them again, in smaller steps if they are long."
                        )
                    bound_args = bind_tool_call(tool_name, args, host, doc, cfg.cross_app_edit)
                    card = approval(tool_name, bound_args, host, session, ask=cfg.permission_mode == "ask")
                    if card:
                        entry["result"] = "(waiting for the user's approval; not run)"
                        waiting = _PENDING[session_id, call_id] = asyncio.get_running_loop().create_future()
                        try:
                            yield _sse("approval", {**card, "id": call_id})
                            answer = await _unless_stopped(waiting, stop_event)
                        finally:
                            _PENDING.pop((session_id, call_id), None)
                        if answer["decision"] == "deny":
                            raise PermissionError(
                                "The user declined this change, so nothing was changed. Do not try it again in another way."
                                + (f" They said: {answer['note']}" if answer["note"] else " Ask what they would like instead.")
                            )
                        if answer["decision"] == "always" and not card["risk"]:
                            session.setdefault("allowed", []).append(card["key"])
                        entry["result"] = "(interrupted; it may or may not have been applied)"
                except (PermissionError, ValueError) as exc:
                    res = tool_error(str(exc))
                else:
                    if (
                        host
                        and doc
                        and not record.keys() & {"backup", "backup_error"}
                        and effective_driver(cfg) == "com"
                        and backup.edits_document(tool_name, bound_args, host, doc)
                    ):
                        try:
                            record["backup"] = await asyncio.to_thread(backup.snapshot, session_id, host, doc)
                            backup.forget_missing(session)
                        except Exception as exc:
                            record["backup_error"] = str(exc)[:200] or type(exc).__name__
                    if effective_driver(cfg) == "com" and changes_file(tool_name, bound_args):
                        if other := other_file(tool_name, bound_args, host):
                            await _back_up_other(session_id, record, *other)
                            backup.forget_missing(session)
                    save_session(session)
                    if connectors.owner(tool_name):
                        res = await _unless_stopped(connectors.call(tool_name, bound_args), stop_event)
                    elif tool_name in assistant_tools.HANDLERS:
                        try:
                            result = assistant_tools.HANDLERS[tool_name](**bound_args)
                            res = {"text": json.dumps(result, ensure_ascii=False), "images": [], "is_error": False}
                        except (TypeError, ValueError, OSError) as exc:
                            res = tool_error(str(exc))
                    elif tool_name == "ppt_build_slides":
                        yield _sse("notice", {"message": f"正在同時製作 {len(bound_args.get('slides') or [])} 張投影片…"})
                        try:
                            result, used_in, used_out = await _unless_stopped(
                                deck.build(client, cfg, **bound_args), stop_event
                            )
                            turn_input, turn_output = turn_input + used_in, turn_output + used_out
                            text = json.dumps(result, ensure_ascii=False)
                            res = {"text": text, "images": [], "is_error": False}
                        except _Stopped:
                            raise
                        except Exception as exc:
                            res = tool_error(f"{type(exc).__name__}: {exc}")
                    else:
                        res = await execute_tool_async(
                            tool_name, bound_args, cfg, document=(doc or {}).get("path", "")
                        )

                img_urls = [img["url"] for img in res["images"] if img.get("url")]
                entry.update(result=res["text"][:4000], is_error=res["is_error"], images=img_urls)
                record["images"].extend(img_urls)
                save_session(session)

                yield _sse(
                    "tool_end",
                    {
                        "id": call_id,
                        "name": tool_name,
                        "result": res["text"][:4000],
                        "is_error": res["is_error"],
                        "images": img_urls,
                    },
                )

                steps.append({"role": "tool", "tool_call_id": call_id, "content": res["text"]})
                for img in res["images"]:
                    pending_images.append((tool_name, img))

            if pending_images:
                blocks: list[dict[str, Any]] = [
                    {
                        "type": "text",
                        "text": "Visual verification screenshots returned by the previous tool call(s):",
                    }
                ]
                for tname, img in pending_images[:4]:
                    blocks.append({"type": "text", "text": f"[{tname}]"})
                    blocks.append(
                        {
                            "type": "image_url",
                            "image_url": {"url": f"data:{img['mime_type']};base64,{img['base64']}"},
                        }
                    )
                steps.append({"role": "user", "content": blocks})
        else:
            record["incomplete"] = {"reason": "limit"}

    except _Stopped:
        record["incomplete"] = {"reason": "stopped"}
    except Exception as exc:
        message = f"{type(exc).__name__}: {exc}"
        record["incomplete"] = {"reason": "error", "message": message[:500]}
        yield _sse("error", {"message": message})
    finally:
        # Also reached when the sidebar closes in the middle of a turn.
        stats = session.setdefault("stats", {})
        stats["input_tokens"] = stats.get("input_tokens", 0) + turn_input
        stats["output_tokens"] = stats.get("output_tokens", 0) + turn_output
        save_session(session)
        if _ACTIVE_STOPS.get(session_id) is stop_event:
            del _ACTIVE_STOPS[session_id]

    if host == "excel" and cfg.excel_change_log and effective_driver(cfg) == "com":
        try:
            await _log_excel_changes(session, record, user_message)
        except Exception as exc:
            yield _sse("notice", {"message": f"修改紀錄沒有寫入：{exc}"[:200]})

    yield _sse(
        "usage",
        {
            "input_tokens": turn_input,
            "output_tokens": turn_output,
            "total_input_tokens": stats["input_tokens"],
            "total_output_tokens": stats["output_tokens"],
        },
    )
    yield _sse("done", {"session_id": session_id, "session_name": session["name"]})


def _strip_image_messages(messages: list[dict[str, Any]]) -> bool:
    removed = False
    for m in messages:
        content = m.get("content")
        if isinstance(content, list):
            text_only = " ".join(b.get("text", "") for b in content if isinstance(b, dict) and b.get("type") == "text")
            m["content"] = text_only or "(image omitted)"
            removed = True
    return removed
