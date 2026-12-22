from __future__ import annotations

import asyncio
import json
from typing import Any, AsyncIterator

from openai import AsyncOpenAI, BadRequestError

from .config import AppConfig, load_config
from .driver import get_unified_office_status
from .prompts import build_system_prompt
from .scope import bind_tool_call, describe_scope, scope_status, tools_for_host
from .storage import list_skills, save_session
from .tool_registry import execute_tool_async, tool_error
from .tools_common import list_files

MAX_TOOL_TURNS = 25

# Active run cancellation events keyed by session_id
_ACTIVE_STOPS: dict[str, asyncio.Event] = {}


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


def _build_api_messages(session: dict[str, Any], system_prompt: str) -> list[dict[str, Any]]:
    msgs: list[dict[str, Any]] = [{"role": "system", "content": system_prompt}]
    for m in session.get("messages", []):
        role = m.get("role")
        if role == "user":
            msgs.append({"role": "user", "content": m.get("content", "")})
        elif role == "assistant":
            text = m.get("content", "")
            tool_calls = m.get("tool_calls", [])
            if tool_calls:
                # Reconstruct concise summary of prior tool activity so history stays compact
                # and strictly valid across all OpenAI-compatible providers.
                summary_lines = []
                for tc in tool_calls:
                    tname = tc.get("name", "tool")
                    res_preview = str(tc.get("result", ""))[:500]
                    summary_lines.append(f"[Tool {tname} -> {res_preview}]")
                combined = (text + "\n\n" if text else "") + "\n".join(summary_lines)
                msgs.append({"role": "assistant", "content": combined})
            else:
                msgs.append({"role": "assistant", "content": text})
    return msgs


async def run_agent_turn(
    session: dict[str, Any],
    user_message: str,
    config: AppConfig | None = None,
) -> AsyncIterator[str]:
    cfg = config or load_config()
    session_id = session["id"]
    host, doc = session.get("host"), session.get("doc")
    tools = tools_for_host(host)
    stop_event = asyncio.Event()
    _ACTIVE_STOPS[session_id] = stop_event

    try:
        if not cfg.litellm_base_url or not cfg.chat_model:
            yield _sse("error", {"message": "Please configure LiteLLM Base URL and Chat Model in Settings."})
            return

        # Append user message and auto-name new session
        session.setdefault("messages", []).append({"role": "user", "content": user_message})
        if session.get("name") in ("New Chat", "", None):
            session["name"] = user_message.strip().replace("\n", " ")[:36] or "New Chat"
        save_session(session)

        try:
            office_status = await get_unified_office_status(cfg)
        except Exception as exc:
            office_status = {"error": str(exc)}

        files_info = list_files("all").get("files", [])
        skills = list_skills()
        if host:
            office_status = scope_status(office_status, host, doc)
        system_prompt = build_system_prompt(skills, office_status, files_info)
        if host:
            system_prompt += "\n\n" + describe_scope(host, doc)
        api_messages = _build_api_messages(session, system_prompt)

        client = AsyncOpenAI(
            base_url=cfg.litellm_base_url,
            api_key=cfg.litellm_api_key or "EMPTY",
            timeout=180.0,
        )

        assistant_record: dict[str, Any] = {
            "role": "assistant",
            "content": "",
            "thinking": "",
            "tool_calls": [],
            "images": [],
        }
        session.setdefault("stats", {"input_tokens": 0, "output_tokens": 0})
        turn_input = 0
        turn_output = 0

        for turn in range(MAX_TOOL_TURNS):
            if stop_event.is_set():
                yield _sse("text", {"delta": "\n\n[Stopped by user]"})
                assistant_record["content"] += "\n\n[Stopped by user]"
                break

            kwargs: dict[str, Any] = {
                "model": cfg.chat_model,
                "messages": api_messages,
                "tools": tools,
                "tool_choice": "auto",
                "temperature": cfg.temperature,
                "stream": True,
                "stream_options": {"include_usage": True},
            }
            if cfg.thinking_effort and cfg.thinking_effort != "none":
                kwargs["reasoning_effort"] = cfg.thinking_effort

            stream = None
            try:
                stream = await client.chat.completions.create(**kwargs)
            except BadRequestError as exc:
                err_txt = str(exc).lower()
                # Fallback if model/provider rejects stream_options, reasoning_effort, or image blocks
                retried = False
                if "reasoning_effort" in err_txt and "reasoning_effort" in kwargs:
                    kwargs.pop("reasoning_effort", None)
                    retried = True
                if "stream_options" in err_txt and "stream_options" in kwargs:
                    kwargs.pop("stream_options", None)
                    retried = True
                if ("image" in err_txt or "vision" in err_txt or "content" in err_txt) and _strip_image_messages(api_messages):
                    yield _sse("thinking", {"delta": "\n[Note: selected chat model rejected image input; continuing text-only.]\n"})
                    retried = True
                if retried:
                    stream = await client.chat.completions.create(**kwargs)
                else:
                    raise

            text_parts: list[str] = []
            thinking_parts: list[str] = []
            tc_acc: dict[int, dict[str, str]] = {}

            async for chunk in stream:
                if stop_event.is_set():
                    break
                if getattr(chunk, "usage", None):
                    turn_input += int(getattr(chunk.usage, "prompt_tokens", 0) or 0)
                    turn_output += int(getattr(chunk.usage, "completion_tokens", 0) or 0)
                if not chunk.choices:
                    continue
                delta = chunk.choices[0].delta

                reasoning = getattr(delta, "reasoning_content", None) or getattr(delta, "reasoning", None)
                if reasoning:
                    thinking_parts.append(reasoning)
                    assistant_record["thinking"] += reasoning
                    yield _sse("thinking", {"delta": reasoning})

                if delta.content:
                    text_parts.append(delta.content)
                    assistant_record["content"] += delta.content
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

            if not tc_acc or stop_event.is_set():
                break

            ordered_tcs = [tc_acc[i] for i in sorted(tc_acc.keys())]
            assistant_api_msg: dict[str, Any] = {
                "role": "assistant",
                "content": "".join(text_parts) or None,
                "tool_calls": [
                    {
                        "id": tc["id"] or f"call_{turn}_{i}",
                        "type": "function",
                        "function": {"name": tc["name"], "arguments": tc["arguments"] or "{}"},
                    }
                    for i, tc in enumerate(ordered_tcs)
                ],
            }
            api_messages.append(assistant_api_msg)

            pending_images: list[tuple[str, dict[str, Any]]] = []
            for i, tc in enumerate(ordered_tcs):
                if stop_event.is_set():
                    break
                call_id = tc["id"] or f"call_{turn}_{i}"
                tool_name = tc["name"]
                try:
                    args = json.loads(tc["arguments"]) if tc["arguments"] else {}
                except json.JSONDecodeError:
                    args = {}

                yield _sse("tool_start", {"id": call_id, "name": tool_name, "arguments": args})
                try:
                    bound_args = bind_tool_call(tool_name, args, host, doc)
                except PermissionError as exc:
                    res = tool_error(str(exc))
                else:
                    res = await execute_tool_async(
                        tool_name, bound_args, cfg, document=(doc or {}).get("path", "")
                    )

                img_urls = [img["url"] for img in res["images"] if img.get("url")]
                assistant_record["tool_calls"].append(
                    {
                        "id": call_id,
                        "name": tool_name,
                        "arguments": args,
                        "result": res["text"][:4000],
                        "is_error": res["is_error"],
                        "images": img_urls,
                    }
                )
                for u in img_urls:
                    assistant_record["images"].append(u)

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

                api_messages.append(
                    {
                        "role": "tool",
                        "tool_call_id": call_id,
                        "content": res["text"],
                    }
                )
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
                api_messages.append({"role": "user", "content": blocks})

        session["stats"]["input_tokens"] = session["stats"].get("input_tokens", 0) + turn_input
        session["stats"]["output_tokens"] = session["stats"].get("output_tokens", 0) + turn_output
        session["messages"].append(assistant_record)
        save_session(session)

        yield _sse(
            "usage",
            {
                "input_tokens": turn_input,
                "output_tokens": turn_output,
                "total_input_tokens": session["stats"]["input_tokens"],
                "total_output_tokens": session["stats"]["output_tokens"],
            },
        )
        yield _sse("done", {"session_id": session_id, "session_name": session["name"]})

    except Exception as exc:
        yield _sse("error", {"message": f"{type(exc).__name__}: {exc}"})
    finally:
        _ACTIVE_STOPS.pop(session_id, None)


def _strip_image_messages(messages: list[dict[str, Any]]) -> bool:
    removed = False
    for m in messages:
        content = m.get("content")
        if isinstance(content, list):
            text_only = " ".join(b.get("text", "") for b in content if isinstance(b, dict) and b.get("type") == "text")
            m["content"] = text_only or "(image omitted)"
            removed = True
    return removed
