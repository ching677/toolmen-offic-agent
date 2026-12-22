"""Write several slides at once: one model call per slide, then add them to the deck in order."""

from __future__ import annotations

import asyncio
import json
from typing import Any

from openai import AsyncOpenAI, BadRequestError

from .config import AppConfig
from .office import ppt_design
from .office.schema import tool

AT_ONCE = 4
MAX_SLIDES = 30
_PRES = {"pres_name": {"type": "string"}}

SCHEMA = tool(
    "ppt_build_slides",
    "Write 3 or more new slides at the same time, much faster than one by one. Each writer sees only the brief, "
    "the outline and its own points, so put every fact, number and file path it needs there. Check the slides afterwards.",
    {
        "brief": {"type": "string", "description": "For all slides: audience, language, tone, style, shared facts."},
        "slides": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "title": {"type": "string"},
                    "points": {"type": "string", "description": "What it says, with the data, and any layout, chart or diagram wanted."},
                },
                "required": ["title", "points"],
            },
        },
        "position": {"type": "integer", "description": "0-based index of the first new slide; default: at the end."},
        **_PRES,
    },
    ["brief", "slides"],
)

_ADD = next(s["function"] for s in ppt_design.SCHEMAS if s["function"]["name"] == "ppt_add_slides")
_MAKE = tool(
    "make_slide", "Hand in the finished slide.", _ADD["parameters"]["properties"]["slides"]["items"]["properties"], ["layout"]
)
_PROMPT = """You write one slide of a presentation. Call make_slide once with the finished slide.
- Pick the layout that fits the content and fill its placeholders. Use the template's own fonts and colours: set none unless asked.
- Short phrases, at most 6 points of one line each. Do not repeat the title in the body.
- Compare numbers with a chart, steps with a diagram. Extra elements must stay inside the slide and off the placeholders.
- Use only the facts you are given. Never invent numbers, names or sources. Write in the brief's language.
- Do not write about the other slides; other writers make them.

## Template
{template}

## Brief
{brief}

## Outline
{outline}"""


def _slide_from(message: Any) -> dict[str, Any]:
    for call in message.tool_calls or []:
        slide = json.loads(call.function.arguments)
        break
    else:  # some models answer with the JSON as text
        text = message.content or ""
        slide = json.loads(text[text.index("{") : text.rindex("}") + 1])
    if isinstance(slide, dict) and isinstance(slide.get("slide"), dict):
        slide = slide["slide"]
    if not isinstance(slide, dict):
        raise ValueError("not a slide")
    return slide


class _Writer:
    def __init__(self, client: AsyncOpenAI, cfg: AppConfig, system: str) -> None:
        self.client, self.cfg, self.system = client, cfg, system
        self.input = self.output = 0
        self.free = asyncio.Semaphore(AT_ONCE)
        self.choice: Any = {"type": "function", "function": {"name": "make_slide"}}

    async def write(self, number: int, slide: dict[str, Any], problem: str = "") -> dict[str, Any]:
        ask = f"Write slide {number}: {slide.get('title', '')}\n{slide.get('points', '')}"
        if problem:
            ask += f"\n\nYour previous attempt was refused: {problem}\nHand in a corrected slide."
        messages: Any = [{"role": "system", "content": self.system}, {"role": "user", "content": ask}]
        async with self.free:
            for _ in range(2):
                choice = self.choice
                try:
                    reply = await self.client.chat.completions.create(
                        model=self.cfg.chat_model,
                        messages=messages,
                        tools=[_MAKE],  # type: ignore[list-item]
                        tool_choice=choice,
                        temperature=self.cfg.temperature,
                    )
                    break
                except BadRequestError:
                    if choice == "auto":
                        raise
                    self.choice = "auto"  # not every model lets a tool be required
            else:
                raise ValueError("no answer")
        if reply.usage:
            self.input += reply.usage.prompt_tokens or 0
            self.output += reply.usage.completion_tokens or 0
        try:
            return _slide_from(reply.choices[0].message)
        except (ValueError, IndexError) as exc:
            raise ValueError("the answer was not a valid slide") from exc


async def build(
    client: AsyncOpenAI,
    cfg: AppConfig,
    brief: str,
    slides: list[dict[str, Any]],
    position: int | None = None,
    pres_name: str | None = None,
) -> tuple[dict[str, Any], int, int]:
    """Return the tool result and the tokens used. A slide that fails twice is reported and skipped."""
    if not slides or not all(isinstance(s, dict) for s in slides):
        raise ValueError("slides must be a list of {title, points}")
    if len(slides) > MAX_SLIDES:
        raise ValueError(f"At most {MAX_SLIDES} slides at once")
    template = await asyncio.to_thread(ppt_design.ppt_read_template, pres_name)
    outline = "\n".join(f"{i}. {s.get('title', '')}" for i, s in enumerate(slides, 1))
    writer = _Writer(
        client, cfg, _PROMPT.format(template=json.dumps(template, ensure_ascii=False), brief=brief, outline=outline)
    )
    tasks = [asyncio.create_task(writer.write(i, s)) for i, s in enumerate(slides, 1)]
    added: list[Any] = []
    failed: list[dict[str, Any]] = []
    try:
        for i, (slide, task) in enumerate(zip(slides, tasks), 1):
            for attempt in range(2):
                try:
                    spec = await (task if attempt == 0 else writer.write(i, slide, problem))
                    where = None if position is None else position + len(added)
                    result = await asyncio.to_thread(
                        ppt_design.ppt_add_slides, slides=[spec], position=where, pres_name=pres_name
                    )
                    added += result["slides"]
                    break
                except Exception as exc:
                    problem = f"{type(exc).__name__}: {exc}"[:600]
            else:
                failed.append({"slide": i, "title": slide.get("title", ""), "error": problem})
    finally:
        for task in tasks:
            task.cancel()
        await asyncio.gather(*tasks, return_exceptions=True)
    if not added:
        raise RuntimeError(f"No slide could be written. {failed[0]['error']}")
    return {"added": added, "failed": failed}, writer.input, writer.output
