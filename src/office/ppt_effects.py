"""Slide transitions and animations."""

from __future__ import annotations

from typing import Any, Callable

from ..com_worker import run_com
from .ppt_design import _choice, _get_shape, _index_of, _num, _slide
from .powerpoint import MSO_FALSE, MSO_TRUE, _get_ppt_and_pres
from .schema import tool

TRANSITIONS = {
    "none": 0, "cut": 257, "fade": 3849, "push_left": 3853, "push_up": 3855, "wipe_left": 2817, "wipe_up": 2818,
    "cover_left": 1281, "uncover_left": 2049, "split": 3587, "zoom": 3345, "morph": 3954,
}
EFFECTS = {"appear": 1, "fade": 10, "fly_in": 2, "wipe": 22, "zoom": 23, "float": 30, "rise_up": 34, "grow_turn": 31, "spin": 61, "grow_shrink": 59}
EMPHASIS = {"spin", "grow_shrink"}  # these stress something already on the slide
TRIGGERS = {"click": 1, "with_previous": 2, "after_previous": 3}
DIRECTIONS = {"up": 1, "right": 2, "down": 3, "left": 4}
_NAMES = {v: k for k, v in TRANSITIONS.items()}
_EFFECT_NAMES = {v: k for k, v in EFFECTS.items()}
_TRIGGER_NAMES = {v: k for k, v in TRIGGERS.items()}


def _state(slide: Any) -> dict[str, Any]:
    t = slide.SlideShowTransition
    code = int(t.EntryEffect)
    out: dict[str, Any] = {"slide_index": int(slide.SlideIndex) - 1, "transition": _NAMES.get(code, f"other ({code})")}
    if code:
        out["duration"] = round(float(t.Duration), 2)
    if t.AdvanceOnTime:
        out["advance_after"] = round(float(t.AdvanceTime), 2)
    seq = slide.TimeLine.MainSequence
    out["animations"] = []
    for i in range(1, int(seq.Count) + 1):
        e = seq(i)
        code = int(e.EffectType)
        entry = {
            "index": i - 1, "shape": str(e.Shape.Name), "shape_index": _index_of(slide, e.Shape),
            "effect": _EFFECT_NAMES.get(code, f"other ({code})"), "start": _TRIGGER_NAMES.get(int(e.Timing.TriggerType), "other"),
            "duration": round(float(e.Timing.Duration), 2),
        }
        if e.Exit:
            entry["exit"] = True
        try:
            if int(e.Paragraph):
                entry["paragraph"] = int(e.Paragraph) - 1
        except Exception:  # the whole shape
            pass
        out["animations"].append(entry)
    return out


def _ppt_effects_sync(
    action: str = "list",
    slide_indices: list[int] | None = None,
    effect: str | None = None,
    duration: float | None = None,
    advance_after: float | None = None,
    shapes: list[Any] | None = None,
    start: str = "click",
    direction: str | None = None,
    by_paragraph: bool = False,
    exit: bool = False,
    pres_name: str | None = None,
) -> dict[str, Any]:
    act = _choice(action, ("list", "transition", "animate", "remove"), "action")
    _, pres = _get_ppt_and_pres(pres_name)
    chosen = [_slide(pres, i) for i in slide_indices] if slide_indices else list(pres.Slides)
    seconds = None if duration is None else _num(duration, "duration", 0, 59)

    if act == "transition":
        code = None if effect is None else TRANSITIONS[_choice(effect, TRANSITIONS, "effect")]
        wait = None if advance_after is None else _num(advance_after, "advance_after", -1, 3600)
        if code is None and seconds is None and wait is None:
            raise ValueError("Pass effect, duration or advance_after")
        for slide in chosen:
            t = slide.SlideShowTransition
            if code is not None:
                t.EntryEffect = code
            if seconds is not None:
                t.Duration = seconds
            if wait is not None:
                t.AdvanceOnTime = MSO_TRUE if wait >= 0 else MSO_FALSE
                if wait >= 0:
                    t.AdvanceTime = wait
    elif act in ("animate", "remove"):
        if not slide_indices or (act == "animate" and len(chosen) != 1):
            raise ValueError("slide_indices is required" + (" with exactly one slide" if act == "animate" else ""))
        if act == "remove":
            for slide in chosen:
                ids = {int(_get_shape(slide, s).Id) for s in shapes} if shapes else None
                seq = slide.TimeLine.MainSequence
                for i in range(int(seq.Count), 0, -1):
                    if i <= int(seq.Count) and (ids is None or int(seq(i).Shape.Id) in ids):
                        seq(i).Delete()
        else:
            _animate(chosen[0], shapes, effect or "fade", start, direction, by_paragraph, exit, seconds)
    return {"name": pres.Name, "slides": [_state(s) for s in chosen]}


def _animate(
    slide: Any, shapes: list[Any] | None, effect: str, start: str, direction: str | None, by_paragraph: bool, leave: bool, seconds: float | None
) -> None:
    name = _choice(effect, EFFECTS, "effect")
    trigger = TRIGGERS[_choice(start, TRIGGERS, "start")]
    way = None if direction is None else DIRECTIONS[_choice(direction, DIRECTIONS, "direction")]
    if way and name not in ("fly_in", "wipe"):
        raise ValueError("direction works only with fly_in and wipe")
    if leave and name in EMPHASIS:
        raise ValueError(f"{name} cannot make a shape leave")
    if not shapes:
        raise ValueError("shapes is required: names or 0-based indices, in the order they should appear")
    found = [_get_shape(slide, s) for s in shapes]
    for sh in found:
        if by_paragraph and not (sh.HasTextFrame and sh.TextFrame.HasText):
            raise ValueError(f"{sh.Name} has no text to show paragraph by paragraph")
    seq = slide.TimeLine.MainSequence
    for sh in found:
        before = int(seq.Count)
        seq.AddEffect(sh, EFFECTS[name], 2 if by_paragraph else 0, trigger)
        for i in range(before + 1, int(seq.Count) + 1):
            e = seq(i)
            if leave:
                e.Exit = MSO_TRUE
            if way:
                e.EffectParameters.Direction = way
            if seconds is not None and name != "appear":
                e.Timing.Duration = seconds


def ppt_effects(**kwargs: Any) -> dict[str, Any]:
    return run_com(_ppt_effects_sync, **kwargs)


SCHEMAS = [
    tool(
        "ppt_effects",
        "List, set or remove slide transitions and animations. Use few: one transition for the whole deck, animations only where the order "
        "of appearance matters.",
        {
            "action": {"type": "string", "enum": ["list", "transition", "animate", "remove"], "default": "list",
                       "description": "remove deletes animations; to remove a transition set effect none"},
            "slide_indices": {"type": "array", "items": {"type": "integer"}, "description": "0-based; default all slides. animate: exactly one"},
            "effect": {"type": "string", "description": f"transition: {', '.join(TRANSITIONS)}. animate: {', '.join(EFFECTS)}"},
            "duration": {"type": "number", "description": "Seconds"},
            "advance_after": {"type": "number", "description": "transition: go on by itself after these seconds; -1 turns that off"},
            "shapes": {"type": "array", "items": {}, "description": "Shape names or 0-based indices, in the order they appear"},
            "start": {"type": "string", "enum": list(TRIGGERS), "default": "click"},
            "direction": {"type": "string", "enum": list(DIRECTIONS), "description": "fly_in and wipe only: the side it comes from"},
            "by_paragraph": {"type": "boolean", "default": False, "description": "Show the text one paragraph at a time"},
            "exit": {"type": "boolean", "default": False, "description": "The shape leaves instead of appearing"},
            "pres_name": {"type": "string"},
        },
    )
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {"ppt_effects": ppt_effects}
READ_ONLY: set[str] = set()
