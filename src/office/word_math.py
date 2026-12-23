"""Native, editable Word equations written as LaTeX or as Word's linear format."""

from __future__ import annotations

import re
from typing import Any, Callable

from ..com_worker import run_com
from .schema import tool
from .word import _begin_undo, _end_undo, _get_word_and_doc
from .word_refs import _spot
from .word_review import get_paragraph, one_line, paragraph_index, plain

_GREEK = "alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho varsigma sigma tau upsilon phi chi psi omega"
SYMBOLS = {name: chr(0x3B1 + i) for i, name in enumerate(_GREEK.split())}
SYMBOLS |= {name.capitalize(): chr(ord(c) - 32) for name, c in SYMBOLS.items() if name != "varsigma"}
SYMBOLS |= {
    "varepsilon": "ε", "vartheta": "ϑ", "varphi": "φ", "phi": "ϕ", "epsilon": "ϵ",
    "sum": "∑", "prod": "∏", "int": "∫", "iint": "∬", "oint": "∮", "partial": "∂", "nabla": "∇", "infty": "∞",
    "times": "×", "cdot": "⋅", "div": "÷", "pm": "±", "mp": "∓", "ast": "∗", "circ": "∘", "otimes": "⊗", "oplus": "⊕", "odot": "⊙",
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠", "approx": "≈", "equiv": "≡", "sim": "∼", "propto": "∝",
    "ll": "≪", "gg": "≫", "in": "∈", "notin": "∉", "subset": "⊂", "subseteq": "⊆", "supset": "⊃", "cup": "∪", "cap": "∩",
    "forall": "∀", "exists": "∃", "neg": "¬", "land": "∧", "lor": "∨", "to": "→", "rightarrow": "→", "leftarrow": "←", "mapsto": "↦",
    "Rightarrow": "⇒", "Leftrightarrow": "⇔", "ldots": "…", "dots": "…", "cdots": "⋯", "vdots": "⋮", "ddots": "⋱", "top": "⊤",
    "mid": "∣", "parallel": "∥", "perp": "⊥", "langle": "⟨", "rangle": "⟩", "ell": "ℓ", "hbar": "ℏ", "Re": "ℜ", "Im": "ℑ", "prime": "′",
    "quad": "\u2003", "qquad": "\u2003\u2003", ",": "\u2009", ";": "\u2005", ":": "\u205f", "!": "", " ": " ",
    "{": "\\{", "}": "\\}", "|": "‖", "%": "%", "_": "\\_", "&": "\\&", "#": "\\#",
}
FUNCTIONS = {"sin", "cos", "tan", "cot", "sec", "csc", "sinh", "cosh", "tanh", "arcsin", "arccos", "arctan", "log", "ln", "exp", "det", "dim", "gcd"}
LIMITS = {"lim", "max", "min", "sup", "inf", "argmax", "argmin"}
ACCENTS = {"hat": "\u0302", "widehat": "\u0302", "bar": "\u0305", "overline": "\u0305", "tilde": "\u0303", "vec": "\u20d7", "dot": "\u0307", "ddot": "\u0308"}
STYLES = {"mathbb": 0x1D538, "mathcal": 0x1D49C, "mathbf": 0x1D400}
_BB = dict(zip("CHNPQRZ", "ℂℍℕℙℚℝℤ"))
_CAL = dict(zip("BEFHILMR", "ℬℰℱℋℐℒℳℛ"))


def _group(text: str, i: int) -> tuple[str, int]:
    """The {…} group, command or single character starting at i, and where it ends."""
    while i < len(text) and text[i] == " ":
        i += 1
    if i >= len(text):
        raise ValueError("The equation ends too early")
    if text[i] == "\\":
        m = re.compile(r"\\([A-Za-z]+|.)").match(text, i)
        return m[0], m.end()
    if text[i] != "{":
        return text[i], i + 1
    depth = 0
    for k in range(i, len(text)):
        if text[k] in "{}" and (k == 0 or text[k - 1] != "\\"):
            depth += 1 if text[k] == "{" else -1
            if not depth:
                return text[i + 1 : k], k + 1
    raise ValueError("A { is never closed")


def _skip_spaces(text: str, i: int) -> int:
    return i + len(text[i:]) - len(re.sub(r"^(\s|\\[,;:! ])+", "", text[i:]))


def _styled(name: str, body: str) -> str:
    if name == "mathbf":
        return "".join(chr(0x1D400 + ord(c) - 65) if "A" <= c <= "Z" else chr(0x1D41A + ord(c) - 97) if "a" <= c <= "z" else c for c in linear(body))
    special = _BB if name == "mathbb" else _CAL
    return "".join(special.get(c) or (chr(STYLES[name] + ord(c) - 65) if "A" <= c <= "Z" else c) for c in body)


def _matrix(name: str, body: str) -> str:
    rows = [r for r in re.split(r"\\\\", body) if r.strip()]
    column = "&\u2003" if name == "cases" else "&"
    inner = "@".join(column.join(linear(c.strip()) for c in r.split("&")) for r in rows)
    if name == "cases":
        return f"{{█({inner})┤"
    left, right = {"pmatrix": "()", "bmatrix": "[]", "vmatrix": "||", "matrix": ("", "")}[name]
    return f"{left}■({inner}){right}"


def linear(text: str) -> str:
    """LaTeX to the linear format Word builds equations from. Text without LaTeX comes back as it was."""
    out: list[str] = []
    i = 0
    while i < len(text):
        c = text[i]
        if c in "^_":
            body, i = _group(text, i + 1)
            inner = linear(body)
            out.append(c + (inner if len(inner) == 1 else f"({inner})"))
            if i < len(text) and text[i] not in "^_ ":
                out.append(" ")  # ends the script, and is not shown
        elif c == "{":
            body, i = _group(text, i)
            out.append(f"〖{linear(body)}〗")
        elif c != "\\":
            out.append(c)
            i += 1
        else:
            m = re.compile(r"\\([A-Za-z]+|.)").match(text, i)
            if not m:
                raise ValueError("A \\ stands alone at the end")
            name, i = m[1], m.end()
            if name in ("frac", "dfrac", "tfrac"):
                top, i = _group(text, i)
                bottom, i = _group(text, i)
                out.append(f"〖({linear(top)})/({linear(bottom)})〗")  # one unit, also after \\sum or \\lim
            elif name == "sqrt":
                root = ""
                if i < len(text) and text[i] == "[":
                    end = text.index("]", i)
                    root, i = linear(text[i + 1 : end]) + "&", end + 1
                body, i = _group(text, i)
                out.append(f"√({root}{linear(body)}) ")
            elif name in ("text", "mathrm", "operatorname", "textbf"):
                body, i = _group(text, i)
                out.append('"' + body + '"')
            elif name in STYLES:
                body, i = _group(text, i)
                out.append(_styled(name, body))
            elif name in ACCENTS:
                body, i = _group(text, i)
                inner = linear(body)
                out.append((inner if len(inner) == 1 else f"({inner})") + ACCENTS[name] + " ")
            elif name in ("left", "right", "big", "Big", "bigg", "limits", "displaystyle"):
                if name in ("left", "right") and i < len(text) and text[i] == ".":
                    raise ValueError(f"\\{name}. is not supported; use \\begin{{cases}} or a visible bracket")
            elif name == "begin":
                kind, i = _group(text, i)
                end = text.find(f"\\end{{{kind}}}", i)
                if kind not in ("matrix", "pmatrix", "bmatrix", "vmatrix", "cases") or end < 0:
                    raise ValueError(f"\\begin{{{kind}}} is not supported or never ends")
                out.append(_matrix(kind, text[i:end]))
                i = end + len(f"\\end{{{kind}}}")
            elif name in FUNCTIONS or name in LIMITS:
                word = {"argmax": "arg max", "argmin": "arg min"}.get(name, name)
                if name in LIMITS and re.match(r"\s*_", text[i:]):
                    body, i = _group(text, text.index("_", i) + 1)
                    out.append(f"{word}┬({linear(body)})\u2061")  # U+2061 applies a function to what follows
                else:
                    out.append(f"{word}\u2061")
                i = _skip_spaces(text, i)  # a space here would end the function before its argument
            elif name in SYMBOLS:
                out.append(SYMBOLS[name])
                if name in ("sum", "prod", "int", "iint", "oint"):  # the limits belong to the sign, the rest to its body
                    while m := re.compile(r"\s*([_^])").match(text, i):
                        body, i = _group(text, m.end())
                        out.append(f"{m[1]}({linear(body)})")
                    out.append("▒")
                    i = _skip_spaces(text, i)
            else:
                raise ValueError(f"\\{name} is not supported")
    return "".join(out)


def _equations(doc: Any) -> list[dict[str, Any]]:
    return [
        {"index": i - 1, "paragraph_index": paragraph_index(doc, doc.OMaths(i).Range), "text": one_line(plain(doc.OMaths(i).Range))}
        for i in range(1, int(doc.OMaths.Count) + 1)
    ]


def _word_equation_sync(
    action: str = "list",
    equation: str | None = None,
    after_paragraph: int | None = None,
    paragraph_index: int | None = None,
    placeholder: str | None = None,
    index: int | None = None,
    doc_name: str | None = None,
) -> dict[str, Any]:
    act = str(action).strip().lower()
    app, doc = _get_word_and_doc(doc_name)
    if act == "list":
        found = _equations(doc)
        return {"name": doc.Name, "total": len(found), "equations": found}
    if act not in ("add", "delete"):
        raise ValueError(f"Unsupported action: {action}. Use list, add or delete.")
    if act == "delete":
        total = int(doc.OMaths.Count)
        if index is None or not 0 <= int(index) < total:
            raise ValueError(f"index {index} is not valid; there are {total} equations (0-based, from list)")
    else:
        body = linear(re.sub(r"^\s*(\$\$?|\\\[|\\\()|(\$\$?|\\\]|\\\))\s*$", "", equation or "").strip())
        if not body:
            raise ValueError("equation is required, e.g. E = mc^2 or \\frac{a}{b}")
        if placeholder:
            spot = _spot(doc, paragraph_index, placeholder)
        elif after_paragraph is not None:
            before = get_paragraph(doc, after_paragraph)
            if before.Range.Information(12):
                raise ValueError("That paragraph is in a table; put a placeholder in the cell and pass paragraph_index and placeholder")
        else:
            raise ValueError("Pass after_paragraph for an equation on its own line, or paragraph_index and placeholder for one inside the text")
    undo = _begin_undo(app, "Equation")
    try:
        if act == "delete":
            doc.OMaths(int(index) + 1).Range.Delete()
            return {"deleted": int(index), "total": int(doc.OMaths.Count)}
        if not placeholder:
            before.Range.InsertParagraphAfter()
            line = doc.Paragraphs(int(after_paragraph) + 2)  # Next() finds nothing after the last one
            line.Format.FirstLineIndent = 0
            spot = doc.Range(int(line.Range.Start), int(line.Range.End) - 1)
        spot.Text = body
        start = int(spot.Start)
        doc.OMaths.Add(spot)
        # Asked of a part of the document, OMaths gives that part of the equation, and BuildUp then does nothing.
        n = next(i for i in range(1, int(doc.OMaths.Count) + 1) if int(doc.OMaths(i).Range.End) > start)
        doc.OMaths(n).BuildUp()
        found = _equations(doc)
        note = "Check it with word_screenshot."
        if "\\mathbf" in equation:
            note += " Word shows \\mathbf as ordinary italics; tell the user to make it bold by hand if it matters."
        return {"added": found[n - 1], "total": len(found), "note": note}
    finally:
        _end_undo(undo)


def word_equation(**kwargs: Any) -> dict[str, Any]:
    return run_com(_word_equation_sync, **kwargs)


SCHEMAS = [
    tool(
        "word_equation",
        "List, add or delete native Word equations that the user can edit.",
        {
            "action": {"type": "string", "enum": ["list", "add", "delete"], "default": "list"},
            "equation": {"type": "string", "description": "LaTeX: \\frac, \\sqrt, scripts, Greek, \\sum, \\int, \\mathbb, \\text, pmatrix, cases, ..."},
            "after_paragraph": {"type": "integer", "description": "Put it on a line of its own after this paragraph"},
            "paragraph_index": {"type": "integer", "description": "With placeholder: put it inside this paragraph"},
            "placeholder": {"type": "string", "description": "Text in the paragraph the equation replaces, e.g. [式1]"},
            "index": {"type": "integer", "description": "delete: 0-based, from list"},
            "doc_name": {"type": "string"},
        },
    )
]
HANDLERS: dict[str, Callable[..., dict[str, Any]]] = {"word_equation": word_equation}
READ_ONLY: set[str] = set()
