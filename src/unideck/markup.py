"""A small Markdown subset for slide text: emphasis, code, links, styled
spans, bullets and headings."""

from __future__ import annotations

import dataclasses
import re
import textwrap
from typing import List, Optional, Tuple

_ESCAPABLE = set("\\`*_[]{}()#+-.!~|<>")
_ITEM = re.compile(r"( *)(?:[-*+]|(\d{1,9})[.)]) +(.*)")  # a bullet, or a numbered item
_HEADING = re.compile(r"#{1,6} +(.*?)(?: +#+)? *")


class Markdown:
    """Text written in Markdown; make one with :func:`md`."""

    def __init__(self, text: str) -> None:
        if not isinstance(text, str):
            raise TypeError(f"md takes a string, not {type(text).__name__}")
        self.text = text

    def __eq__(self, other) -> bool:
        return isinstance(other, Markdown) and self.text == other.text

    def __hash__(self) -> int:
        return hash(self.text)

    def __repr__(self) -> str:
        return f"md({self.text!r})"


def md(text: str) -> Markdown:
    """Mark ``text`` as Markdown, for anywhere text is taken.

    Plain strings of slide text are already read as Markdown by default;
    ``md()`` makes one Markdown in a deck made with ``markdown=False``.

    Supported: ``**bold**``, ``*italic*`` (or ``_italic_``), ``***both***``,
    code in backticks (the theme's "code" style), ``[text](https://...)`` links,
    ``[text]{.name}`` for a theme style by name, and ``\\`` before a
    character to show it as is. Lines starting with ``- ``, ``* `` or
    ``+ `` are bullets and lines starting with ``1. `` or ``1) `` numbered
    items (counting from the first one's number), indented further to
    nest them; ``# `` lines are bold. Every other line is a paragraph of its own, as in plain strings.
    As an item in a list of bullets, its lines are bullets at that level
    and its own bullets are nested under them.

    ``md("Peak EGT **718 °C** on engine C")``
    ``md('''
        Findings:
        - EGT is *stable*
          - engine C runs [hottest]{.hot}
    ''')``
    """
    return Markdown(text)


def parse(text: str) -> list:
    """The lines of ``text`` as :class:`~unideck.text.Line` s. A list
    item's level is its depth (0 for the outermost); other lines are at
    level None."""
    from .text import Line

    lines = textwrap.dedent(text.expandtabs(4)).strip("\n").split("\n")
    out = []
    indents: List[int] = []  # the indent of each open list level
    # Per open level: the next number of its numbered list (None after a
    # bullet), and whether the items so far follow on without deeper lines.
    numbers: List[Optional[int]] = []
    count_on: List[bool] = []
    for line in lines:
        item = _ITEM.fullmatch(line)
        heading = None if item else _HEADING.fullmatch(line.strip())
        if item:
            indent = len(item.group(1))
            while indents and indents[-1] > indent:
                indents.pop()
                numbers.pop()
                count_on.pop()
                if count_on:
                    count_on[-1] = False  # deeper lines came before this item
            if not indents or indents[-1] < indent:
                indents.append(indent)
                numbers.append(None)
                count_on.append(False)
            depth, written = len(indents) - 1, item.group(2)
            start = None
            if written is not None:
                # A list starts at its first item's number and counts on, as in Markdown.
                number = max(1, int(written)) if numbers[depth] is None else numbers[depth]
                start = None if count_on[depth] and numbers[depth] is not None else number
                numbers[depth] = number + 1
            else:
                numbers[depth] = None
            count_on[depth] = True
            out.append(Line(inline(item.group(3)), depth, written is not None, start))
        elif heading:
            indents.clear()
            numbers.clear()
            count_on.clear()
            out.append(Line([dataclasses.replace(s, bold=True) for s in inline(heading.group(1))], None))
        else:
            if line.strip():
                indents.clear()
                numbers.clear()
                count_on.clear()
            out.append(Line(inline(line.strip()), None))
    return out


def inline(text: str) -> list:
    """The :class:`Span` pieces of one line of Markdown."""
    from .text import Span

    pieces: List[Tuple[str, dict]] = []  # neighbors formatted alike are joined
    for node in _resolve_emphasis(_tokenize(text)):
        fmt = {k: v for k, v in node.items() if k != "text" and v}
        if pieces and pieces[-1][1] == fmt:
            pieces[-1] = (pieces[-1][0] + node["text"], fmt)
        elif node["text"]:
            pieces.append((node["text"], fmt))
    return [Span(t, **fmt) for t, fmt in pieces] or [Span("")]


def _format(span) -> dict:
    """The formatting fields ``span`` sets."""
    return {f.name: getattr(span, f.name) for f in dataclasses.fields(span)
            if f.name != "text" and getattr(span, f.name) is not None}


def _tokenize(text: str) -> List[dict]:
    """Text nodes and ``*``/``_`` delimiter runs; code, links and styled
    spans become text nodes with their formatting already set."""
    nodes: List[dict] = []
    i, n = 0, len(text)
    buf = []

    def flush():
        if buf:
            nodes.append({"text": "".join(buf)})
            buf.clear()

    while i < n:
        c = text[i]
        if c == "\\" and i + 1 < n and text[i + 1] in _ESCAPABLE:
            buf.append(text[i + 1])
            i += 2
        elif c == "`":
            ticks = len(text[i:]) - len(text[i:].lstrip("`"))
            end = text.find("`" * ticks, i + ticks)
            if end < 0:
                buf.append("`" * ticks)
                i += ticks
                continue
            flush()
            code = text[i + ticks:end]
            if code.startswith(" ") and code.endswith(" ") and code.strip():
                code = code[1:-1]
            nodes.append({"text": code, "style": "code"})
            i = end + ticks
        elif c == "[":
            parsed = _bracket(text, i)
            if parsed is None:
                buf.append(c)
                i += 1
                continue
            label, (field, value), i = parsed
            flush()
            for span in inline(label):
                # A style named inside the brackets is more specific than this one.
                nodes.append({"text": span.text, field: value, **_format(span)})
        elif c in "*_":
            run = len(text[i:]) - len(text[i:].lstrip(c))
            before = text[i - 1] if i else " "
            after = text[i + run] if i + run < n else " "
            can_open = not after.isspace()
            can_close = not before.isspace()
            if c == "_":  # no emphasis inside words, as in snake_case
                can_open = can_open and not before.isalnum()
                can_close = can_close and not after.isalnum()
            flush()
            nodes.append({"text": c * run, "delim": [c, run, can_open, can_close]})
            i += run
        else:
            buf.append(c)
            i += 1
    flush()
    return nodes


def _bracket(text: str, start: int):
    """``(label, (field, value), end)`` for ``[label](url)`` or
    ``[label]{.style}`` at ``start``, or None if it isn't one."""
    depth, i = 0, start
    while i < len(text):
        if text[i] == "\\":
            i += 2
            continue
        depth += {"[": 1, "]": -1}.get(text[i], 0)
        if depth == 0:
            break
        i += 1
    else:
        return None
    label, rest = text[start + 1:i], text[i + 1:]
    link = re.match(r"\(\s*(\S+?)\s*\)", rest)
    if link:
        return label, ("link", link.group(1)), i + 1 + link.end()
    style = re.match(r"\{\s*\.([A-Za-z_][\w-]*)\s*\}", rest)
    if style:
        return label, ("style", style.group(1)), i + 1 + style.end()
    return None


def _resolve_emphasis(nodes: List[dict]) -> List[dict]:
    """Pair ``*``/``_`` runs into bold and italic, as CommonMark does for
    the common cases: a run closes the nearest open run of the same
    character, two characters at a time for bold, one for italic."""
    openers: List[int] = []
    for j, node in enumerate(nodes):
        if "delim" not in node:
            continue
        char, _, _, can_close = node["delim"]
        while can_close and node["delim"][1]:
            k = next((k for k in reversed(openers) if nodes[k]["delim"][0] == char), None)
            if k is None:
                break
            opener = nodes[k]["delim"]
            use = 2 if opener[1] >= 2 and node["delim"][1] >= 2 else 1
            flag = "bold" if use == 2 else "italic"
            for inner in nodes[k + 1:j]:
                inner[flag] = True
            opener[1] -= use
            node["delim"][1] -= use
            # Openers between the pair can no longer close anything.
            openers = openers[:openers.index(k) + (1 if opener[1] else 0)]
        if node["delim"][1] and node["delim"][2]:
            openers.append(j)
    for node in nodes:  # what's left of a run is plain text
        delim = node.pop("delim", None)
        if delim:
            node["text"] = delim[0] * delim[1]
    return nodes
