"""Write plain strings, formatted spans, Markdown or (nested) bullet lists
into python-pptx text frames."""

from __future__ import annotations

import copy
from dataclasses import dataclass
from typing import Callable, Iterator, List, NamedTuple, Optional, Sequence, Union

from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from .theme import StyleRef, TextStyle, Theme, check_format


@dataclass(frozen=True)
class Span:
    """A piece of text with its own formatting, for use inside :class:`Rich`
    or anywhere text is taken.

    ``style`` names a theme style (or is a :class:`TextStyle`) to start
    from; the other fields override it and, left as None, keep the
    surrounding text's formatting. ``color`` is a hex string like
    ``"DC2626"``, ``size`` points, and ``link`` a URL to open on click.
    A newline in the text breaks the line.

    ``Span("718 °C", bold=True, color="DC2626")``
    """

    text: str
    style: Optional[StyleRef] = None
    bold: Optional[bool] = None
    italic: Optional[bool] = None
    underline: Optional[bool] = None
    color: Optional[str] = None
    size: Optional[float] = None
    font: Optional[str] = None
    link: Optional[str] = None

    def __post_init__(self) -> None:
        if not isinstance(self.text, str):
            raise TypeError(f"Span text must be a string, not {type(self.text).__name__}")
        if self.style is not None and not isinstance(self.style, (str, TextStyle)):
            raise TypeError(f"Span style must be a style name or a TextStyle, not {self.style!r}")
        if self.link is not None and not isinstance(self.link, str):
            raise TypeError(f"Span link must be a URL string, not {self.link!r}")
        check_format(self, "Span")

    def __repr__(self) -> str:
        fields = [f"{n}={getattr(self, n)!r}" for n in self.__dataclass_fields__ if n != "text"
                  if getattr(self, n) is not None]
        return f"Span({', '.join([repr(self.text), *fields])})"

    def _format(self, resolve: Callable[[StyleRef], TextStyle]) -> TextStyle:
        """The formatting this span sets: its style, then its own fields."""
        own = TextStyle(font=self.font, size=self.size, color=self.color, bold=self.bold,
                        italic=self.italic, underline=self.underline)
        if self.link is not None and self.underline is None:
            own = own.merged(TextStyle(underline=True))  # as links look in PowerPoint
        base = resolve(self.style) if self.style is not None else TextStyle()
        return TextStyle(**{**vars(base), "align": None}).merged(own)


class Rich:
    """One paragraph (or bullet) made of plain strings and :class:`Span` pieces.

    ``Rich("Peak EGT ", Span("718 °C", bold=True), " on engine C")``
    """

    def __init__(self, *parts: Union[str, Span]) -> None:
        for part in parts:
            if not isinstance(part, (str, Span)):
                raise TypeError(f"Rich takes strings and Spans, not {type(part).__name__}: {part!r}")
        self.parts = tuple(Span(p) if isinstance(p, str) else p for p in parts)

    def __eq__(self, other) -> bool:
        return isinstance(other, Rich) and self.parts == other.parts

    def __hash__(self) -> int:
        return hash(self.parts)

    def __repr__(self) -> str:
        parts = (p.text if p == Span(p.text) else p for p in self.parts)
        return f"Rich({', '.join(map(repr, parts))})"

    @property
    def text(self) -> str:
        return "".join(p.text for p in self.parts)


class Numbered:
    """A numbered list, for anywhere a list of bullets is taken.

    Items are as in a list of bullets: a nested list becomes bullets one
    level down, and a nested :class:`Numbered` a numbered list one level
    down. Numbers are 1., 2., ... at the top level, a., b., ... one level
    down and i., ii., ... below that. ``start`` is the first number.

    ``Numbered(["Collect", "Clean", ["drop NaNs"], "Plot"])``
    """

    def __init__(self, items: Sequence["TextLike"], *, start: int = 1) -> None:
        if isinstance(items, (str, Span, Rich)) or not isinstance(items, Sequence):
            raise TypeError(f"Numbered takes a list of items, not {type(items).__name__}: {items!r}")
        if isinstance(start, bool) or not isinstance(start, int) or start < 1:
            raise ValueError(f"Numbered start must be a whole number, 1 or more, not {start!r}")
        self.items = list(items)
        self.start = start

    def __eq__(self, other) -> bool:
        return isinstance(other, Numbered) and (self.items, self.start) == (other.items, other.start)

    def __repr__(self) -> str:
        start = "" if self.start == 1 else f", start={self.start}"
        return f"Numbered({self.items!r}{start})"


# A string (newlines start new paragraphs), a Span or Rich paragraph,
# Markdown (from md()), or a list of bullet items, where a nested list
# indents its items one level under the previous bullet.
TextLike = Union[str, Span, Rich, "Markdown", Numbered, Sequence["TextLike"]]


class Line(NamedTuple):
    """One paragraph to write."""

    spans: List[Span]
    level: Optional[int]  # the list level; None outside lists
    numbered: bool = False
    # A numbered item's number, written where a viewer can't count it: on
    # a list's first item and on items that follow deeper lines (LibreOffice
    # starts again there, PowerPoint doesn't). Other items count on.
    start: Optional[int] = None


def fill_text_frame(text_frame, text: TextLike, *, style: TextStyle, theme: Theme, align=None,
                    markdown: bool = False) -> None:
    """Replace the contents of ``text_frame`` with ``text``.

    ``style`` is the box's formatting, with ``size`` and ``color`` set;
    ``font=None`` leaves the typeface to the slide master. ``theme`` gives
    the style names Spans use and the spacing and bullets. With
    ``markdown``, plain strings are read as Markdown.
    """
    for i, (spans, level, numbered, start) in enumerate(_lines(text, markdown)):
        p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
        if align is not None:
            p.alignment = align
        if i:
            p.space_before = Pt(style.size * theme.paragraph_spacing)
        if theme.line_spacing != 1:
            p.line_spacing = theme.line_spacing
        if level is not None:
            _make_bullet(p, level, theme, numbered, start)
        # Sub-bullets get smaller, but not below 8 pt (or the text's own size, if smaller).
        size = max(style.size - theme.sub_bullet_step * (level or 0), min(style.size, 8))
        base = TextStyle(font=style.font, size=size, color=style.color, bold=bool(style.bold),
                         italic=style.italic, underline=style.underline)
        for span in spans:
            for run in _add_runs(p, span):
                _apply(run, base.merged(span._format(theme.style)), span.link)


def first_line_format(text_frame):
    """Copies of the paragraph and run properties of the first line of
    ``text_frame`` (either may be None), for :func:`fill_placeholder`."""
    first = text_frame._txBody.p_lst[0]
    rPr = (first.xpath("./a:r/a:rPr") + first.xpath("./a:endParaRPr") or [None])[0]
    return (copy.deepcopy(first.pPr) if first.pPr is not None else None,
            _as_run_props(rPr) if rPr is not None else None)


def fill_placeholder(text_frame, text: TextLike, *, theme: Theme, markdown: bool = False, bullets: bool = False,
                     make_bullets: bool = False, size: Optional[float] = None, align=None, keep=None) -> None:
    """Replace the contents of a placeholder's ``text_frame`` with ``text``,
    keeping the paragraph and character formatting of its first line so the
    template's styling carries over; Spans' own formatting goes on top.
    Nested list items are indented one outline level per level of nesting.

    With ``bullets`` (for a body placeholder, whose levels are bulleted),
    paragraphs that aren't list items get no bullet. With ``make_bullets``
    (for text whose list style has no bullets), list items get the theme's
    bullets and indents, as in :func:`fill_text_frame`, and other
    paragraphs lose any bullet the first line had. ``size`` (points) and
    ``align`` override the template's. ``keep`` is the formatting to use
    instead of the first line's, from :func:`first_line_format`.
    """
    pPr, rPr = keep if keep is not None else first_line_format(text_frame)

    text_frame.clear()
    for i, (spans, level, numbered, start) in enumerate(_lines(text, markdown)):
        p = text_frame.paragraphs[0] if i == 0 else text_frame.add_paragraph()
        if pPr is not None:
            if p._p.pPr is not None:
                p._p.remove(p._p.pPr)
            p._p.insert(0, copy.deepcopy(pPr))
        if level:
            p.level = level
        if make_bullets and level is not None:
            _make_bullet(p, level, theme, numbered, start)
        elif bullets and level is None or make_bullets and _has_bullet(p):
            _remove_bullet(p)
        elif numbered:
            _set_bullet(p, _number(level, start))
        if align is not None:
            p.alignment = align
        for span in spans:
            for run in _add_runs(p, span):
                if rPr is not None:
                    run._r.replace(run._r.get_or_add_rPr(), copy.deepcopy(rPr))
                _apply(run, TextStyle(size=size).merged(span._format(theme.style)), span.link)


def _lines(text: TextLike, markdown: bool = False) -> List[Line]:
    """The paragraphs of ``text``."""
    from .markup import Markdown, parse

    if isinstance(text, Markdown) or markdown and isinstance(text, str):
        return parse(text.text if isinstance(text, Markdown) else text)
    if isinstance(text, str):
        return [Line([Span(line)], None) for line in text.split("\n")]
    if isinstance(text, (Span, Rich)):
        return [Line(_spans(text), None)]
    if isinstance(text, Numbered):
        return list(_flatten(text.items, 0, markdown, start=text.start)) or [Line([Span("")], None)]
    if not isinstance(text, Sequence):
        raise TypeError(f"Text must be a string, Span, Rich, md() or list of them, not {type(text).__name__}: {text!r}")
    return list(_flatten(text, 0, markdown)) or [Line([Span("")], None)]


def _spans(item) -> List[Span]:
    if isinstance(item, str):
        return [Span(item)]
    return [item] if isinstance(item, Span) else list(item.parts)


def _flatten(items: Sequence[TextLike], level: int, markdown: bool, start: Optional[int] = None) -> Iterator[Line]:
    """The items of a list at ``level``; with ``start``, a numbered list
    beginning at that number."""
    from .markup import Markdown, parse

    numbered = start is not None
    number, count_on = start, False  # the next item's number; whether a viewer can count to it

    def item_line(spans):
        nonlocal number, count_on
        line = Line(spans, level, numbered, None if count_on or not numbered else number)
        number, count_on = (number + 1 if numbered else None), True
        return line

    for item in items:
        if isinstance(item, Markdown) or markdown and isinstance(item, str):
            # Its lines are items at this level, its own lists nested below.
            for line in parse(item.text if isinstance(item, Markdown) else item):
                if line.level is None:
                    yield item_line(line.spans)
                else:
                    count_on = False
                    yield line._replace(level=level + 1 + line.level)
        elif isinstance(item, (str, Span, Rich)):
            yield item_line(_spans(item))
        elif isinstance(item, Numbered):
            count_on = False
            yield from _flatten(item.items, level + 1, markdown, start=item.start)
        elif isinstance(item, Sequence):
            count_on = False
            yield from _flatten(item, level + 1, markdown)
        else:
            raise TypeError(f"List items must be strings, Spans, Rich, md() or lists, not {type(item).__name__}: {item!r}")


def _add_runs(paragraph, span: Span) -> List:
    """Add ``span``'s text to ``paragraph`` as runs, a line break at each newline."""
    runs = []
    for i, piece in enumerate(span.text.split("\n")):
        if i:
            paragraph.add_line_break()
        run = paragraph.add_run()
        run.text = piece
        runs.append(run)
    return runs


def _apply(run, style: TextStyle, link: Optional[str]) -> None:
    """Set the fields ``style`` sets on ``run``."""
    font = run.font
    if style.font:
        font.name = style.font
    if style.size is not None:
        font.size = Pt(style.size)
    for name in ("bold", "italic", "underline"):
        if getattr(style, name) is not None:
            setattr(font, name, getattr(style, name))
    if style.color is not None:
        font.color.rgb = RGBColor.from_string(style.color)
    if link:
        run.hyperlink.address = link


def _as_run_props(el):
    """A copy of an ``a:rPr`` or ``a:endParaRPr`` element as ``a:rPr``."""
    rPr = el.makeelement(qn("a:rPr"), dict(el.attrib))
    rPr.extend(copy.deepcopy(child) for child in el)
    return rPr


def _remove_bullet(paragraph) -> None:
    """No bullet, and the text flush left, whatever the level's style says."""
    paragraph._p.get_or_add_pPr().set("marL", "0")
    paragraph._p.pPr.set("indent", "0")
    _set_bullet(paragraph, ("buNone", {}))


_BULLET_TAGS = {qn(f"a:{t}") for t in ("buNone", "buAutoNum", "buChar", "buBlip")}


def _has_bullet(paragraph) -> bool:
    """Whether the paragraph's own properties give it a bullet."""
    pPr = paragraph._p.pPr
    return pPr is not None and any(c.tag in _BULLET_TAGS - {qn("a:buNone")} for c in pPr)
_NUMBERS = ("arabicPeriod", "alphaLcPeriod", "romanLcPeriod")  # 1. then a. then i., by level


def _set_bullet(paragraph, bullet) -> None:
    """Replace the paragraph's own bullet with ``bullet``, a ``(tag, attributes)`` pair."""
    pPr = paragraph._p.get_or_add_pPr()
    for child in list(pPr):
        if child.tag in _BULLET_TAGS:
            pPr.remove(child)
    tag, attrs = bullet
    pPr.insert_element_before(pPr.makeelement(qn(f"a:{tag}"), attrs), "a:tabLst", "a:defRPr", "a:extLst")


def _number(level: Optional[int], start: Optional[int]):
    """The automatic numbering for a list item at ``level``; ``start`` on
    the first item of a list (later items continue from it)."""
    attrs = {"type": _NUMBERS[(level or 0) % len(_NUMBERS)]}
    if start is not None:
        attrs["startAt"] = str(start)
    return "buAutoNum", attrs


def _make_bullet(paragraph, level: int, theme: Theme, numbered: bool = False, start: Optional[int] = None) -> None:
    indent = Inches(theme.bullet_indent)
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("marL", str(int(indent * (level + 1))))
    pPr.set("indent", str(-int(indent)))
    if numbered:
        _set_bullet(paragraph, _number(level, start))
    else:
        _set_bullet(paragraph, ("buChar", {"char": theme.bullet_chars[min(level, len(theme.bullet_chars) - 1)]}))
