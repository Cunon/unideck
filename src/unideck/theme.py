"""Visual styling shared by every slide in a deck."""

from __future__ import annotations

import dataclasses
import re
from dataclasses import dataclass, field
from typing import Dict, Optional, Sequence, Union

_ALIGNS = ("left", "center", "right")


@dataclass(frozen=True)
class TextStyle:
    """How text looks. Fields left as None are inherited: in a text box an
    unset size or color is the theme's ``body_size`` and ``text_color``,
    and in a :class:`Span` unset fields keep the surrounding text's look.

    ``font`` is a typeface name, ``size`` points, ``color`` a hex string
    like ``"DC2626"`` (a leading ``#`` is fine). ``align`` ("left",
    "center", "right") applies when the style is a whole text box's and is
    ignored inline.

    Give styles names in ``Theme(styles={...})`` to use them by name:
    ``TextBox(..., style="callout")``, ``text_style="callout"`` on the
    "image_text" and "text" slides, or ``Span("718 °C", style="callout")``.
    """

    font: Optional[str] = None
    size: Optional[float] = None
    color: Optional[str] = None
    bold: Optional[bool] = None
    italic: Optional[bool] = None
    underline: Optional[bool] = None
    align: Optional[str] = None

    def __post_init__(self) -> None:
        check_format(self, "TextStyle")
        if self.align not in _ALIGNS + (None,):
            raise ValueError(f"TextStyle align must be one of {_ALIGNS}, not {self.align!r}")

    def __repr__(self) -> str:
        set_fields = ", ".join(f"{f.name}={getattr(self, f.name)!r}" for f in dataclasses.fields(self)
                               if getattr(self, f.name) is not None)
        return f"TextStyle({set_fields})"

    def merged(self, other: Optional["TextStyle"]) -> "TextStyle":
        """This style with ``other``'s set fields on top."""
        if other is None:
            return self
        changes = {f.name: getattr(other, f.name) for f in dataclasses.fields(other)
                   if getattr(other, f.name) is not None}
        return dataclasses.replace(self, **changes)


StyleRef = Union[str, TextStyle]


@dataclass
class Theme:
    """Fonts, sizes (points) and colors (hex strings like ``"1F2937"``).

    ``title_font`` and ``title_bold`` set the look of slide titles
    (``title_font=None`` uses ``font``). In the text boxes unideck draws,
    ``line_spacing`` is a multiple of single spacing, ``paragraph_spacing``
    the space before each paragraph after the first as a multiple of the
    text size, ``bullet_chars`` the bullet for each level (the last one
    for any deeper; a single string for every level), ``bullet_indent``
    the indent per level in inches and ``sub_bullet_step`` how many points
    smaller each level's text is (never below 8).

    ``styles`` gives :class:`TextStyle` looks names to use them by. The
    built-in names are "title" (slide titles), "title_slide" (the title
    slide's title), "subtitle", "body" (text boxes), "caption", "takeaway"
    (the takeaway box under a slide's content, centered body text), "code"
    (Markdown code in backticks, set in Consolas), "table" (table cells, in
    ``table_size``) and "table_header" (a table's header row, white and
    bold); they take their font, size, color and weight from the fields
    here, and a style given under one of those names is laid over it, e.g.
    ``styles={"caption": TextStyle(italic=True)}``.
    With a template, slide titles and subtitles keep the template's look.
    """

    font: Optional[str] = "Calibri"  # None leaves the typeface to the template
    title_size: int = 32
    title_slide_size: int = 44
    subtitle_size: int = 22
    body_size: int = 18
    caption_size: int = 14
    table_size: int = 14
    title_color: str = "1F2937"
    text_color: str = "374151"
    muted_color: str = "6B7280"
    accent_color: str = "2563EB"
    takeaway_fill: str = "EFF6FF"  # the takeaway box's fill; its border is accent_color
    background_color: Optional[str] = None  # None keeps the default white
    title_font: Optional[str] = None  # None uses font
    title_bold: bool = True
    line_spacing: float = 1.0  # a multiple of single spacing
    paragraph_spacing: float = 0.4  # space before each paragraph after the first, times the text size
    bullet_chars: Sequence[str] = ("•", "–")  # one per level, the last for any deeper
    bullet_indent: float = 0.3  # inches per bullet level
    sub_bullet_step: float = 2  # points smaller per bullet level, down to 8
    styles: Dict[str, TextStyle] = field(default_factory=dict)

    def __post_init__(self) -> None:
        if isinstance(self.bullet_chars, str):
            self.bullet_chars = (self.bullet_chars,)
        self.bullet_chars = tuple(self.bullet_chars)
        if not self.bullet_chars or not all(isinstance(c, str) and c for c in self.bullet_chars):
            raise ValueError(f"Theme bullet_chars must be one or more non-empty strings, not {self.bullet_chars!r}")
        if not (_is_number(self.line_spacing) and self.line_spacing > 0):
            raise ValueError(f"Theme line_spacing must be a positive number, not {self.line_spacing!r}")
        for name in ("paragraph_spacing", "bullet_indent", "sub_bullet_step"):
            if not (_is_number(getattr(self, name)) and getattr(self, name) >= 0):
                raise ValueError(f"Theme {name} must be a number, 0 or more, not {getattr(self, name)!r}")
        for name, style in self.styles.items():
            if not isinstance(name, str) or not name:
                raise ValueError(f"Theme style names must be non-empty strings, not {name!r}")
            if not isinstance(style, TextStyle):
                raise TypeError(f"Theme style {name!r} must be a TextStyle, not {type(style).__name__}")

    def style(self, ref: StyleRef) -> TextStyle:
        """The style named ``ref`` (built-in or from ``styles``), or ``ref``
        itself if it's a :class:`TextStyle`. Fields it leaves unset stay None."""
        if isinstance(ref, TextStyle):
            return ref
        builtin = self._builtin_styles()
        if ref not in builtin and ref not in self.styles:
            known = ", ".join(repr(n) for n in self.style_names)
            raise ValueError(f"No text style {ref!r}; the theme has {known} (add more with Theme(styles=...))")
        return builtin.get(ref, TextStyle()).merged(self.styles.get(ref))

    @property
    def style_names(self):
        """Every style name this theme knows, built-in ones first."""
        return list(dict.fromkeys([*self._builtin_styles(), *self.styles]))

    def _builtin_styles(self) -> Dict[str, TextStyle]:
        return {
            "title": TextStyle(font=self.title_font, size=self.title_size, color=self.title_color,
                               bold=self.title_bold),
            "title_slide": TextStyle(font=self.title_font, size=self.title_slide_size, color=self.title_color,
                                     bold=self.title_bold, align="center"),
            "subtitle": TextStyle(size=self.subtitle_size, color=self.muted_color, align="center"),
            "body": TextStyle(size=self.body_size, color=self.text_color),
            "caption": TextStyle(size=self.caption_size, color=self.muted_color, align="center"),
            "takeaway": TextStyle(size=self.body_size, color=self.text_color, align="center"),
            "code": TextStyle(font="Consolas"),
            "table": TextStyle(size=self.table_size, color=self.text_color),
            "table_header": TextStyle(size=self.table_size, color="FFFFFF", bold=True),
        }


def _is_number(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def check_format(obj, what: str) -> None:
    """Check (and normalize) the formatting fields shared by TextStyle and Span."""
    if obj.color is not None:
        color = obj.color.lstrip("#") if isinstance(obj.color, str) else None
        if color is None or not re.fullmatch(r"[0-9A-Fa-f]{6}", color):
            raise ValueError(f"{what} color must be a hex string like 'DC2626', not {obj.color!r}")
        object.__setattr__(obj, "color", color.upper())
    if obj.size is not None and (isinstance(obj.size, bool) or not isinstance(obj.size, (int, float)) or obj.size <= 0):
        raise ValueError(f"{what} size must be a positive number of points, not {obj.size!r}")
    for name in ("bold", "italic", "underline"):
        if getattr(obj, name) not in (None, True, False):
            raise ValueError(f"{what} {name} must be True, False or None, not {getattr(obj, name)!r}")
    if obj.font is not None and not isinstance(obj.font, str):
        raise ValueError(f"{what} font must be a typeface name, not {obj.font!r}")
