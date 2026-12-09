"""User-defined slide templates: named image and text regions laid out below the title."""

from __future__ import annotations

import inspect
import keyword
import math
import os
import re
import warnings
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Union

from .theme import StyleRef, TextStyle

_ALIGNS = ("left", "center", "right")
_ANCHORS = ("top", "middle", "bottom")
_RESERVED = ("deck", "title", "notes", "placeholders")
_AREAS = ("content", "slide")
DEFAULT_GAP = 0.3  # inches, as between the built-in templates' regions


@dataclass(frozen=True)
class ImageSlot:
    """An image region of a :class:`SlideTemplate`.

    ``name`` is the keyword the slide takes for the image. ``left``, ``top``,
    ``width`` and ``height`` are fractions (0 to 1) of ``area``:

    - "content" (the default): the area below the slide title (with a
      PowerPoint template, its content placeholder). Neighboring regions
      are the template's ``gap`` apart, and the region moves with the rest
      of the slide when a title or takeaway is added or removed.
    - "slide": the whole slide, from its top left corner, for anything
      outside the content area: a footer, a logo, a side panel. The region
      is exactly where its fractions say, with no gap, and stays there.

    The image is scaled to fit without distortion and centered. Slots are
    numbered (:attr:`ImageShape.slot`) in the order the template lists them.
    """

    name: str
    left: float = 0.0
    top: float = 0.0
    width: float = 1.0
    height: float = 1.0
    area: str = "content"


@dataclass(frozen=True)
class TextBox:
    """A text region of a :class:`SlideTemplate`.

    ``name``, the position and ``area`` are as for :class:`ImageSlot`.
    ``style`` is the name of a theme style, such as "body" (the theme's body size and
    text color, left aligned), "caption" (the caption size, muted and
    centered) or one of your own from ``Theme(styles=...)``, or a
    :class:`TextStyle`. ``size`` (points), ``align`` ("left", "center",
    "right") and ``anchor`` ("top", "middle", "bottom") override the style.
    """

    name: str
    left: float = 0.0
    top: float = 0.0
    width: float = 1.0
    height: float = 1.0
    style: StyleRef = "body"
    size: Optional[float] = None
    align: Optional[str] = None
    anchor: str = "top"
    area: str = "content"


@dataclass(frozen=True)
class TableSlot:
    """A table region of a :class:`SlideTemplate`.

    ``name`` and the position are as for :class:`ImageSlot`. The slide takes
    the table's data under ``name``: a :class:`Table`, or anything a Table
    takes (a pandas DataFrame, a dict of columns, a list of rows, ...). The
    table is as wide as the region and starts at its top, and its rows are
    as tall as their text needs; if that's taller than the region, it's
    handled as ``Deck(overflow=...)`` says. ``slide.tables[name]`` formats
    it, and :meth:`Slide.set_table` replaces its data. ``area`` is as for
    :class:`ImageSlot`.
    """

    name: str
    left: float = 0.0
    top: float = 0.0
    width: float = 1.0
    height: float = 1.0
    area: str = "content"


Region = Union[ImageSlot, TextBox, TableSlot]


class SlideTemplate:
    """A slide layout of your own, for :meth:`Deck.add_slide`.

    Parameters
    ----------
    name:
        What the template is called in :meth:`Deck.add_slide`.
    regions:
        :class:`ImageSlot`, :class:`TextBox` and :class:`TableSlot` regions, positioned as
        fractions of the area below the slide title (with a PowerPoint
        template, its content placeholder). Neighboring regions are ``gap``
        apart. A region with ``area="slide"`` is positioned as fractions of
        the whole slide instead, so it can go anywhere: below the content
        area, beside it, over the title.
    gap:
        Space between neighboring regions, in inches (default 0.3, as on
        the built-in templates). Regions at the edge of the area stay flush
        with it, and equal fractions still give equal-sized regions.
        Smaller gaps pack grids tighter; ``gap=0`` places regions exactly
        where their fractions say.

    Notes
    -----
    The slide takes ``title``, ``notes`` and one keyword per region name,
    all optional and all fillable later: an image left out leaves its slot
    empty, and a text or table left out leaves no text box or table until
    :meth:`Slide.set_text` or :meth:`Slide.set_table` adds it. Register the template with
    :meth:`Deck.add_slide_template` to give it a number, or pass it to
    :meth:`Deck.add_slide` directly.

    Examples
    --------
    ``three_up = SlideTemplate("three_up", [ImageSlot("a", 0, 0, 1/3, 1), ImageSlot("b", 1/3, 0, 1/3, 1), ImageSlot("c", 2/3, 0, 1/3, 1)])``
    ``deck.add_slide_template(three_up)  # -> 7``
    ``deck.add_slide(7, a=fig1, b=fig2, c=fig3, title="Three engines")``
    ``SlideTemplate("chart_footer", [ImageSlot("chart"), TextBox("footer", 0.05, 0.93, 0.6, 0.06, area="slide")])``

    :meth:`from_slide` makes a template from a slide of an existing presentation.
    """

    def __init__(self, name: str, regions: Sequence[Region], *, gap: float = DEFAULT_GAP) -> None:
        self._copy = None  # the SlideCopy of a template made by from_slide
        self._setup(name, regions, gap)
        if not self.regions:
            raise ValueError(f"SlideTemplate {name!r} has no regions")

    @classmethod
    def from_slide(cls, presentation, slide: int = 0, *, name: Optional[str] = None,
                   names: Optional[Dict[str, Optional[str]]] = None) -> "SlideTemplate":
        """A slide template copied from a slide of an existing presentation.

        Slides of the template look like the original: its background, and the
        shapes, logos and lines on it and on its layout and master, are
        copied onto each one, at the same places on the slide (scaled if the
        deck's slides are another size). Its pictures become image slots and
        its text becomes text options, styled as on the original. Theme
        colors and fonts and inherited styles are written out, so the slides
        look the same in any deck, with or without a PowerPoint template.

        Parameters
        ----------
        presentation:
            A .pptx file (path or file object), a python-pptx
            ``Presentation`` or a :class:`Deck`.
        slide:
            Which slide, counting from 0; negative counts from the end.
        name:
            What the template is called in :meth:`Deck.add_slide`. Defaults to
            the file name and slide number, e.g. "review_3".
        names:
            Option names for the slide's shapes, by the shape names in
            PowerPoint's selection pane: ``{"TextBox 4": "summary"}``. None
            keeps a shape as it is, text and all (``{"Logo": None}``), and
            a shape holding no picture or text can be named to take text.

        Notes
        -----
        By default the pictures are ``image``, ``image_2``, ... and the
        text ``text``, ``text_2``, ... in reading order (top to bottom, then
        left to right); the title placeholder is ``title`` and a subtitle
        placeholder ``subtitle``. Shapes holding text or a picture inside
        a group stay as they are. Every option may be left out: an image
        leaves an empty slot, and text left out leaves no text box. Charts,
        media and embedded objects can't be copied and are left out, with
        a warning. ``deck.help(template)`` lists the options.

        Examples
        --------
        ``template = SlideTemplate.from_slide("review.pptx", 2)``
        ``deck.add_slide_template(template)``
        ``deck.add_slide(template.name, title="EGT", image=fig, text=["Peak 718 °C"])``
        """
        from pptx import Presentation

        from .slide_copy import SlideCopy

        path = os.fspath(presentation) if isinstance(presentation, (str, os.PathLike)) else None
        prs = getattr(presentation, "prs", presentation)  # a Deck's presentation
        if not hasattr(prs, "slide_layouts"):
            prs = Presentation(presentation)
        count = len(prs.slides)
        if isinstance(slide, bool) or not isinstance(slide, int):
            raise TypeError(f"slide must be a slide number (counting from 0), not {slide!r}")
        if not -count <= slide < count:
            where = repr(path) if path else "The presentation"
            raise IndexError(f"{where} has {count} slide(s), no slide {slide} (slides count from 0)")
        index = slide % count
        source = SlideCopy(prs, index, dict(names or {}))
        if source.skipped:
            warnings.warn(f"Left out of the copy of slide {index}, as charts, media and embedded objects "
                          f"can't be copied: {', '.join(map(repr, source.skipped))}", stacklevel=2)
        if not source.regions and not source.title:
            raise ValueError(f"Slide {index} has no pictures or text to fill in")
        if name is None:
            stem = os.path.splitext(os.path.basename(path))[0] if path else "slide"
            name = f"{stem}_{index}"
        template = cls.__new__(cls)
        template._copy = source
        template._origin = (repr(path) if path else "<presentation>", index)
        kinds = {"image": ImageSlot, "text": TextBox, "table": TableSlot}
        regions = [kinds[role](option, *_fractions(box, source.size)) for option, role, box in source.regions]
        template._setup(name, regions, 0, title=source.title)
        return template

    @classmethod
    def from_layouts(cls, presentation, layouts: Optional[Sequence[str]] = None) -> List["SlideTemplate"]:
        """One slide template per slide layout, named as the layout, with an
        option per placeholder named as the placeholder.

        Made for templates exported from the Template Designer, which add a
        sample slide for each layout, but it works on any presentation: each
        layout's template is copied (as by :meth:`from_slide`) from the last
        slide that uses it. :class:`Deck` does this itself for
        ``Deck(template="my.design.json")``.

        Parameters
        ----------
        presentation:
            A .pptx file (path or file object), a python-pptx
            ``Presentation`` or a :class:`Deck`.
        layouts:
            The names of the layouts to take. Default: every layout a slide
            uses.

        Notes
        -----
        A template's name is its layout's name, exactly as written ("Two
        Charts"); :meth:`Deck.add_slide` also finds it by "two_charts". Each
        placeholder's option is its name (the designer's element name, or
        the name in PowerPoint's selection pane) in lower case with spaces
        and other characters as underscores: "Left Chart" is ``left_chart``,
        "Caption 1" is ``caption_1``. A title placeholder is always
        ``title``. Picture and chart placeholders take an image, table
        placeholders a table, the others text. The same names work as
        attributes of the slides made, as ``slide.left_chart``. Names that
        can't be keywords get the kind as a suffix ("Notes" is
        ``notes_text``), and repeats a number (``caption_2``). Layouts no
        slide uses are left out, and so, with a warning, are those with
        nothing to fill in.

        Examples
        --------
        ``for template in SlideTemplate.from_layouts("designed.pptx"):``
        ``    deck.add_slide_template(template, replace=True)``
        ``deck.add_slide("Two Charts", title="EGT", left_chart=fig1, right_chart=fig2)``
        """
        from pptx import Presentation

        from .slide_copy import _TITLES, _placeholder_key
        from .slide_copy import options as slide_options

        prs = getattr(presentation, "prs", presentation)  # a Deck's presentation
        if not hasattr(prs, "slide_layouts"):
            prs = Presentation(presentation)
        last = {}  # layout part name -> the last slide using it, counting from 0
        for i, slide in enumerate(prs.slides):
            last[slide.slide_layout.part.partname] = i
        found = [(layout.name, last[layout.part.partname]) for master in prs.slide_masters
                 for layout in master.slide_layouts if layout.part.partname in last]
        if layouts is not None:
            wanted = list(layouts)
            missing = [n for n in wanted if n not in {name for name, _ in found}]
            if missing:
                raise ValueError(f"No slide uses a layout named {', '.join(map(repr, missing))}; "
                                 f"the layouts with slides are {', '.join(repr(n) for n, _ in found) or 'none'}")
            found = [(name, i) for name, i in found if name in wanted]

        from pptx.slide import Slide as PptxSlide

        from .deck import Slide

        templates, taken = [], set()
        for layout_name, index in found:
            name, n = layout_name, 1
            while _template_key(name) in taken:
                n += 1
                name = f"{layout_name} ({n})"
            if name != layout_name:
                warnings.warn(f"Two layouts are named {layout_name!r}; the second one's template is {name!r}",
                              stacklevel=2)
            shapes = slide_options(prs.slides[index])
            counts: Dict[str, int] = {}
            for _, _, shape in shapes:
                counts[shape.name] = counts.get(shape.name, 0) + 1
            names, used = {}, set(_RESERVED)
            for _, role, shape in shapes:
                ph = _placeholder_key(shape._element)
                if ph and ph[0] in _TITLES or counts[shape.name] > 1:
                    continue  # the title stays "title"; shapes sharing a name get the default names
                option = names[shape.name] = _option_name(shape.name, role, used)
                if hasattr(Slide, option) or hasattr(PptxSlide, option):
                    warnings.warn(f"Layout {layout_name!r}: slide.{option} is taken by the slide itself; "
                                  f"use slide.text_boxes / images / tables[{option!r}] for {shape.name!r}",
                                  stacklevel=2)
            try:
                template = cls.from_slide(prs, index, name=name, names=names)
            except ValueError as exc:
                if "no pictures or text" not in str(exc):
                    raise
                warnings.warn(f"Layout {layout_name!r} has nothing to fill in, so it has no template",
                              stacklevel=2)
                continue
            taken.add(_template_key(name))
            templates.append(template)
        return templates

    def _setup(self, name: str, regions: Sequence[Region], gap: float, *, title: bool = True) -> None:
        if not isinstance(name, str) or not name:
            raise ValueError("A SlideTemplate needs a name")
        if isinstance(gap, bool) or not isinstance(gap, (int, float)) or not (math.isfinite(gap) and gap >= 0):
            raise ValueError(f"SlideTemplate {name!r}: gap must be a number of inches, 0 or more, not {gap!r}")
        self.gap = gap
        self.name = name
        self.regions = tuple(regions)
        seen = set()
        for r in self.regions:
            _check_region(name, r)
            if r.name in seen:
                raise ValueError(f"SlideTemplate {name!r} has two regions named {r.name!r}")
            seen.add(r.name)
        # add_slide checks options against this, as for the built-in templates,
        # and help reads it; the annotations mark which options are images.
        kw = inspect.Parameter.KEYWORD_ONLY
        options = [("title", "str")] if title else []
        options += [*((r.name, _annotation(r)) for r in self.regions), ("notes", "str")]
        self.__signature__ = inspect.Signature(
            [inspect.Parameter("deck", inspect.Parameter.POSITIONAL_ONLY)]
            + [inspect.Parameter(n, kw, default=None, annotation=a) for n, a in options]
        )

    def __call__(self, deck, **options):
        return deck._custom_slide(self, **options)

    def __repr__(self) -> str:
        if self._copy is not None:
            return f"SlideTemplate.from_slide({self._origin[0]}, {self._origin[1]}, name={self.name!r})"
        gap = "" if self.gap == DEFAULT_GAP else f", gap={self.gap!r}"
        return f"SlideTemplate({self.name!r}, {list(self.regions)!r}{gap})"


def _template_key(name: str) -> str:
    """A template name as add_slide also finds it: lower case, with spaces
    and other characters as single underscores ("Two Images" is "two_images")."""
    return re.sub(r"\W+", "_", name).strip("_").lower()


def _option_name(name: str, role: str, used: set) -> str:
    """The option for a shape named ``name`` (see
    :meth:`SlideTemplate.from_layouts`), not one of ``used``, which it joins."""
    option = re.sub(r"\W+", "_", name).strip("_").lower() or role
    if option[0].isdigit():
        option = f"{role}_{option}"
    if not option.isidentifier():
        option = role
    if keyword.iskeyword(option) or option in _RESERVED or option == "template":  # add_slide's own parameter
        option = f"{option}_{role}"
    base, n = option, 1
    while option in used:
        n += 1
        option = f"{base}_{n}"
    used.add(option)
    return option


def _fractions(box, size):
    """An EMU ``(left, top, width, height)`` box as fractions of a slide ``size``."""
    left, top, width, height = box
    return left / size[0], top / size[1], width / size[0], height / size[1]


def _annotation(region: Region) -> str:
    if isinstance(region, ImageSlot):
        return "Optional[ImageLike]"
    return "Optional[TableLike]" if isinstance(region, TableSlot) else "Optional[TextLike]"


def _check_region(template: str, r) -> None:
    if not isinstance(r, (ImageSlot, TextBox, TableSlot)):
        raise TypeError(f"SlideTemplate {template!r}: regions must be ImageSlot, TextBox or TableSlot, not {r!r}")
    if not r.name.isidentifier() or r.name in _RESERVED:
        raise ValueError(f"SlideTemplate {template!r}: {r.name!r} can't be a region name")
    if r.area not in _AREAS:
        raise ValueError(f"SlideTemplate {template!r}: region {r.name!r} area must be one of {_AREAS}, "
                         f"not {r.area!r}")
    of = "the whole slide" if r.area == "slide" else "the content area below the title"
    for start, size, what in ((r.left, r.width, "left/width"), (r.top, r.height, "top/height")):
        if not (0 <= start < 1 and 0 < size and start + size <= 1 + 1e-9):
            hint = "" if r.area == "slide" else "; to place it outside the content area, give it area=\"slide\""
            raise ValueError(f"SlideTemplate {template!r}: region {r.name!r} {what} must stay within 0 to 1, "
                             f"as fractions of {of}{hint}")
    if isinstance(r, TextBox):
        if not (isinstance(r.style, TextStyle) or isinstance(r.style, str) and r.style):
            raise ValueError(f"SlideTemplate {template!r}: region {r.name!r} style must be a style name or a TextStyle")
        for value, allowed, what in ((r.align, _ALIGNS + (None,), "align"), (r.anchor, _ANCHORS, "anchor")):
            if value not in allowed:
                raise ValueError(f"SlideTemplate {template!r}: region {r.name!r} {what} must be one of {allowed}")
