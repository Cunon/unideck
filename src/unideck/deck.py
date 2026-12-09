"""Deck: the main entry point for building presentations."""

from __future__ import annotations

import copy
import difflib
import inspect
import io
import math
import numbers
import os
import sys
import warnings
from dataclasses import dataclass, replace
from itertools import islice
from typing import Dict, Iterable, List, Optional, Sequence, Union

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn

from ._help import show_help
from .demo import fill_demo
from .draw import TextMeasure
from .images import ImageLike, render_image
from .tables import Table, TableLike, TableShape, build_table, default_grid, found_tables
from .templates import ImageSlot, SlideTemplate, TableSlot, TextBox, _template_key
from .render import ENGINES, RenderError, grid, render_slides, show_image
from .sections import DEFAULT_NAME, Section, assign_slides, read_sections, write_sections
from .shapes import NO_CROP, ImageShape, TextBoxShape, found_shapes, place_picture, set_alt_text
from .slide_copy import _PARAGRAPH, _bulleted, _put
from .text import TextLike, fill_placeholder, fill_text_frame, first_line_format
from .theme import StyleRef, TextStyle, Theme

PathLike = Union[str, "os.PathLike[str]"]
SlideRef = Union[int, "Slide"]
TemplateRef = Union[int, str, SlideTemplate]

_BLANK_LAYOUT = 6  # "Blank" in python-pptx's default template
_MARGIN = Inches(0.5)
_GAP = Inches(0.3)
_TITLE_TOP = Inches(0.35)
_TITLE_HEIGHT = Inches(0.9)
_TAKEAWAY_HEIGHT = Inches(0.55)  # a line of body text
_TAKEAWAY_BORDER = 0.75  # points
_PREVIEW_WIDTH = 960  # pixels
_OVERFLOW = ("warn", "shrink", "ignore")
# Autofit steps for overflow="shrink", largest first: (font scale, line spacing cut).
_SHRINK_STEPS = [(s / 1000, 0.0 if s > 900 else 0.1 if s > 800 else 0.2) for s in range(975, 499, -25)]
_FITS = 0.01  # text this much (a fraction of its box) too tall still counts as fitting
_TEMPLATE_FIT = "_unideck_template_fit"  # on a copied template's text shape: its autofit (see Deck._fit_shape)

_TITLE_TYPES = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
_SUBTITLE_TYPES = (PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY)
_CONTENT_TYPES = (PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.PICTURE)
_FOOTER_TYPES = (PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.SLIDE_NUMBER)


class TextOverflowWarning(UserWarning):
    """Text is too tall for its box on a slide; see ``Deck(overflow=...)``."""


class _TextSpot:
    """Where one text option of a slide goes, so :meth:`Slide.set_text` can
    rewrite it."""

    def __init__(self, make=None) -> None:
        # make(text) writes text into a new shape and returns it, or a
        # (shape, refill) pair; refill(text) rewrites a placeholder in place.
        self.make = make
        self.shape = None
        self.refill = None
        self.rule = None  # a slide title's accent rule, which goes when the title does
        self.prompt = None  # the empty placeholder standing in while there's no shape (Deck placeholders=True)

    def write(self, text: Optional[TextLike]) -> None:
        """Put ``text`` here, or with None take the text away."""
        if self.prompt is not None:
            _remove_shape(self.prompt)
            self.prompt = None
        if text is None:
            for shape in (self.shape, self.rule):
                if shape is not None:
                    _remove_shape(shape)
            self.shape = self.refill = self.rule = None
        elif self.refill is not None:
            self.refill(text)
        else:
            old = self.shape
            made = self.make(text)
            self.shape, self.refill = made if isinstance(made, tuple) else (made, None)
            if old is not None:  # the new shape takes the old one's place in the stacking order
                old._element.addprevious(self.shape._element)
                old._element.getparent().remove(old._element)


@dataclass
class _Box:
    left: int
    top: int
    width: int
    height: int

    @property
    def right(self) -> int:
        return self.left + self.width

    @property
    def bottom(self) -> int:
        return self.top + self.height


class Slide:
    """One slide in a :class:`Deck`.

    Remembers the image slots unideck laid out on the slide, so pictures can
    be swapped or filled in later with :meth:`set_image`, by the template's
    image option names. Slots are numbered left to right from 0. :attr:`text_boxes`, :attr:`images` and
    :attr:`tables` give its text boxes, pictures and tables as objects
    whose attributes (``font_size``, ``border_linestyle``, ...) change their
    formatting, and :meth:`set_table` replaces a table's data.
    :meth:`add_text_box` adds a text box of your own. The python-pptx
    slide is ``.pptx``; any other
    attribute (``shapes``, ``notes_slide``, ...) is looked up on it, and
    failing that among the slide's options, so ``slide.caption`` is
    ``slide.text_boxes["caption"]`` (or ``images`` or ``tables``).

    In Jupyter a slide shows a picture of itself when it ends a cell (see
    :meth:`Deck.render`).
    """

    def __init__(self, deck: "Deck", pptx_slide, boxes: Sequence[_Box] = ()) -> None:
        self.pptx = pptx_slide
        self._deck = deck
        self._boxes = [replace(box) for box in boxes]  # moved by ImageShape, unlike the layout's (see _layout)
        self._pictures = [None] * len(self._boxes)
        # Per slot, None or a function that finishes a new picture (its
        # look and stacking order) on a slide copied by SlideTemplate.from_slide.
        self._finishers: List = [None] * len(self._boxes)
        # Set by Deck.add_slide: the template's builder and the options given,
        # less images (the slots hold those, and figures shouldn't be kept).
        self._template = None
        self._options: Dict = {}
        # Where each text option went, for set_text: {"title": spot, "takeaway": spot, ...}.
        self._spots: Dict = {}
        # What was set through text_boxes and images, by spot key and by slot,
        # to set again on the shapes that replace theirs.
        self._text_formats: Dict = {}
        self._image_formats: List[Dict] = [{} for _ in self._boxes]
        self._fits = ["contain"] * len(self._boxes)  # how each slot's picture fills it (ImageShape.fit)
        self._crops = [NO_CROP] * len(self._boxes)  # what's cut off each slot's picture first
        # Where each table option went ({"table": spot}; each spot's box is its
        # region), what was set through slide.tables, and each table's lines.
        self._tables: Dict = {}
        self._table_formats: Dict = {}
        self._table_grids: Dict = {}
        # Set by Deck._place: how to lay the slide out, what's left for it with
        # a title and without, and where things are now, for set_text.
        self._layout = None
        # Without Deck placeholders=True, None; with it, the empty placeholder
        # in each empty image slot, by slot. Text and tables keep theirs in their spots.
        self._prompts: Optional[Dict] = None
        # The text options added by add_text_box, in the order added (their spots are in _spots).
        self._added: List[str] = []

    @property
    def text_boxes(self) -> Dict:
        """The slide's text options as :class:`TextBoxShape` objects, by name.

        Their attributes read and change the formatting: ``font``,
        ``font_size``, ``font_color``, ``bold``, ``italic``, ``underline``,
        ``align``, ``anchor``, ``fill_color``, ``border_color``,
        ``border_width`` and ``border_linestyle``. Names are the template's
        text options ("title", "text", "takeaway", ...), then the boxes
        added with :meth:`add_text_box`. Options given no text are listed too, and take what's set on them
        when :meth:`set_text` adds text.

        On a slide unideck didn't make (one kept by
        :meth:`Deck.from_presentation`), they're the shapes holding text
        and the text placeholders, named as :meth:`SlideTemplate.from_slide`
        would name them: "title", "subtitle", then "text", "text_2", ...
        top to bottom, then left to right. ``text_boxes["text"].shape.name``
        is a shape's name in PowerPoint's selection pane.

        ``slide.text_boxes["text"].font_size = 20``
        """
        if self._template is None:
            added = {self._spots[key].shape.shape_id for key in self._added if self._spots[key].shape is not None}
            return {**found_shapes(self, exclude=added)[0], **{key: TextBoxShape(self, key) for key in self._added}}
        return {key: TextBoxShape(self, key) for key in self._spots}

    @property
    def images(self) -> Dict[str, ImageShape]:
        """The slide's image slots as :class:`ImageShape` objects, by option name.

        Their attributes read and change where the slot is (``left``,
        ``top``, ``width``, ``height``), how the picture fills it (``fit``:
        "contain", "cover" or "stretch") and is cropped (``crop_left``,
        ...), its ``alt_text`` and its border: ``border_color``,
        ``border_width`` and ``border_linestyle``. Empty slots are listed
        too, and give their place, fit, crop and border to the picture
        :meth:`set_image` puts there. Names are the template's image
        options ("image", "left_image", "right_image", ...).

        On a slide unideck didn't make (one kept by
        :meth:`Deck.from_presentation`), they're its pictures and picture
        placeholders, named as :meth:`SlideTemplate.from_slide` would name
        them: "image", "image_2", ... top to bottom, then left to right.

        ``slide.images["image"].border_linestyle = "dash"``
        """
        if self._template is None:
            return found_shapes(self)[1]
        return {name: ImageShape(self, slot, name=name) for slot, name in enumerate(self._image_options())}

    @property
    def tables(self) -> Dict[str, TableShape]:
        """The slide's tables as :class:`TableShape` objects, by option name.

        A "table" slide's table is ``tables["table"]``, and a
        :class:`TableSlot`'s goes by its name. Their attributes read and
        change the table's formatting (``header_fill``, ``band_color``,
        ``grid``, ``column_widths``, ...), and ``cell(r, c)``, ``row(r)``,
        ``column(c)``, ``header`` and ``body`` format some of its cells.
        Options given no data are listed too, and take what's set on them
        when :meth:`set_table` adds data.

        On a slide unideck didn't make (one kept by
        :meth:`Deck.from_presentation`), they're its tables, named "table",
        "table_2", ... top to bottom, then left to right.

        ``slide.tables["table"].header_fill = "1E3A8A"``
        """
        if self._template is None:
            return found_tables(self)
        return {name: TableShape(self, name) for name in self._tables}

    def set_table(self, **tables) -> None:
        """Replace tables' data, by the option names of the slide's template.

        ``slide.set_table(table=new_df)`` puts the new data in the table's
        place, formatted as the old table was (see :class:`TableShape`).
        A value is a :class:`Table`, or anything a Table takes; None removes
        the table, and a table left out when the slide was made can be added.
        """
        for name in tables:
            if name not in self._tables:
                self._no_table_option(name)
        changed = []
        for name, data in tables.items():
            spot = self._tables[name]
            spot.write(None if data is None else Table.of(data))
            self._table_grids[name] = default_grid()  # the new table's lines, until replayed
            view = TableShape(self, name)
            view._reapply()
            if spot.shape is not None:
                changed.append(spot)
            if data is None:
                self._options.pop(name, None)
            else:
                self._options[name] = data
        for spot in changed:
            self._deck._fit_table(self.pptx, spot.shape, spot.box.height, self._index)
        self._sync_prompts()

    def _no_table_option(self, name: str):
        have = ", ".join(map(repr, self._tables)) or "none"
        if self._template is None:
            raise TypeError(f"set_table() got {name!r}, but this slide wasn't made with add_slide, so its tables "
                            "can be formatted through slide.tables but not replaced")
        raise TypeError(f"set_table() got an unknown option {name!r}; this slide's tables are {have}")

    @property
    def slide_template(self) -> Optional[str]:
        """The name of the template the slide was made as, e.g. "image_text"."""
        return getattr(self._template, "name", None) or _builder_names.get(self._template)

    @property
    def slots(self) -> int:
        """How many image slots the slide has."""
        return len(self._boxes)

    @property
    def pictures(self) -> Dict:
        """The picture shape of each image option, by name, or None where
        its slot is empty: ``slide.pictures["image"]``. On a slide unideck
        didn't make, its pictures, named as in :attr:`images`."""
        return {name: view.shape for name, view in self.images.items()}

    def set_image(self, *, alt_text: Union[str, Dict[str, str], None] = None, **images) -> None:
        """Change the slide's images, by the option names of its template.

        ``slide.set_image(left_image=a, right_image=b)`` puts each image in its option's
        slot, replacing any picture already there; None empties the slot.
        A new picture is cropped and fitted to its slot as the slot's
        ``crop_*`` and ``fit`` say (see :attr:`images`; scaled to fit
        inside, by default) and takes the border set on the slot.
        ``alt_text`` describes the new pictures for screen readers: a
        string when one image is given, or a dict of strings by option
        name. :attr:`pictures` gives the new picture shapes.
        """
        names = self._image_options()
        for name in images:
            if name not in names:
                self._no_image_option(name, names)
        given = [name for name, image in images.items() if image is not None]
        if isinstance(alt_text, str):
            if len(given) != 1:
                raise TypeError(f"alt_text is one string, but {len(given)} images were given; "
                                "pass a dict of strings by option name")
            alt_text = {given[0]: alt_text}
        elif alt_text is None:
            alt_text = {}
        elif isinstance(alt_text, dict):
            for name, text in alt_text.items():
                if name not in given:
                    raise ValueError(f"alt_text has {name!r}, but no image was given for it")
                if not isinstance(text, str):
                    raise TypeError(f"alt_text[{name!r}] must be a string, not {type(text).__name__}")
        else:
            raise TypeError(f"alt_text must be a string, a dict of strings by option name or None, "
                            f"not {type(alt_text).__name__}")
        for name, image in images.items():
            slot = names.index(name)
            if image is None:
                self._clear_slot(slot)
            else:
                self._put_image(slot, image, alt_text.get(name))

    def _image_options(self) -> List[str]:
        """The names of the template's image options, by slot."""
        if self._template is None:
            return []
        params = inspect.signature(self._template).parameters
        return [name for name, param in params.items() if _is_image_option(param)]

    def _no_image_option(self, name: str, names: List[str], method: str = "set_image"):
        if self._template is None:
            raise TypeError(f"{method}() got {name!r}, but this slide wasn't made with add_slide, so it has no "
                            "image slots; change its pictures through slide.pptx")
        if name == "notes" or name in self._spots:
            raise ValueError(f"{name!r} is text; use slide.set_text({name}=...)")
        if name in self._tables:
            raise ValueError(f"{name!r} is a table; use slide.set_table({name}=...)")
        have = ", ".join(names) or "none"
        raise TypeError(f"{method}() got an unknown option {name!r}; this slide's image options are {have}")

    def _put_image(self, slot: int, image: ImageLike, alt_text: Optional[str] = None):
        """Put ``image`` in ``slot``, replacing any picture already there,
        and return the new picture shape."""
        self._clear_slot(slot)
        picture = self._deck._add_picture(self.pptx, image, self._boxes[slot], self._fits[slot], self._crops[slot])
        if self._finishers[slot] is not None:
            self._finishers[slot](picture)
        self._pictures[slot] = picture
        ImageShape(self, slot)._reapply()
        if alt_text is not None:
            set_alt_text(picture, alt_text)
        self._sync_prompts()
        return picture

    def clear_image(self, name: str) -> None:
        """Remove the picture of image option ``name``, leaving its slot empty.

        ``slide.clear_image("right_image")`` does what ``slide.set_image(right_image=None)``
        does. The slot keeps its place, fit, crop and border for the picture
        that fills it next.
        """
        names = self._image_options()
        if name not in names:
            self._no_image_option(name, names, "clear_image")
        self._clear_slot(names.index(name))

    def _clear_slot(self, slot: int) -> None:
        """Remove the picture in ``slot``, leaving the slot empty."""
        picture = self._pictures[slot]
        if picture is None:
            return
        rId = picture._element.blipFill.blip.rEmbed
        picture._element.getparent().remove(picture._element)
        # Drop the image from the file unless another picture still shows it.
        # (python-pptx's own reference count ignores r:embed, so count here.)
        part = self.pptx.part
        if rId not in part._element.xpath("//@r:embed | //@r:link | //@r:id"):
            part.drop_rel(rId)
        self._pictures[slot] = None
        self._sync_prompts()

    def set_text(self, **options) -> None:
        """Change the slide's text, by the option names of its template.

        ``slide.set_text(title="New title", text=["a", "b"])`` replaces the
        text, styled as when the slide was made; None removes it, and
        ``notes`` sets the speaker notes. Text boxes added with
        :meth:`add_text_box` are text options too. Any text the slide was made without
        can be added, and what's removed can come back. Adding or removing a
        title or takeaway moves the rest of the slide, to where it would be
        had the slide been made that way; what you moved through
        :attr:`text_boxes` or :attr:`images` stays where you put it. On a
        slide with a PowerPoint template, a title or subtitle needs a
        placeholder for it on the slide's layout.
        """
        writes = [(name, value) for name, value in options.items() if name != "notes"]
        for key, _ in writes:
            if key not in self._spots:
                self._no_text_option(key)

        laid = self._laid_out(dict(writes))  # no room for a change fails before anything changes

        changed = []
        for key, value in writes:
            spot = self._spots[key]
            spot.write(value)
            if spot.shape is not None:
                TextBoxShape(self, key)._reapply()
                changed.append(spot.shape)
        if "notes" in options:
            self.pptx.notes_slide.notes_text_frame.text = options["notes"] or ""
        for name, value in options.items():
            if value is None:
                self._options.pop(name, None)
            else:
                self._options[name] = value
        changed += self._move_to(laid)
        self._deck._fit_text(self.pptx, changed, self._index)
        self._sync_prompts()

    def add_text_box(self, name: str, left: float, top: float, width: float, height: float,
                     text: Optional[TextLike] = None, *,
                     font: Optional[str] = None, font_size: Optional[float] = None, font_color: Optional[str] = None,
                     bold: Optional[bool] = None, italic: Optional[bool] = None, underline: Optional[bool] = None,
                     align: Optional[str] = None, anchor: Optional[str] = None,
                     line_spacing: Optional[float] = None, space_before: Optional[float] = None,
                     space_after: Optional[float] = None,
                     margin: Optional[float] = None, margin_left: Optional[float] = None,
                     margin_top: Optional[float] = None, margin_right: Optional[float] = None,
                     margin_bottom: Optional[float] = None,
                     fill_color: Optional[str] = None, fill_transparency: Optional[float] = None,
                     border_color: Optional[str] = None, border_width: Optional[float] = None,
                     border_linestyle: Optional[str] = None) -> TextBoxShape:
        """Add a text box of your own to the slide, as a new text option ``name``.

        ``slide.add_text_box("note", 9, 6.4, 3.8, 0.6, "Preliminary", fill_color="FEF3C7",
        border_color="D97706", border_linestyle="dash")`` puts a box ``left``
        inches from the slide's left edge and ``top`` inches from its top,
        ``width`` by ``height`` inches, anywhere on the slide. It holds
        ``text`` (any text a text option takes: a string, read as Markdown
        by default, a list of bullets, a :class:`Span` or :class:`Rich`);
        left out, the box is added empty, for :meth:`set_text` to fill.

        The text starts in the theme's body look, and the keyword arguments
        format the box, as the :class:`TextBoxShape` attributes of the same
        names do (``deck.help("TextBoxShape")``); None leaves one as it is:

        - text: ``font``, ``font_size`` (points), ``font_color`` (hex, like
          "DC2626"), ``bold``, ``italic``, ``underline``, ``align`` ("left",
          "center", "right"), ``anchor`` ("top", the default, "middle",
          "bottom"), ``line_spacing`` (a multiple of single spacing) and
          ``space_before`` / ``space_after`` (points)
        - padding: ``margin``, or ``margin_left``, ``margin_top``,
          ``margin_right``, ``margin_bottom`` (inches)
        - fill: ``fill_color`` (hex) and ``fill_transparency`` (0, opaque,
          to 1, invisible; needs ``fill_color``)
        - border: ``border_color`` (hex), ``border_width`` (points) and
          ``border_linestyle`` ("solid", "dot", "square_dot", "dash",
          "dash_dot", "long_dash", "long_dash_dot", "long_dash_dot_dot")

        Too much text for the box is handled as ``Deck(overflow=...)`` says.

        From then on the box is one of the slide's text options:
        ``slide.set_text(note=...)`` changes or (with None) removes its
        text, keeping the formatting, and ``slide.text_boxes["note"]``
        reads and changes the formatting. It stays where it is when a title
        or takeaway added later moves the rest of the slide. Works on every
        slide, those kept by :meth:`Deck.from_presentation` included. To
        put the same box on many slides, give their template a
        :class:`TextBox` region instead.

        Returns the box's :class:`TextBoxShape`.
        """
        given = {key: value for key, value in locals().items() if key in _BOX_FORMATS and value is not None}
        if not isinstance(name, str) or not name.isidentifier():
            raise ValueError(f"add_text_box() name must be a Python identifier, like 'note', not {name!r}")
        taken = {"notes", *self._spots, *self._tables, *self._image_options(), *self.text_boxes, *self.images,
                 *self.tables}
        if self._template is not None:
            taken.update(inspect.signature(self._template).parameters)
        if name in taken:
            raise ValueError(f"This slide already has an option {name!r}; give the text box another name"
                             + (f" (to change its text, use slide.set_text({name}=...))" if name in self._spots else ""))
        for value, what in ((left, "left"), (top, "top"), (width, "width"), (height, "height")):
            if not isinstance(value, numbers.Real) or isinstance(value, bool) or not math.isfinite(value):
                raise TypeError(f"add_text_box() {what} must be a number of inches, not {value!r}")
        if width <= 0 or height <= 0:
            raise ValueError(f"add_text_box() width and height must be more than 0 inches, not {width!r} by {height!r}")
        # Every value is checked before anything is added, as the attribute would check it.
        given = {key: getattr(TextBoxShape, key).check(f"add_text_box() {key}", value) for key, value in given.items()}
        if given.get("fill_transparency") and "fill_color" not in given:
            raise ValueError("add_text_box() fill_transparency needs a fill; pass fill_color too")

        box = _Box(int(Inches(left)), int(Inches(top)), int(Inches(width)), int(Inches(height)))
        spot = _TextSpot(lambda t: self._deck._add_text(self.pptx, box, t, "body", anchor=MSO_ANCHOR.TOP))
        self._spots[name] = spot
        self._added.append(name)
        view = TextBoxShape(self, name)
        view._formats.update(given)  # kept, as if set through slide.text_boxes, for every rewrite
        if text:
            spot.write(text)
            view._reapply()
            self._options[name] = text
            self._deck._fit_text(self.pptx, [spot.shape], self._index)
        self._sync_prompts()
        return view

    def _laid_out(self, writes: Dict) -> Optional[Dict]:
        """Where everything on the slide goes once ``writes`` (text by spot
        key) are done, or None on a slide with no layout to keep to."""
        if self._layout is None:
            return None

        def present(key):
            if self._prompts is not None:  # room is kept for what's empty, for its placeholder
                return True
            if key in writes:
                return writes[key] is not None
            return key in self._spots and self._spots[key].shape is not None

        place, areas, _ = self._layout
        return place(areas[present("title")], present("takeaway"))

    def _move_to(self, laid: Optional[Dict]) -> List:
        """Move the slide's contents to the boxes ``laid`` (see
        :meth:`_laid_out`), but for sides moved by hand. Returns the text
        shapes moved."""
        if laid is None:
            return []

        def shift(thing, old, new, sides=("left", "top", "width", "height")):
            for side in sides:
                if getattr(thing, side) == getattr(old, side):
                    setattr(thing, side, getattr(new, side))

        boxes = self._layout[2]
        moved, tables = [], []
        for key, new in laid.items():
            old = boxes[key]
            if new == old:
                continue
            if isinstance(key, int):
                shift(self._boxes[key], old, new)
                ImageShape(self, key)._place()
            elif key in self._tables:
                spot = self._tables[key]
                spot.box = new
                if spot.shape is not None:
                    shift(spot.shape, old, new, ("left", "top"))
                    tables.append(spot)
            elif self._spots[key].shape is not None:
                shift(self._spots[key].shape, old, new)
                moved.append(self._spots[key].shape)
        boxes.clear()
        boxes.update(laid)
        for spot in tables:
            self._deck._fit_table(self.pptx, spot.shape, spot.box.height, self._index)
        return moved

    def _sync_prompts(self) -> None:
        """With Deck placeholders=True, give what's empty on the slide an empty
        placeholder, and take it from what's been filled."""
        if self._prompts is None:
            return
        for slot, picture in enumerate(self._pictures):
            if picture is not None and slot in self._prompts:
                _remove_shape(self._prompts.pop(slot))
            elif picture is None and slot not in self._prompts:
                self._prompts[slot] = _empty_placeholder(self.pptx, "pic", "Picture Placeholder", self._boxes[slot])
        for spot in self._tables.values():
            if spot.shape is None and spot.prompt is None:
                spot.prompt = _empty_placeholder(self.pptx, None, "Content Placeholder", spot.box)
        # Made with sample text, for the option's look, which also has a
        # second text option keep off a placeholder the first took.
        made = []
        for key, spot in self._spots.items():
            if spot.shape is None and spot.prompt is None:
                result = spot.make("x")
                spot.shape = result[0] if isinstance(result, tuple) else result
                TextBoxShape(self, key)._reapply()
                made.append((key, spot))
        for key, spot in made:
            spot.prompt, spot.shape = spot.shape, None
            _empty_text_placeholder(self.pptx, spot.prompt, key)

    @property
    def _index(self) -> Optional[int]:
        """Where the slide is in ``deck.slides``, or None while it's being made."""
        return next((i for i, s in enumerate(self._deck._slides) if s is self), None)

    def _no_text_option(self, name: str):
        text = sorted({*self._spots, "notes"})
        if self._template is None:
            raise TypeError(f"set_text() got {name!r}, but this slide wasn't made with add_slide, so only its "
                            "notes and text boxes added with slide.add_text_box can be set; change its other text "
                            "through slide.text_boxes or slide.pptx")
        params = inspect.signature(self._template).parameters if self._template is not None else {}
        if name in params and _is_image_option(params[name]):
            raise ValueError(f"{name!r} is an image; use slide.set_image({name}=...)")
        if name in params:
            raise ValueError(f"This slide's layout has no {name} placeholder, so it has no room for one; "
                             f"the text it can change is {', '.join(text)}")
        raise TypeError(f"set_text() got an unknown option {name!r}; this slide's text options are {', '.join(text)}")

    def render(self, width: int = _PREVIEW_WIDTH, *, engine: Optional[str] = None):
        """A picture of the slide as a PIL image ``width`` pixels wide.

        See :meth:`Deck.render` for how it's drawn and ``engine``.
        """
        return self._deck.render(self, width=width, engine=engine)[0]

    def show(self, width: int = _PREVIEW_WIDTH, *, engine: Optional[str] = None) -> None:
        """Display the slide inline in a notebook (or in an image viewer)."""
        show_image(self.render(width, engine=engine))

    def help(self) -> None:
        """Show the options of this slide's template and the values it was given.

        Image options show whether their slot is filled; options left out
        show their default. ``deck.help("image_text")`` describes a template
        without a slide.
        """
        show_help(self, deck=self._deck)

    def _repr_png_(self) -> Optional[bytes]:
        # Jupyter calls this to show a slide that ends a cell. Returning None
        # falls back to the text repr.
        try:
            image = self.render()
        except RenderError as exc:
            warnings.warn(f"Can't preview the slide: {exc}", stacklevel=2)
            return None
        buf = io.BytesIO()
        image.save(buf, format="PNG")
        return buf.getvalue()

    def __getattr__(self, name):
        # Anything else is the python-pptx slide's, or else one of the
        # slide's options: slide.caption is slide.text_boxes["caption"].
        pptx = self.__dict__.get("pptx")
        if pptx is None:
            raise AttributeError(name)
        try:
            return getattr(pptx, name)
        except AttributeError:
            if name.startswith("_") or name in ("text_boxes", "images", "tables") or "_deck" not in self.__dict__:
                raise  # those three failing inside must not come back here
        options = []
        for group in ("text_boxes", "images", "tables"):
            try:
                shapes = getattr(self, group)
            except AttributeError:
                continue
            if name in shapes:
                return shapes[name]
            options += shapes
        raise AttributeError(f"Slide has no attribute or option {name!r}"
                             + (f"; its options are {', '.join(map(repr, options))}" if options else "")) from None

    def __repr__(self) -> str:
        filled = sum(p is not None for p in self._pictures)
        template = f" {self.slide_template!r}" if self.slide_template else ""
        return f"<unideck.Slide{template}: {filled} of {self.slots} image slots filled>"


class Deck:
    """A PowerPoint presentation built one slide at a time.

    :meth:`add_slide` appends a slide from any template (1 title, 2 image,
    3 two images, 4 image with text, 5 text, 6 table, or one of your own made with
    :class:`SlideTemplate` and :meth:`add_slide_template`) and returns it as a
    :class:`Slide`; :meth:`add_image_pairs` adds many at once. All slides are listed in
    :attr:`slides`. A slide's pictures can be replaced, or empty image
    slots filled, later on with :meth:`Slide.set_image`.

    Parameters
    ----------
    path:
        Where :meth:`save` writes by default. Optional, but needed to use
        the deck as a context manager (``with Deck(path):``), which saves
        on exit.
    template:
        A .pptx whose masters, layouts and slide size are used instead
        of plain white slides. Any slides already in it are removed, but the
        placeholders on them (position and text style) become the look of
        new slides made from the same layout. See :meth:`_pick_layout` for
        how layouts are chosen.

        It can also be a Template Designer design: a ``.design.json`` file
        or the design as a dict. The template is built from it, and each of
        its layouts becomes a slide template named as the layout, with an
        option per placeholder named as the placeholder (see
        :meth:`SlideTemplate.from_layouts`). These replace the built-in
        templates: the design's layouts are templates 1, 2, ... in the
        design's order, and "title", "image" and the rest are gone unless
        a layout has that name (in any case, "Two Images" for "two_images").
        ``builtin_templates=True`` keeps the built-ins as 1 to 6, the
        design's layouts following them or, named as a built-in, taking
        its place.
    title_layout, content_layout:
        Name or index of the template layout to use for title slides and
        for every other slide, overriding the automatic choice.
    theme:
        Fonts and colors; see :class:`Theme`. With a template the default
        theme leaves fonts to the template.
    widescreen:
        16:9 slides when True (default), 4:3 otherwise. Ignored with a
        template, which sets its own slide size.
    dpi:
        Resolution used when rendering figures and plots.
    close_figures:
        Close matplotlib figures once they are added. Recommended when
        generating many plots in a loop.
    render_engine:
        How previews are drawn by default; see :meth:`render`. Can be
        changed later through the attribute of the same name.
    slide_templates:
        :class:`SlideTemplate` layouts of your own to register, as if passed
        to :meth:`add_slide_template` in order.
    markdown:
        Read every plain string of slide text (titles and takeaways too) as
        Markdown, as if wrapped in :func:`md` (default True). Text in a
        :class:`Span` or :class:`Rich` is always taken as is, and
        ``markdown=False`` takes plain strings as is too. Can be changed
        later through the attribute of the same name.
    placeholders:
        Give each element left empty on a new slide a native PowerPoint
        placeholder, which shows "Click to add text" (or picture or table
        icons) while editing but nothing in a slide show, a PDF or
        :meth:`render`; text typed into one takes the element's look. Room
        is kept for every title and takeaway, so they don't move anything when
        filled in. :meth:`add_slide` takes ``placeholders=`` for one slide.
    template_text:
        With a template, put each slide's body text into the layout's
        content placeholder, so it takes the template's fonts, sizes,
        colors, bullets and spacing instead of the theme's: the ``text`` of
        "text" and "image_text" slides (on "image_text" the placeholder is
        moved beside the image) and the first text box in the "body" style
        of a :class:`SlideTemplate`. ``font_size`` and a text box's ``size`` and
        ``align`` still apply. Text in another style (``text_style=...``),
        takeaways and further text boxes keep the theme's look. Plain
        strings stay paragraphs and lists stay bullets. Can be changed
        later through the attribute of the same name.
    builtin_templates:
        Whether the deck has the built-in slide templates ("title",
        "image", "two_images", "image_text", "text", "table"). Default:
        yes, unless ``template`` is a Template Designer design (which
        replaces them; see ``template``) with a layout to fill in.
    overflow:
        What to do about text too tall for its box, measured as the
        built-in renderer lays it out (so with the fonts installed here):
        "warn" (default) warns with a :class:`TextOverflowWarning`,
        "shrink" sets the box to shrink its text on overflow (PowerPoint's
        autofit) by as much as it needs, down to half size, and "ignore"
        doesn't check. A template placeholder's own autofit comes first:
        "shrink text on overflow" shrinks as "shrink" does, and "resize
        shape to fit text" isn't checked. Can be changed later through the
        attribute of the same name.
    """

    def __init__(
        self,
        path: Optional[PathLike] = None,
        *,
        template: Optional[PathLike] = None,
        title_layout: Union[str, int, None] = None,
        content_layout: Union[str, int, None] = None,
        theme: Optional[Theme] = None,
        widescreen: bool = True,
        dpi: int = 200,
        close_figures: bool = False,
        render_engine: str = "auto",
        slide_templates: Sequence[SlideTemplate] = (),
        markdown: bool = True,
        template_text: bool = False,
        overflow: str = "warn",
        placeholders: bool = False,
        builtin_templates: Optional[bool] = None,
    ) -> None:
        if template_text and template is None:
            raise ValueError("template_text puts text into a template's placeholders; pass template= too")
        designed: Sequence[SlideTemplate] = ()
        if isinstance(template, dict) or (isinstance(template, (str, os.PathLike))
                                          and os.fspath(template).lower().endswith(".json")):
            from .designer.design import deck_template  # the designer only loads when it's used

            data, designed = deck_template(template)
            template = io.BytesIO(data)
        if builtin_templates is None:
            builtin_templates = not designed
        self._setup(
            Presentation(template), path, templated=template is not None, keep_slides=False,
            title_layout=title_layout, content_layout=content_layout, theme=theme, widescreen=widescreen,
            dpi=dpi, close_figures=close_figures, render_engine=render_engine,
            slide_templates=[*designed, *slide_templates], markdown=markdown, template_text=template_text,
            overflow=overflow, placeholders=placeholders, replacing=len(designed), builtins=builtin_templates,
        )

    @classmethod
    def from_presentation(
        cls,
        prs,
        path: Optional[PathLike] = None,
        *,
        keep_slides: bool = True,
        title_layout: Union[str, int, None] = None,
        content_layout: Union[str, int, None] = None,
        theme: Optional[Theme] = None,
        dpi: int = 200,
        close_figures: bool = False,
        render_engine: str = "auto",
        slide_templates: Sequence[SlideTemplate] = (),
        markdown: bool = True,
        template_text: bool = False,
        overflow: str = "warn",
        placeholders: bool = False,
    ) -> "Deck":
        """A deck that adds to a python-pptx ``Presentation`` already open.

        ``prs`` is used as is, not copied: it becomes :attr:`prs`, so
        slides added to the deck are added to it too. Its masters, layouts
        and slide size act as the template does for ``Deck(template=...)``,
        and placeholders on its slides likewise become the look of new
        slides made from the same layout.

        With ``keep_slides=True`` (default) its slides stay, and new ones
        are added after them. They are listed in :attr:`slides` too, as
        :class:`Slide` objects with no template or image slots; their
        python-pptx slide is ``.pptx`` as usual,
        ``slide.set_text(notes=...)`` changes their speaker notes, and
        :attr:`Slide.text_boxes` and :attr:`Slide.images` format their text
        and pictures. With
        ``keep_slides=False`` they are removed, as from a template.

        The other parameters are as for :class:`Deck` (``widescreen`` has no
        counterpart, as ``prs`` sets the slide size).

        Example
        -------
        ``prs = Presentation("review.pptx")``
        ``deck = Deck.from_presentation(prs, "review_v2.pptx")``
        ``deck.add_slide("image", image=fig, title="New results")``
        """
        deck = cls.__new__(cls)
        deck._setup(
            prs, path, templated=True, keep_slides=keep_slides,
            title_layout=title_layout, content_layout=content_layout, theme=theme, widescreen=True,
            dpi=dpi, close_figures=close_figures, render_engine=render_engine,
            slide_templates=slide_templates, markdown=markdown, template_text=template_text, overflow=overflow,
            placeholders=placeholders,
        )
        return deck

    def _setup(self, prs, path, *, templated: bool, keep_slides: bool, title_layout, content_layout, theme,
               widescreen, dpi, close_figures, render_engine, slide_templates, markdown, template_text,
               overflow, placeholders, replacing: int = 0, builtins: bool = True) -> None:
        """Set the deck up around ``prs``, for :meth:`__init__` and
        :meth:`from_presentation`."""
        if render_engine not in ENGINES:
            raise ValueError(f"render_engine must be one of {ENGINES}, not {render_engine!r}")
        if overflow not in _OVERFLOW:
            raise ValueError(f"overflow must be one of {_OVERFLOW}, not {overflow!r}")
        self.path = path
        self.render_engine = render_engine
        self.theme = theme or (Theme(font=None) if templated else Theme())
        self.dpi = dpi
        self.close_figures = close_figures
        self.markdown = markdown
        self.template_text = template_text
        self.overflow = overflow
        self.placeholders = placeholders
        self._prompting = placeholders  # whether the slide being made gets them
        self._spots: Dict = {}  # the text spots of the slide being made
        self._layout = None  # and its layout (see Slide._layout)
        self._tables: Dict = {}  # and its table spots
        self._last_text = None  # and its takeaway, made by _finish (see _place)
        self.prs = prs
        self._templated = templated
        self._prototypes = _take_prototypes(prs, remove=not keep_slides) if templated else {}
        self._slides: List[Slide] = [Slide(self, slide) for slide in prs.slides]
        # The sections of the slides kept; a template's go with its slides.
        self._sections: List[Section] = read_sections(self) if keep_slides else []
        self._sync_sections()
        self._slide_templates = list(_SLIDE_TEMPLATES.items()) if builtins else []
        for i, template in enumerate(slide_templates):  # the first `replacing` come from a design
            self.add_slide_template(template, replace=i < replacing)
        if self._templated:
            self._title_layout = self._pick_layout(title_layout, title=True)
            self._content_layout = self._pick_layout(content_layout, title=False)
        else:
            self._title_layout = self._content_layout = self.prs.slide_layouts[_BLANK_LAYOUT]
            if widescreen:
                self.prs.slide_width = Emu(12192000)  # 13.333 in
                self.prs.slide_height = Emu(6858000)  # 7.5 in

    # ------------------------------------------------------------------ slides

    def add_slide(self, template: TemplateRef, *, placeholders: Optional[bool] = None, **options) -> Slide:
        """Append a slide laid out as ``template`` and return it.

        ``template`` is a slide template's number or name (see
        :attr:`slide_templates`), or a :class:`SlideTemplate`. Options are
        passed by keyword and depend on the template. Every template
        takes ``title`` and ``notes`` (speaker notes). Where a template takes an
        image, None (the default) leaves its slot empty for
        :meth:`Slide.set_image`; text and tables left out, titles and
        takeaways too, can be filled in with :meth:`Slide.set_text` and
        :meth:`Slide.set_table`, so ``deck.add_slide("text")`` makes an empty
        slide. ``placeholders`` says whether what's left empty gets a native
        PowerPoint placeholder, overriding the deck's setting (see
        :class:`Deck`). ``text`` is a string (newlines start
        paragraphs) or a list of bullet points; nested lists become
        sub-bullets. Wherever text goes (titles and takeaways too), plain
        strings are read as Markdown (unless the deck was made with
        ``markdown=False``), and a :class:`Span` or :class:`Rich` formats
        part of it, taken as is.

        ``deck.help("image_text")`` (or ``deck.help(4)``) prints one template's
        options in full, and ``slide.help()`` those of a slide already made.

        Every template but "title" also takes a ``takeaway``: the slide's
        point, in a box across the content area below the rest, filled with
        the theme's ``takeaway_fill`` and thinly outlined in its
        ``accent_color``. Left out, the rest of the slide takes its room.

        Templates
        ---------
        1, title:
            A centered ``title``, an accent rule and an optional
            ``subtitle``. With a template, the title and subtitle go into the
            title layout's placeholders instead and take the template's
            styling.
        2, image:
            One ``image`` filling the slide below the title.
        3, two_images:
            ``left_image`` and ``right_image`` side by side, each scaled to
            fit half the slide (slot 0 is left, 1 is right).
        4, image_text:
            One large ``image`` with ``text`` beside it.
            ``text_side`` is "right" (default) or "left"; ``image_fraction``
            (default 0.62) is the share of the width the image gets;
            ``text_style`` (a theme style name or a :class:`TextStyle`) and
            ``font_size`` change the text's look.
        5, text:
            A full-width block of ``text`` below the title;
            ``text_style`` and ``font_size`` change the text's look.
        6, table:
            A ``table`` (a :class:`Table`, a pandas
            DataFrame, a dict of columns, a list of rows, ...) across the
            slide below the title; ``font_size`` changes its text size.
            ``slide.tables["table"]`` formats it.
        7 and up:
            Templates of your own, in the order they were added with
            :meth:`add_slide_template`; see :class:`SlideTemplate`.

        Examples
        --------
        ``deck.add_slide("title", title="Results", subtitle="Batch 7")``
        ``deck.add_slide("image", image=fig, title="EGT", takeaway="Engine A peaks at 718 °C")``
        ``deck.add_slide("two_images", left_image=a, right_image=b, takeaway="B runs 30 °C cooler")``
        ``deck.add_slide("image_text", image=fig, text=["Peak 718 °C"])``
        ``deck.add_slide("text", title="Takeaways", text=["Stable", "Quiet"])``
        ``deck.add_slide(5, title="Takeaways", text=["Stable", "Quiet"])``
        ``deck.add_slide("table", title="Peak EGT", table=df)``
        """
        build = self._find_template(template)
        sig = inspect.signature(build)
        try:
            sig.bind(self, **options)
        except TypeError as exc:
            accepted = ", ".join(list(sig.parameters)[1:])
            raise TypeError(
                f"add_slide({template!r}) {exc}; it takes {accepted} (deck.help({template!r}) describes them)"
            ) from None
        made = len(self.prs.slides)
        self._prompting = self.placeholders if placeholders is None else placeholders
        try:
            slide = build(self, **options)
        except Exception:
            # Don't leave a half-made slide behind, e.g. after a bad style name.
            for extra in list(self.prs.slides)[made:]:
                _drop_slide(self.prs, extra)
            self._sync_sections()
            raise
        slide._template = build
        slide._options = {n: v for n, v in options.items() if not _is_image_option(sig.parameters[n])}
        return slide

    def add_slide_template(self, template: SlideTemplate, *, replace: bool = False) -> int:
        """Register a :class:`SlideTemplate` and return its number.

        Numbers continue after the deck's templates: the built-ins are 1 to
        6, so the first template added to a plain deck is 7. After that :meth:`add_slide` takes the template's
        number or name. The style names its text boxes use must be in the
        deck's theme.

        Names match ignoring case, spaces and underscores, so "Two Images"
        is the built-in "two_images". With ``replace=True`` a template whose
        name matches one the deck has (a built-in too) takes its place and
        its number; otherwise that's an error.
        """
        if not isinstance(template, SlideTemplate):
            raise TypeError(f"add_slide_template takes a SlideTemplate, not {type(template).__name__}")
        key = _template_key(template.name)
        same = next((i for i, (name, _) in enumerate(self._slide_templates) if _template_key(name) == key), None)
        if same is not None and not replace:
            have = self._slide_templates[same][0]
            raise ValueError(f"This deck already has a slide template named {have!r}; "
                             f"add_slide_template(..., replace=True) replaces it")
        for region in template.regions:
            if isinstance(region, TextBox):
                self.theme.style(region.style)  # its style names must be the theme's
        if same is not None:
            self._slide_templates[same] = (template.name, template)
            return same + 1
        self._slide_templates.append((template.name, template))
        return len(self._slide_templates)

    @property
    def slide_templates(self) -> Dict[int, str]:
        """The slide templates :meth:`add_slide` knows, as ``{number: name}``."""
        return {i: name for i, (name, _) in enumerate(self._slide_templates, 1)}

    def _find_template(self, template: TemplateRef):
        """The builder for ``template``: a number, a name or a SlideTemplate."""
        if isinstance(template, SlideTemplate) or template in _builder_names:  # a built-in, kept or replaced
            return template
        if isinstance(template, int) and not isinstance(template, bool):
            if 1 <= template <= len(self._slide_templates):
                return self._slide_templates[template - 1][1]
            raise ValueError(f"No slide template {template}; this deck has {self._template_list()}")
        for name, build in self._slide_templates:
            if name == template:
                return build
        key = _template_key(str(template))
        for name, build in self._slide_templates:  # "Two Images" for "two_images" and so on
            if _template_key(name) == key:
                return build
        close = difflib.get_close_matches(str(template), [name for name, _ in self._slide_templates], n=1)
        hint = f"; did you mean {close[0]!r}?" if close else ""
        raise ValueError(f"Unknown slide template {template!r}; this deck has {self._template_list()}{hint}")

    def _template_list(self) -> str:
        return ", ".join(f"{i} {name!r}" for i, name in self.slide_templates.items())

    def _title_slide(
        self, *, title: Optional[TextLike] = None, subtitle: Optional[TextLike] = None, notes: Optional[str] = None
    ) -> Slide:
        """A centered title, an accent rule and an optional subtitle.

        With a template, the title and subtitle go into the title layout's
        placeholders instead and take the template's styling.

        Options
        -------
        title:
            The title. Left out, :meth:`Slide.set_text` can add it.
        subtitle:
            A line or two below the rule: a string or a list of bullets.
        notes:
            Speaker notes.
        """
        if self._templated:
            slide = self._new_slide(self._title_layout)
            self._placeholder_spot("title", slide, _placeholder(slide, _TITLE_TYPES), title)
            self._placeholder_spot("subtitle", slide, _placeholder(slide, _SUBTITLE_TYPES), subtitle)
            return self._finish(slide, notes)

        slide = self._new_slide()
        width = self._width - 2 * _MARGIN
        mid = self._height // 2

        title_box = _Box(_MARGIN, mid - Inches(1.9), width, Inches(1.7))
        self._text("title", title, lambda t: self._add_text(slide, title_box, t, "title_slide",
                                                              anchor=MSO_ANCHOR.BOTTOM))
        rule_width = Inches(1.5)
        self._add_rule(slide, (self._width - rule_width) // 2, mid - Inches(0.05), rule_width)
        subtitle_box = _Box(_MARGIN, mid + Inches(0.2), width, Inches(1.4))
        self._text("subtitle", subtitle, lambda t: self._add_text(slide, subtitle_box, t, "subtitle",
                                                                    anchor=MSO_ANCHOR.TOP))
        return self._finish(slide, notes)

    def _image_slide(
        self,
        *,
        image: Optional[ImageLike] = None,
        title: Optional[TextLike] = None,
        takeaway: Optional[TextLike] = None,
        notes: Optional[str] = None,
    ) -> Slide:
        """One image filling the slide below the title.

        Options
        -------
        image:
            The picture (slot 0), scaled to fit. None leaves the slot empty
            for :meth:`Slide.set_image`.
        title:
            The slide title.
        takeaway:
            The slide's point, in a box across the content area below the
            rest (see :class:`Deck`). Left out, the rest takes its room.
        notes:
            Speaker notes.
        """
        slide = self._new_slide()
        content = self._content_box(slide, title)

        boxes = self._place(lambda content: {0: content}, content, slide, takeaway)
        return self._finish(slide, notes, [(boxes[0], image)])

    def _two_images_slide(
        self,
        *,
        left_image: Optional[ImageLike] = None,
        right_image: Optional[ImageLike] = None,
        title: Optional[TextLike] = None,
        takeaway: Optional[TextLike] = None,
        notes: Optional[str] = None,
    ) -> Slide:
        """Two images side by side, each scaled to fit half the slide, with an
        optional takeaway box across the bottom.

        Options
        -------
        left_image:
            The left picture (slot 0). None leaves the slot empty for
            :meth:`Slide.set_image`.
        right_image:
            The right picture (slot 1), likewise.
        title:
            The slide title.
        takeaway:
            The slide's point, in a box across the content area below the
            rest (see :class:`Deck`). Left out, the rest takes its room.
        notes:
            Speaker notes.
        """
        slide = self._new_slide()
        content = self._content_box(slide, title)

        def place(content):
            half = (content.width - _GAP) // 2
            return {i: _Box(content.left + i * (half + _GAP), content.top, half, content.height) for i in range(2)}

        boxes = self._place(place, content, slide, takeaway)
        return self._finish(slide, notes, [(boxes[0], left_image), (boxes[1], right_image)])

    def _image_text_slide(
        self,
        *,
        text: Optional[TextLike] = None,
        image: Optional[ImageLike] = None,
        title: Optional[TextLike] = None,
        takeaway: Optional[TextLike] = None,
        text_side: str = "right",
        image_fraction: float = 0.62,
        font_size: Optional[float] = None,
        text_style: StyleRef = "body",
        notes: Optional[str] = None,
    ) -> Slide:
        """One large image with a text box beside it.

        Options
        -------
        text:
            The text: a string, where newlines start paragraphs, or a list of
            bullets, where a nested list becomes sub-bullets. Left out,
            :meth:`Slide.set_text` can add it.
        image:
            The picture (slot 0), scaled to fit. None leaves the slot empty
            for :meth:`Slide.set_image`.
        title:
            The slide title.
        takeaway:
            The slide's point, in a box across the content area below the
            rest (see :class:`Deck`). Left out, the rest takes its room.
        text_side:
            "right" or "left": the side the text goes on.
        image_fraction:
            The share of the width the image gets, 0.1 to 0.9.
        font_size:
            The text size in points; the text style's if None.
        text_style:
            The look of the text: a theme style name (see :class:`Theme`)
            or a :class:`TextStyle`.
        notes:
            Speaker notes.
        """
        if text_side not in ("left", "right"):
            raise ValueError("text_side must be 'left' or 'right'")
        if not 0.1 <= image_fraction <= 0.9:
            raise ValueError("image_fraction must be between 0.1 and 0.9")
        self.theme.style(text_style)  # an unknown name fails before the slide is made

        slide = self._new_slide()
        content = self._content_box(slide, title)

        def place(content):
            image_w = int((content.width - _GAP) * image_fraction)
            text_w = content.width - _GAP - image_w
            if text_side == "right":
                image_left, text_left = content.left, content.left + image_w + _GAP
            else:
                text_left, image_left = content.left, content.left + text_w + _GAP
            return {0: _Box(image_left, content.top, image_w, content.height),
                    "text": _Box(text_left, content.top, text_w, content.height)}

        boxes = self._place(place, content, slide, takeaway)
        body = self._content_placeholder(slide)  # text added later still goes in it, once _finish has dropped it
        self._text("text", text, lambda t: self._add_body(slide, boxes["text"], t, text_style, size=font_size,
                                                          anchor=MSO_ANCHOR.MIDDLE, placeholder=body))
        return self._finish(slide, notes, [(boxes[0], image)])

    def _text_slide(
        self,
        *,
        text: Optional[TextLike] = None,
        title: Optional[TextLike] = None,
        takeaway: Optional[TextLike] = None,
        font_size: Optional[float] = None,
        text_style: StyleRef = "body",
        notes: Optional[str] = None,
    ) -> Slide:
        """A full-width block of text below the title.

        Options
        -------
        text:
            The text: a string, where newlines start paragraphs, or a list of
            bullets, where a nested list becomes sub-bullets. Left out,
            :meth:`Slide.set_text` can add it.
        title:
            The slide title.
        takeaway:
            The slide's point, in a box across the content area below the
            rest (see :class:`Deck`). Left out, the rest takes its room.
        font_size:
            The text size in points; the text style's if None.
        text_style:
            The look of the text: a theme style name (see :class:`Theme`)
            or a :class:`TextStyle`.
        notes:
            Speaker notes.
        """
        self.theme.style(text_style)  # an unknown name fails before the slide is made
        slide = self._new_slide()
        boxes = self._place(lambda content: {"text": content}, self._content_box(slide, title), slide, takeaway)
        body = self._content_placeholder(slide)  # text added later still goes in it, once _finish has dropped it
        self._text("text", text, lambda t: self._add_body(slide, boxes["text"], t, text_style, size=font_size,
                                                          anchor=MSO_ANCHOR.TOP, placeholder=body))
        return self._finish(slide, notes)

    def _table_slide(
        self,
        *,
        table: Optional[TableLike] = None,
        title: Optional[TextLike] = None,
        takeaway: Optional[TextLike] = None,
        font_size: Optional[float] = None,
        notes: Optional[str] = None,
    ) -> Slide:
        """A table across the slide below the title.

        Options
        -------
        table:
            The table: a :class:`Table`, or anything a Table takes, such as a
            pandas DataFrame, a dict of columns
            (``{"Engine": ["A", "B"], "Peak": [684, 695]}``) or a list of
            rows whose first is the header. :meth:`Slide.set_table` replaces
            it, or adds it if left out.
        title:
            The slide title.
        takeaway:
            The slide's point, in a box across the content area below the
            rest (see :class:`Deck`). Left out, the rest takes its room.
        font_size:
            The table's text size in points; the theme's ``table_size`` if None.
        notes:
            Speaker notes.
        """
        if font_size is not None and (isinstance(font_size, bool) or not isinstance(font_size, (int, float))
                                      or font_size <= 0):
            raise ValueError(f"font_size must be a positive number of points, not {font_size!r}")
        table = None if table is None else Table.of(table)  # bad data fails before the slide is made
        slide = self._new_slide()
        boxes = self._place(lambda content: {"table": content}, self._content_box(slide, title), slide, takeaway)
        self._table("table", table, slide, boxes["table"], font_size)
        return self._finish(slide, notes)

    def _custom_slide(self, template: SlideTemplate, *, title=None, notes=None, **values) -> Slide:
        if template._copy is not None:
            return self._copied_slide(template, title=title, notes=notes, **values)
        for region in template.regions:
            if isinstance(region, TextBox):
                self.theme.style(region.style)  # an unknown name fails before the slide is made
        slide = self._new_slide()
        content = self._content_box(slide, title)
        images = iter(range(len(template.regions)))
        keys = [next(images) if isinstance(region, ImageSlot) else region.name for region in template.regions]

        def place(content):
            # The content area depends on the slide's layout, so a gap too wide
            # for a region only shows up here.
            boxes = {}
            for key, region in zip(keys, template.regions):
                if region.area == "slide":  # the whole slide, so it stays put
                    boxes[key] = _slide_region_box(region, self._width, self._height)
                    continue
                box = boxes[key] = _region_box(content, region, Inches(template.gap))
                if box.width <= 0 or box.height <= 0:
                    raise ValueError(
                        f"SlideTemplate {template.name!r}: region {region.name!r} has no room left "
                        f"with gap={template.gap} in; make it bigger or the gap smaller"
                    )
            return boxes

        try:
            boxes = self._place(place, content)
        except ValueError:  # take the slide back out
            _drop_slide(self.prs, slide)
            raise
        body = self._content_placeholder(slide)  # text added later still goes in it, once _finish has dropped it
        slots = []
        for key, region in zip(keys, template.regions):
            value = values.get(region.name)
            if isinstance(region, ImageSlot):
                slots.append((boxes[key], value))
            elif isinstance(region, TableSlot):
                self._table(region.name, value, slide, boxes[key])
            else:
                self._text(region.name, value, lambda t, region=region: self._add_body(
                    slide, boxes[region.name], t, region.style, size=region.size, align=region.align,
                    anchor=_ANCHORS[region.anchor], placeholder=body if region.area == "content" else None))
        return self._finish(slide, notes, slots)

    def _copied_slide(self, template: SlideTemplate, *, title=None, notes=None, **values) -> Slide:
        """A slide like the one ``template`` was copied from (see
        :meth:`SlideTemplate.from_slide`), with its options filled in."""
        source = template._copy
        slide = self._new_slide()
        for ph in list(slide.placeholders):  # the copy brings its own
            ph._element.getparent().remove(ph._element)
        size = (self._width, self._height)
        below = source.dress(slide, size)
        slots, finishers = [], []
        names = (["title"] if source.title else []) + [r.name for r in template.regions]
        images = {r.name for r in template.regions if isinstance(r, ImageSlot)}
        tables = {r.name for r in template.regions if isinstance(r, TableSlot)}
        values["title"] = title
        for name in names:
            if name in images:
                slots.append((_Box(*source.box(name, size)), values.get(name)))
                finishers.append(lambda pic, name=name: source.frame(pic, name, below[name]))
            elif name in tables:
                self._table(name, values.get(name), slide, _Box(*source.box(name, size)))
            else:
                self._text(name, values.get(name), lambda t, name=name: self._copied_text(
                    slide, source, name, size, below[name], t))
        return self._finish(slide, notes, slots, finishers)

    def _copied_text(self, slide, source, name: str, size, below, text: TextLike):
        """Option ``name``'s text box on a copied slide, holding ``text``."""
        shape = source.add_text(slide, name, size, below)
        # Kept with the shape, as Deck(overflow="shrink") rewrites its autofit.
        setattr(shape, _TEMPLATE_FIT, source.autofit(name))
        bulleted = source.bulleted(name)
        return shape, self._fill_placeholder(slide, shape, text, bullets=bulleted, make_bullets=not bulleted)

    # ------------------------------------------------------------------- batch

    def add_image_pairs(
        self,
        images: Iterable[ImageLike],
        *,
        titles: Optional[Iterable[Optional[TextLike]]] = None,
        takeaways: Optional[Iterable[Optional[TextLike]]] = None,
    ) -> List[Slide]:
        """Lay out a stream of images two per slide.

        ``images`` may be a generator, so plots can be produced lazily and
        (with ``close_figures=True``) released as they are placed. ``titles``
        and ``takeaways`` give one title and one takeaway per slide.
        An odd final image gets a slide of its own in the left slot. The
        slides are "two_images" slides; if that template was replaced (see
        :meth:`add_slide_template`) by one without ``left_image``,
        ``right_image`` and (when given) ``takeaway`` options, the built-in
        one is used.
        """
        pairs = self._find_template("two_images")
        needs = {"left_image", "right_image", "title"} | ({"takeaway"} if takeaways is not None else set())
        if not needs <= set(inspect.signature(pairs).parameters):
            pairs = Deck._two_images_slide  # replaced by a template without those options
        images = iter(images)
        titles = iter(titles) if titles is not None else None
        takeaways = iter(takeaways) if takeaways is not None else None
        slides = []
        while True:
            # Render each image as soon as it's drawn: some plotting tools
            # (e.g. unichart) wipe the previous figure when making the next.
            pair = [self._render(image) for image in islice(images, 2)]
            if not pair:
                return slides
            options = dict(left_image=pair[0], right_image=pair[1] if len(pair) > 1 else None,
                           title=next(titles, None) if titles else None)
            if takeaways is not None:
                options["takeaway"] = next(takeaways, None)
            slides.append(self.add_slide(pairs, **options))

    # --------------------------------------------------------------- sections

    def add_section(self, name: str, *, start: Union[int, Slide, None] = None) -> Section:
        """Start a PowerPoint section named ``name`` and return it.

        Sections are PowerPoint's own named groups of slides, shown as
        headings in the thumbnail pane and the slide sorter, where each can
        be collapsed, moved or printed as a block (Home ▸ Section in
        PowerPoint). They're listed in :attr:`sections`.

        By default the section starts after the last slide, and every slide
        added after it joins it, until the next ``add_section``. The section
        is empty until then, and stays in the file even if no slide follows.

        ``start`` (a :class:`Slide` or slide index) starts the section at a
        slide already in the deck instead: it takes that slide and the ones
        after it in the same section. Slides added later still join the last
        section. Starting it at the first slide of a section leaves that
        section empty, as PowerPoint does.

        Slides ahead of the first section go into a section PowerPoint calls
        "Default Section", made for them here as PowerPoint would.

        Example
        -------
        ``deck.add_section("Results")``
        ``deck.add_slide("image", image=fig, title="EGT")``   # in "Results"
        ``deck.add_section("Appendix")``
        ``deck.sections[0].name = "Main results"``           # rename one
        """
        self._sync_sections()
        ids = [s.slide_id for s in self.prs.slides]
        at = len(ids) if start is None else self._slide_indices(start)[0]
        section = Section(self, name)  # checks the name before anything changes
        if not self._sections:
            if at:
                self._sections.append(Section(self, DEFAULT_NAME, slide_ids=ids[:at]))
            section._slide_ids = ids[at:]
            self._sections.append(section)
        elif start is None:
            self._sections.append(section)
        else:
            first = ids[at]
            owner = next(s for s in self._sections if first in s._slide_ids)
            cut = owner._slide_ids.index(first)
            section._slide_ids = owner._slide_ids[cut:]
            del owner._slide_ids[cut:]
            self._sections.insert(self._sections.index(owner) + 1, section)
        self._sync_sections()
        return section

    @property
    def sections(self) -> List[Section]:
        """The deck's PowerPoint sections, in order (see :meth:`add_section`).
        Each has a ``name`` (settable) and its ``slides``. A deck from
        :meth:`from_presentation` starts with the presentation's sections;
        a template's sections are dropped with its slides."""
        self._sync_sections()
        return list(self._sections)

    def _sync_sections(self) -> None:
        """Make every slide belong to one section and write the sections into
        the presentation, so it's right however it's saved (see
        :mod:`unideck.sections`)."""
        ids = [s.slide_id for s in self.prs.slides]
        assign_slides(self._sections, ids)
        write_sections(self.prs._element, self._sections)
        # Keep slides in presentation order, even after slides were moved through python-pptx.
        position = {sid: i for i, sid in enumerate(ids)}
        self._slides.sort(key=lambda s: position.get(s.pptx.slide_id, len(ids)))

    def move_slide(self, slide: Union[int, Slide], to: Optional[int] = None, *,
                   section: Union[Section, str, None] = None) -> None:
        """Move ``slide`` (a :class:`Slide` or slide index) to position ``to``.

        ``to`` is the slide's index once moved, counting from 0; negative
        numbers count from the end, and None (the default) means last. The
        slide joins the section it lands in: that of the slide now after it,
        or, moved to the very end, that of the slide before it.

        With ``section`` (a :class:`Section` or its name), the slide moves into
        that section instead, and ``to`` is its index within the section (by
        default, last). That's also how to put a slide into an empty section,
        or at the boundary of two sections.

        Example
        -------
        ``deck.move_slide(chart, 1)``                      # second slide
        ``deck.move_slide(-1, 0, section="Appendix")``     # last slide opens the appendix
        """
        self._sync_sections()
        ids = [s.slide_id for s in self.prs.slides]
        sid = ids[self._slide_indices(slide)[0]]
        target = self._own_section(section) if section is not None else None
        if target is not None:
            for s in self._sections:
                if sid in s._slide_ids:
                    s._slide_ids.remove(sid)
            target._slide_ids.insert(_position(to, len(target._slide_ids), "the section"), sid)
            order = [i for s in self._sections for i in s._slide_ids]
        else:
            order = [i for i in ids if i != sid]
            at = _position(to, len(order), "the deck")
            order.insert(at, sid)
            if self._sections:
                neighbor = order[at + 1] if at + 1 < len(order) else order[at - 1] if at else None
                if neighbor is not None:
                    for s in self._sections:
                        if sid in s._slide_ids:
                            s._slide_ids.remove(sid)
                    next(s for s in self._sections if neighbor in s._slide_ids)._slide_ids.append(sid)
        self._reorder(order)

    def move_section(self, section: Union[Section, str], to: int) -> None:
        """Move ``section`` (a :class:`Section` or its name) and all its
        slides, as a block, to position ``to`` among the sections, counting
        from 0; negative numbers count from the end.

        Example
        -------
        ``deck.move_section("Appendix", 0)``    # make it the first section
        ``deck.move_section(deck.sections[0], -1)``
        """
        self._sync_sections()
        section = self._own_section(section)
        self._sections.remove(section)
        self._sections.insert(_position(to, len(self._sections), "the sections"), section)
        self._reorder([i for s in self._sections for i in s._slide_ids])

    def _own_section(self, section: Union[Section, str]) -> Section:
        """``section``, or the first of the deck's sections named so."""
        if isinstance(section, str):
            found = next((s for s in self._sections if s._name == section), None)
            if found is None:
                names = ", ".join(repr(s._name) for s in self._sections) or "none yet"
                raise ValueError(f"No section named {section!r}; the deck's sections are {names}")
            return found
        if not isinstance(section, Section):
            raise TypeError(f"Expected a Section or a section's name, not {type(section).__name__}")
        if section._deck is not self or section not in self._sections:
            raise ValueError("That section isn't one of this deck's")
        return section

    def _reorder(self, order: List[int]) -> None:
        """Put the presentation's slides in the order of the slide ids ``order``."""
        id_list = self.prs.slides._sldIdLst
        by_id = {el.id: el for el in id_list}
        for el in list(id_list):
            id_list.remove(el)
        for sid in order:
            id_list.append(by_id[sid])
        self._sync_sections()

    def _add_to_section(self, pptx_slide) -> None:
        """Put a slide just added into the last section, if there is one."""
        if not self._sections:
            return
        sid = pptx_slide.slide_id
        for section in self._sections:
            if sid in section._slide_ids:  # an id python-pptx reused after a slide was taken out
                section._slide_ids.remove(sid)
        self._sections[-1]._slide_ids.append(sid)
        self._sync_sections()

    # ----------------------------------------------------------------- output

    def save(self, path: Optional[PathLike] = None) -> PathLike:
        """Write the .pptx file and return its path.

        ``path`` defaults to :attr:`path`. A path given here becomes the
        deck's :attr:`path`, so later saves without one go to the same file.
        """
        path = path or self.path
        if path is None:
            raise ValueError("No path given to save() and none set on the Deck")
        self._sync_sections()
        self.prs.save(path)
        self.path = path
        return path

    def render(
        self,
        slides: Union[SlideRef, Iterable[SlideRef], None] = None,
        *,
        width: int = _PREVIEW_WIDTH,
        engine: Optional[str] = None,
    ):
        """Pictures of slides as they will look, as a list of PIL images.

        ``slides`` picks which: an index (negative counts from the end), a
        :class:`Slide`, or a list of either; all slides by default. Each
        image is ``width`` pixels wide.

        ``engine`` (default: :attr:`render_engine`) picks how they're drawn:

        - "libreoffice": exact, by LibreOffice. It's looked for on the PATH
          and in the usual install locations, or set ``$UNIDECK_SOFFICE``
          to its ``soffice`` executable. About a second per call.
        - "builtin": unideck's own renderer, which needs nothing installed
          and is much faster, but approximates template details (and skips
          charts, rotation and effects, and most PowerPoint table styles).
          It prints a one-line
          note that the preview is approximate.
        - "auto": LibreOffice if it's installed, otherwise built-in.

        Either way, fonts the computer lacks are substituted, so text can
        differ slightly from PowerPoint.
        """
        return render_slides(
            self.prs, self._slide_indices(slides), width=width, engine=engine or self.render_engine
        )

    def show(
        self,
        slides: Union[SlideRef, Iterable[SlideRef], None] = None,
        *,
        columns: int = 3,
        width: Optional[int] = None,
        engine: Optional[str] = None,
    ) -> None:
        """Display slides inline in a notebook (or in an image viewer).

        Several slides are tiled ``columns`` across, in order. ``slides``
        and ``engine`` are as for :meth:`render`; ``width`` is the width of
        each slide in pixels.
        """
        indices = self._slide_indices(slides)
        if not indices:
            raise ValueError("No slides to show")
        single = len(indices) == 1
        images = self.render(indices, width=width or (_PREVIEW_WIDTH if single else 480), engine=engine)
        show_image(images[0] if single else grid(images, columns))

    def render_template(
        self,
        templates: Union[TemplateRef, Iterable[TemplateRef], None] = None,
        *,
        width: int = _PREVIEW_WIDTH,
        engine: Optional[str] = None,
    ):
        """Pictures of slide templates with everything they hold filled in,
        as a list of PIL images. The deck is left as it was.

        Each object is labeled with the option that fills it in
        :meth:`add_slide`: images are gray crossed boxes filling their slots,
        text boxes are outlined to show their extent, and tables have sample
        rows. Options that don't show on a slide (``notes``, ``text_side``,
        ...) keep their defaults. The picture is as the deck would make the
        slide, with its theme and PowerPoint template, and an object the
        template's layout has no placeholder for isn't shown.

        ``templates`` is a template's number or name, a :class:`SlideTemplate`
        (registered or not), or a list of those; every template of the deck
        by default. ``width`` and ``engine`` are as for :meth:`render`.

        ``deck.render_template("image_text")[0].save("image_text.png")``
        """
        return self._template_demo(self._template_refs(templates), width, engine)

    def show_template(
        self,
        templates: Union[TemplateRef, Iterable[TemplateRef], None] = None,
        *,
        columns: int = 3,
        width: Optional[int] = None,
        engine: Optional[str] = None,
    ) -> None:
        """Display slide templates with everything they hold filled in and
        labeled, inline in a notebook (or in an image viewer).

        ``templates`` and ``engine`` are as for :meth:`render_template`, and
        ``columns`` and ``width`` as for :meth:`show`. The deck is left as it was.

        ``Deck().show_template()`` shows the built-in templates.
        """
        refs = self._template_refs(templates)
        if not refs:
            raise ValueError("No slide templates to show")
        single = len(refs) == 1
        images = self._template_demo(refs, width or (_PREVIEW_WIDTH if single else 480), engine)
        show_image(images[0] if single else grid(images, columns))

    def _template_refs(self, templates) -> List[TemplateRef]:
        if templates is None:
            return list(self.slide_templates)
        refs = [templates] if isinstance(templates, (int, str, SlideTemplate)) else list(templates)
        for ref in refs:
            self._find_template(ref)  # an unknown one fails before anything is made
        return refs

    def _template_demo(self, refs: Sequence[TemplateRef], width: int, engine: Optional[str]):
        """Render a labeled slide per template, from slides made here and taken
        out again, so they're laid out exactly as real ones would be."""
        made: List[Slide] = []
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore", TextOverflowWarning)  # a label in a tiny region is no one's mistake
                for ref in refs:
                    slide = self.add_slide(ref, placeholders=False)
                    made.append(slide)
                    params = inspect.signature(slide._template).parameters
                    fill_demo(slide, [n for n, p in params.items() if _is_image_option(p)])
            return self.render(made, width=width, engine=engine)
        finally:
            for slide in made:
                _drop_slide(self.prs, slide.pptx)
                self._slides.remove(slide)
            self._sync_sections()

    @property
    def slides(self) -> List[Slide]:
        """Every slide added so far, in order."""
        self._sync_sections()  # catches up with slides moved through python-pptx
        return list(self._slides)

    def help(self, topic: Optional[str] = None) -> None:
        """Show a categorized overview of the API, or details on one topic.

        Parameters
        ----------
        topic:
            None (default) prints every method grouped by purpose, the image
            and text types accepted, the :class:`Theme` options and this
            deck's settings. A method name (``'add_slide'``, or
            ``'Slide.set_image'`` for a slide method) prints its signature and
            full docstring. A slide template's name or number (``'image_text'``,
            ``4``) prints its options; a :class:`Slide` prints its template's
            options and the values it was given, as :meth:`Slide.help` does.
            ``'Deck'``, ``'Slide'``, ``'Theme'`` or a category
            name (``'Slides'``, ``'Batches'``, ...) prints that topic. An
            unknown topic suggests the closest matches.

        Notes
        -----
        Output is colored in a terminal and in Jupyter, and plain when piped.
        ``NO_COLOR=1`` turns color off. ``unideck.help()`` gives the same
        overview without a deck.
        """
        show_help(topic, deck=self)

    def __len__(self) -> int:
        return len(self.prs.slides)

    def __enter__(self) -> "Deck":
        if self.path is None:
            raise ValueError(
                "`with Deck(...)` saves on exit, so it needs a path: Deck('out.pptx'). "
                "Without one, call deck.save(path) yourself."
            )
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        if exc_type is None:
            self.save()

    # ---------------------------------------------------------------- helpers

    @property
    def _width(self) -> int:
        return self.prs.slide_width

    @property
    def _height(self) -> int:
        return self.prs.slide_height

    def _slide_indices(self, slides) -> List[int]:
        """Positions in the presentation of ``slides`` (see :meth:`render`)."""
        count = len(self.prs.slides)
        if slides is None:
            return list(range(count))
        if isinstance(slides, (int, Slide)):
            slides = [slides]
        indices = []
        for ref in slides:
            if isinstance(ref, Slide):
                if ref._deck is not self:
                    raise ValueError("That slide belongs to a different Deck")
                indices.append(self.prs.slides.index(ref.pptx))
            elif not -count <= ref < count:
                raise IndexError(f"Deck has {count} slide(s), no slide {ref}")
            else:
                indices.append(ref % count)
        return indices

    def _pick_layout(self, choice: Union[str, int, None], *, title: bool):
        """Find the template layout for title slides or for content slides.

        ``choice`` picks one by name or index (counting across all masters).
        Otherwise title slides use the first layout with a centered title or
        a title plus subtitle, and content slides the first with a title and
        a content placeholder covering at least a quarter of the slide,
        falling back to any layout with a title.
        """
        layouts = [layout for master in self.prs.slide_masters for layout in master.slide_layouts]
        if isinstance(choice, int):
            return layouts[choice]
        if choice is not None:
            for layout in layouts:
                if layout.name == choice:
                    return layout
            raise ValueError(f"No layout named {choice!r}; have {[l.name for l in layouts]}")

        def types(layout):
            return {ph.placeholder_format.type for ph in layout.placeholders}

        if title:
            tests = [lambda l: PP_PLACEHOLDER.CENTER_TITLE in types(l)
                     or {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.SUBTITLE} <= types(l)]
        else:
            quarter = self._width * self._height // 4
            tests = [lambda l: PP_PLACEHOLDER.TITLE in types(l) and any(
                ph.placeholder_format.type in _CONTENT_TYPES and ph.width * ph.height >= quarter
                for ph in l.placeholders)]
        tests.append(lambda l: types(l) & set(_TITLE_TYPES))
        for test in tests:
            for layout in layouts:
                if test(layout):
                    return layout
        raise ValueError("Template has no layout with a title placeholder; pass title_layout/content_layout")

    def _new_slide(self, layout=None):
        self._spots = {}
        self._tables = {}
        self._layout = None
        self._last_text = None
        slide = self.prs.slides.add_slide(layout or self._content_layout)
        # Swap in the template's own example placeholders where it had them.
        for ph in slide.placeholders:
            proto = self._prototypes.get(_placeholder_key(slide.slide_layout, ph))
            if proto is not None:
                new = copy.deepcopy(proto)
                new.nvSpPr.cNvPr.id = ph.shape_id
                ph._element.addprevious(new)
                ph._element.getparent().remove(ph._element)
        if self.theme.background_color:
            fill = slide.background.fill
            fill.solid()
            fill.fore_color.rgb = RGBColor.from_string(self.theme.background_color)
        return slide

    def _content_box(self, slide, title: Optional[TextLike]) -> _Box:
        """Draw the slide title (if any) and return the area left below it,
        having noted the area with a title and without (see :meth:`_place`)."""
        if self._templated:
            title_ph = _placeholder(slide, _TITLE_TYPES)
            self._placeholder_spot("title", slide, title_ph, title)
            content = self._template_content_box(slide, title_ph)
            self._areas = {True: content, False: content}  # the layout saves room for its title either way
            return content

        def area(top):
            return _Box(_MARGIN, top, self._width - 2 * _MARGIN, self._height - _MARGIN - top)

        self._areas = {True: area(_TITLE_TOP + _TITLE_HEIGHT + Inches(0.3)), False: area(_MARGIN)}
        spot = _TextSpot(lambda t: self._add_title(slide, spot, t))
        if title:
            spot.write(title)
        self._spots["title"] = spot
        return self._areas[bool(title)]

    def _add_title(self, slide, spot: _TextSpot, text: TextLike):
        """A slide title's text box, and the accent rule under it unless ``spot`` has one."""
        width = self._width - 2 * _MARGIN
        shape = self._add_text(slide, _Box(_MARGIN, _TITLE_TOP, width, _TITLE_HEIGHT), text, "title",
                               anchor=MSO_ANCHOR.MIDDLE)
        if spot.rule is None:
            # The accent rule sits under the title wherever it's aligned.
            rule_top, rule_width = _TITLE_TOP + _TITLE_HEIGHT, Inches(0.8)
            shift = {"center": (width - rule_width) // 2, "right": width - rule_width}
            spot.rule = self._add_rule(slide, _MARGIN + shift.get(self.theme.style("title").align, 0), rule_top,
                                       rule_width)
        return shape

    def _place(self, place, content: _Box, slide=None, takeaway: Optional[TextLike] = None) -> Dict:
        """Lay out the slide being made: ``place(content)`` gives the box of
        each slot (by number), table and text option in ``content``, the
        area below the title. Given ``slide``, it has a "takeaway" option,
        now ``takeaway``, whose box goes across the bottom of that area, and
        ``place`` gets the rest while there's text in it. The boxes returned
        are kept up to date when :meth:`Slide.set_text` changes the layout.
        With placeholders, room is kept for a title and takeaway either way."""
        if slide is None:
            def laid(content, noted):
                return place(content)
        else:
            def laid(content, noted):
                box = _Box(content.left, content.bottom - _TAKEAWAY_HEIGHT, content.width, _TAKEAWAY_HEIGHT)
                if noted:
                    content = _Box(content.left, content.top, content.width, box.top - _GAP - content.top)
                return {**place(content), "takeaway": box}
        boxes = laid(*((self._areas[True], True) if self._prompting else (content, bool(takeaway))))
        self._layout = (laid, self._areas, boxes)
        if slide is not None:  # made last, by _finish, so it comes last in reading order
            self._last_text = lambda: self._text(
                "takeaway", takeaway, lambda t: self._add_takeaway(slide, boxes["takeaway"], t))
        return boxes

    def _template_content_box(self, slide, title_ph) -> _Box:
        """The layout's main content placeholder, or else the space between
        the header placeholders and the footers."""
        body = self._content_placeholder(slide)
        if body is not None:
            return _Box(body.left, body.top, body.width, body.height)

        mid = self._height // 2
        headers = [ph.top + ph.height for ph in slide.placeholders if ph.top + ph.height <= mid]
        footers = [
            ph.top for ph in slide.slide_layout.placeholders
            if ph.placeholder_format.type in _FOOTER_TYPES and ph.top >= mid
        ]
        top = max(headers, default=_MARGIN - _GAP) + _GAP
        bottom = min(footers, default=self._height - _MARGIN)
        left, width = (title_ph.left, title_ph.width) if title_ph else (_MARGIN, self._width - 2 * _MARGIN)
        return _Box(left, top, width, bottom - top)

    def _content_placeholder(self, slide):
        """The layout's main content placeholder on ``slide`` (the largest
        covering at least a quarter of the slide), or None."""
        quarter = self._width * self._height // 4
        bodies = [
            ph for ph in slide.placeholders
            if ph.placeholder_format.type in _CONTENT_TYPES and ph.width * ph.height >= quarter
        ]
        return max(bodies, key=lambda ph: ph.width * ph.height, default=None)

    def _render(self, image: ImageLike):
        return render_image(image, dpi=self.dpi, close_figures=self.close_figures)[0]

    def _add_picture(self, slide, image: ImageLike, box: _Box, fit: str = "contain", crop=NO_CROP):
        """Insert ``image``, less ``crop``, fitted to ``box`` as ``fit`` says
        (see :func:`place_picture`): by default scaled to fit and centered in it."""
        stream, size = render_image(image, dpi=self.dpi, close_figures=self.close_figures)
        picture = slide.shapes.add_picture(stream, box.left, box.top, box.width, box.height)
        place_picture(picture, box, fit, size, crop)
        set_alt_text(picture, None)  # not python-pptx's "image.png", which a screen reader would read out
        return picture

    def _add_text(self, slide, box: _Box, text: TextLike, style: StyleRef = "body", *,
                  size=None, align=None, anchor):
        """A text box in the theme style ``style``; ``size`` and ``align``
        override it. A size or color the style leaves unset is the body's."""
        t = self.theme
        look = TextStyle(font=t.font, size=t.body_size, color=t.text_color).merged(t.style(style))
        look = look.merged(TextStyle(size=size, align=align))
        shape = slide.shapes.add_textbox(box.left, box.top, box.width, box.height)
        tf = shape.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        fill_text_frame(tf, text, style=look, align=_ALIGNS.get(look.align), **self._text_options)
        return shape

    @property
    def _text_options(self) -> dict:
        """How text is read, for :func:`fill_text_frame` and :func:`fill_placeholder`."""
        return {"theme": self.theme, "markdown": self.markdown}

    def _add_body(self, slide, box: _Box, text: TextLike, style: StyleRef = "body", *,
                  size=None, align=None, anchor, placeholder=None):
        """Body text: with ``template_text``, in the "body" style and while
        the layout's content ``placeholder`` is empty or off the slide, into
        that placeholder, moved to ``box``; otherwise a text box (see
        :meth:`_add_text`). Returns the shape and, for the placeholder, how
        to rewrite it (see :meth:`_fill_placeholder`)."""
        ph = placeholder if self.template_text and self._templated and style == "body" else None
        if (ph is None or ph.placeholder_format.type == PP_PLACEHOLDER.PICTURE
                or ph._element.getparent() is not None and ph.text_frame.text):
            return self._add_text(slide, box, text, style, size=size, align=align, anchor=anchor), None
        if (ph.left, ph.top, ph.width, ph.height) != (box.left, box.top, box.width, box.height):
            ph.left, ph.top, ph.width, ph.height = box.left, box.top, box.width, box.height
        return ph, self._fill_placeholder(slide, ph, text, bullets=True, size=size, align=_ALIGNS.get(align))

    def _fill_placeholder(self, slide, ph, text: TextLike, **options):
        """Write ``text`` into placeholder ``ph`` of ``slide``, putting it back
        if :meth:`_finish` dropped it (see :func:`fill_placeholder`), and
        return a function that rewrites it with the same formatting."""
        keep = first_line_format(ph.text_frame)

        def refill(new_text):
            _restore_placeholder(slide, ph)
            fill_placeholder(ph.text_frame, new_text, keep=keep, **options, **self._text_options)

        refill(text)
        return refill

    def _placeholder_spot(self, name, slide, ph, text: Optional[TextLike]) -> None:
        """Have option ``name``'s text, now ``text`` (if any), go in placeholder
        ``ph`` of ``slide``. A layout without the placeholder has no such option."""
        if ph is not None:
            self._text(name, text, lambda t: (ph, self._fill_placeholder(slide, ph, t)))
        elif text:
            raise ValueError(f"Layout {slide.slide_layout.name!r} has no {name} placeholder")

    def _text(self, name, text: Optional[TextLike], make) -> None:
        """Write option ``name``'s ``text`` (if any) with ``make``, which
        takes text and returns the new shape (or a ``(shape, refill)``
        pair), and remember how so :meth:`Slide.set_text` can change it."""
        spot = _TextSpot(make)
        if text:
            spot.write(text)
        self._spots[name] = spot

    def _table(self, name: str, data, slide, box: _Box, size: Optional[float] = None) -> None:
        """Put table option ``name``'s ``data`` (if any) at the top of ``box``,
        and remember how, so :meth:`Slide.set_table` can replace it."""
        spot = _TextSpot(lambda table: build_table(slide, spot.box, table, self.theme, self._text_options, size=size))
        spot.box = box
        if data is not None:
            spot.write(Table.of(data))
        self._tables[name] = spot

    def _add_takeaway(self, slide, box: _Box, text: TextLike):
        """A "takeaway" text box with a solid fill and a thin solid border."""
        shape = self._add_text(slide, box, text, "takeaway", anchor=MSO_ANCHOR.MIDDLE)
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(self.theme.takeaway_fill)
        shape.line.color.rgb = RGBColor.from_string(self.theme.accent_color)
        shape.line.width = Pt(_TAKEAWAY_BORDER)
        return shape

    def _add_rule(self, slide, left: int, top: int, width: int):
        rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, Inches(0.06))
        rule.fill.solid()
        rule.fill.fore_color.rgb = RGBColor.from_string(self.theme.accent_color)
        rule.line.fill.background()
        rule.shadow.inherit = False
        return rule

    def _finish(self, slide, notes: Optional[str], images: Sequence = (), finishers: Sequence = ()) -> Slide:
        """Drop placeholders left empty (they'd show "Click to add text"),
        attach speaker notes, place ``images`` (``(slot box, image or None)``
        pairs, each finished by the matching one of ``finishers``, if any)
        and record the slide in :attr:`slides`."""
        if self._last_text is not None:
            self._last_text()
            self._last_text = None
        for ph in list(slide.placeholders):
            if not (ph.has_text_frame and ph.text_frame.text.strip()):
                ph._element.getparent().remove(ph._element)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        wrapped = Slide(self, slide, [box for box, _ in images])
        wrapped._finishers[:len(finishers)] = finishers
        wrapped._spots, wrapped._tables, wrapped._layout = self._spots, self._tables, self._layout
        self._spots, self._tables, self._layout = {}, {}, None
        for i, (_, image) in enumerate(images):
            if image is not None:
                wrapped._put_image(i, image)
        if self._prompting:
            wrapped._prompts = {}
            wrapped._sync_prompts()
        self._fit_text(slide, [s.shape for s in wrapped._spots.values() if s.shape is not None], len(self._slides))
        for spot in wrapped._tables.values():
            if spot.shape is not None:
                self._fit_table(slide, spot.shape, spot.box.height, len(self._slides))
        self._slides.append(wrapped)
        self._add_to_section(slide)
        return wrapped

    def _fit_text(self, slide, shapes, index: Optional[int]) -> None:
        """Check that the text of ``shapes`` on ``slide`` (``deck.slides[index]``)
        fits its box, and warn or shrink it as :attr:`overflow` says."""
        if self.overflow not in _OVERFLOW:
            raise ValueError(f"overflow must be one of {_OVERFLOW}, not {self.overflow!r}")
        if self.overflow == "ignore" or not shapes:
            return
        try:
            measure = TextMeasure(self.prs, slide)
            for shape in shapes:
                self._fit_shape(measure, shape, index)
        except RenderError:  # no fonts to measure with
            return

    def _fit_shape(self, measure, shape, index: Optional[int]) -> None:
        # The template's autofit (as the Template Designer's "Autofit") outranks
        # the deck's overflow setting: its text shrinks, or its box grows.
        fit = getattr(shape, _TEMPLATE_FIT) if hasattr(shape, _TEMPLATE_FIT) else \
            measure.placeholder_autofit(shape._element)
        if fit == "resize":
            return  # PowerPoint makes the box as tall as its text
        body_pr = shape.text_frame._txBody.bodyPr
        shrink = self.overflow == "shrink" or fit == "shrink"
        if shrink:
            _set_autofit(body_pr, None)  # measure the text at full size
        over = measure.overflow(shape._element)
        if over <= _FITS:
            if fit == "shrink":
                _set_autofit(body_pr, 1.0)  # fits at full size, and still shrinks if text is added
            return
        if shrink:
            # The largest step that fits; overflow shrinks as the scale does.
            lo, hi = 0, len(_SHRINK_STEPS)
            while lo < hi:
                mid = (lo + hi) // 2
                if measure.overflow(shape._element, *_SHRINK_STEPS[mid]) <= _FITS:
                    hi = mid
                else:
                    lo = mid + 1
            _set_autofit(body_pr, *_SHRINK_STEPS[min(lo, len(_SHRINK_STEPS) - 1)])
            if lo < len(_SHRINK_STEPS):
                return
            over = measure.overflow(shape._element, *_SHRINK_STEPS[-1])
        where = f"slide {index + 1}" if index is not None else "a slide"
        text = shape.text_frame.text.replace("\v", " ").replace("\n", " ")
        text = text[:40] + "..." if len(text) > 40 else text
        if shrink:
            advice = f" even at {_SHRINK_STEPS[-1][0]:.0%} size; shorten it"
        else:
            advice = "; shorten it, or use Deck(overflow='shrink') to scale it down"
        warnings.warn(f"Text on {where} is {over:.0%} too tall for its box{advice}: {text!r}",
                      TextOverflowWarning, stacklevel=_caller_stacklevel())

    def _fit_table(self, slide, frame, room: Optional[int], index: Optional[int], *, natural: bool = True) -> None:
        """Make the rows of the table in ``frame`` as tall as their text
        needs, and if the table is then taller than ``room`` (EMU), warn or
        shrink its text as :attr:`overflow` says. With ``natural=False``
        (a table unideck didn't make) rows only grow, and room isn't checked."""
        if self.overflow not in _OVERFLOW:
            raise ValueError(f"overflow must be one of {_OVERFLOW}, not {self.overflow!r}")
        rows = frame.table.rows
        old = [row.height for row in rows]

        def lay_out() -> int:
            if natural:
                for row in rows:
                    row.height = 0  # rows only grow as they're measured, so start small
            heights = measure.table_rows(frame._element)
            for row, before, height in zip(rows, old, heights):
                row.height = height if natural else max(before, height)
            frame.height = sum(row.height for row in rows)
            return frame.height

        try:
            measure = TextMeasure(self.prs, slide)
            height = lay_out()
        except RenderError:  # no fonts to measure with: leave the rows as they are
            for row, before in zip(rows, old):
                row.height = before
            return
        if room is None or self.overflow == "ignore" or height <= room * (1 + _FITS):
            return
        runs = [run for row in rows for cell in row.cells for p in cell.text_frame.paragraphs for run in p.runs]
        sizes = [run.font.size for run in runs]
        scale = 1.0
        if self.overflow == "shrink":
            for scale, _ in _SHRINK_STEPS:
                for run, size in zip(runs, sizes):
                    if size is not None:
                        run.font.size = Emu(int(size * scale))
                height = lay_out()
                if height <= room * (1 + _FITS):
                    return
        over = height / room - 1
        where = f"slide {index + 1}" if index is not None else "a slide"
        if self.overflow == "shrink":
            advice = f" even with its text at {scale:.0%} size; use fewer rows, or a smaller font_size"
        else:
            advice = "; use fewer rows or a smaller font_size, or Deck(overflow='shrink') to scale it down"
        warnings.warn(f"The table on {where} is {over:.0%} too tall for its space{advice}",
                      TextOverflowWarning, stacklevel=_caller_stacklevel())


# The built-in slide templates, numbered from 1 in this order, and the Deck
# method that builds each.
_SLIDE_TEMPLATES = {
    "title": Deck._title_slide,
    "image": Deck._image_slide,
    "two_images": Deck._two_images_slide,
    "image_text": Deck._image_text_slide,
    "text": Deck._text_slide,
    "table": Deck._table_slide,
}
_builder_names = {build: name for name, build in _SLIDE_TEMPLATES.items()}


def _set_autofit(body_pr, font_scale: Optional[float], spacing_cut: float = 0.0) -> None:
    """Make a text body shrink its text on overflow, stored as shrunk to
    ``font_scale`` with line spacing cut by ``spacing_cut``, as PowerPoint
    does; with ``font_scale=None``, remove any autofit unideck set."""
    for tag in ("a:noAutofit", "a:normAutofit", "a:spAutoFit"):
        for el in body_pr.findall(qn(tag)):
            if font_scale is not None or tag == "a:normAutofit":
                body_pr.remove(el)
    if font_scale is None:
        return
    attrs = {"fontScale": str(round(font_scale * 100000))} if font_scale < 1 else {}
    if spacing_cut:
        attrs["lnSpcReduction"] = str(round(spacing_cut * 100000))
    body_pr.insert_element_before(body_pr.makeelement(qn("a:normAutofit"), attrs),
                                  "a:scene3d", "a:sp3d", "a:flatTx", "a:extLst")


def _caller_stacklevel() -> int:
    """The ``stacklevel`` that makes a warning point at the first caller
    outside unideck, from the function calling :func:`warnings.warn`."""
    frame, level = sys._getframe(2), 2
    while frame is not None and frame.f_globals.get("__name__", "").startswith("unideck."):
        frame, level = frame.f_back, level + 1
    return level


def _is_image_option(param: inspect.Parameter) -> bool:
    """Whether a template's option is an image (one slot each, in order)."""
    return "ImageLike" in str(param.annotation)


_ALIGNS = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
_ANCHORS = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}
# The formatting Slide.add_text_box takes: TextBoxShape's, but for the position and size.
_BOX_FORMATS = ("font", "font_size", "font_color", "bold", "italic", "underline", "align", "anchor", "line_spacing",
                "space_before", "space_after", "margin", "margin_left", "margin_top", "margin_right", "margin_bottom",
                "fill_color", "fill_transparency", "border_color", "border_width", "border_linestyle")


def _region_box(content: _Box, region, gap: int) -> _Box:
    """Where a SlideTemplate region lands in ``content``. Fractions are taken of
    the area plus one ``gap`` (EMU), and each region gives up a gap at its
    far end, so neighbors are a gap apart, outer edges stay flush with the
    area and equal fractions make equal boxes."""
    width, height = content.width + gap, content.height + gap
    left = content.left + int(region.left * width)
    top = content.top + int(region.top * height)
    right = content.left + int((region.left + region.width) * width) - gap
    bottom = content.top + int((region.top + region.height) * height) - gap
    return _Box(left, top, right - left, bottom - top)


def _slide_region_box(region, width: int, height: int) -> _Box:
    """Where a SlideTemplate region with ``area="slide"`` lands: its
    fractions taken of the whole slide, ``width`` by ``height`` (EMU)."""
    left, top = int(region.left * width), int(region.top * height)
    right, bottom = int((region.left + region.width) * width), int((region.top + region.height) * height)
    return _Box(left, top, right - left, bottom - top)


def _placeholder(slide, types):
    """The first placeholder on ``slide`` whose type is in ``types``."""
    for ph in slide.placeholders:
        if ph.placeholder_format.type in types:
            return ph
    return None


def _restore_placeholder(slide, ph) -> None:
    """Put ``ph`` back on ``slide`` if :meth:`Deck._finish` dropped it, under a
    new id, as a shape added since may have taken its old one."""
    if ph._element.getparent() is None:
        ph._element.nvSpPr.cNvPr.id = slide.shapes._next_shape_id
        slide.shapes._spTree.insert_element_before(ph._element, "p:extLst")


def _remove_shape(shape) -> None:
    """Take ``shape`` off its slide, if a placeholder dropped by :meth:`Deck._finish` isn't already."""
    parent = shape._element.getparent()
    if parent is not None:
        parent.remove(shape._element)


def _next_placeholder_idx(slide) -> int:
    """An idx for a placeholder on ``slide`` that no layout's should match."""
    return max([999] + [ph.placeholder_format.idx for ph in slide.placeholders]) + 1


def _empty_placeholder(slide, kind: str, name: str, box: _Box):
    """A new empty placeholder of ``kind`` ("pic", or None for general content,
    whose icons include a table: LibreOffice draws a "tbl" one, solid blue) on
    ``slide``, filling ``box``."""
    shape_id = slide.shapes._next_shape_id
    kind = f'type="{kind}" ' if kind else ""
    sp = parse_xml(
        f'''<p:sp {nsdecls("p", "a")}><p:nvSpPr><p:cNvPr id="{shape_id}" name="{name} {shape_id}"/>'''
        '''<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'''
        f'''<p:nvPr><p:ph {kind}idx="{_next_placeholder_idx(slide)}"/></p:nvPr></p:nvSpPr>'''
        f'''<p:spPr><a:xfrm><a:off x="{box.left}" y="{box.top}"/><a:ext cx="{box.width}" cy="{box.height}"/></a:xfrm>'''
        '''<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>'''
        # LibreOffice shows the master's sample text in a placeholder with no text of its own.
        '''<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'''
    )
    slide.shapes._spTree.insert_element_before(sp, "p:extLst")
    return slide.shapes._shape_factory(sp)


_BOX_LOOKS = {qn(f"a:{tag}") for tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill", "ln")}


def _empty_text_placeholder(slide, shape, key) -> None:
    """Empty ``shape``, which holds sample text. A text box becomes a placeholder
    for option ``key``, whose text is to look as the sample's did."""
    body = shape.text_frame._txBody
    if not shape.is_placeholder:
        lst = body.find(qn("a:lstStyle"))
        if lst is None:
            lst = body.makeelement(qn("a:lstStyle"), {})
            body.bodyPr.addnext(lst)
        level = lst.find(qn("a:lvl1pPr"))
        if level is None:
            level = lst.makeelement(qn("a:lvl1pPr"), {})
            lst.insert(0, level)
        first = body.find(qn("a:p"))
        p_pr = first.find(qn("a:pPr"))
        # What the sample's text box didn't have, the master's placeholders would give it.
        level.set("algn", p_pr.get("algn", "l") if p_pr is not None else "l")
        if not _bulleted(shape._element):
            level.set("marL", "0")
            level.set("indent", "0")
            _put(level, level.makeelement(qn("a:buNone"), {}), _PARAGRAPH)
            if level.find(qn("a:spcBef")) is None:
                before = parse_xml(f'<a:spcBef {nsdecls("a")}><a:spcPts val="0"/></a:spcBef>')
                _put(level, before, _PARAGRAPH)
        run = first.find(f"{qn('a:r')}/{qn('a:rPr')}")
        if run is not None:
            look = copy.deepcopy(run)
            look.tag = qn("a:defRPr")
            for attr in ("lang", "dirty", "err"):
                look.attrib.pop(attr, None)
            _put(level, look, _PARAGRAPH)
        kind = {"title": "title", "subtitle": "subTitle"}.get(key, "body")
        idx = "" if kind == "title" else f' idx="{_next_placeholder_idx(slide)}"'
        for fit in body.bodyPr.findall(qn("a:spAutoFit")):  # keep its size while empty
            body.bodyPr.remove(fit)
        # No fill or border while empty, so it shows nothing in a slide show;
        # the text box that replaces it when it's filled brings them back.
        sp_pr = shape._element.spPr
        for child in list(sp_pr):
            if child.tag in _BOX_LOOKS:
                sp_pr.remove(child)
        nv = shape._element.nvSpPr
        nv.cNvPr.set("name", f"{ {'title': 'Title', 'subTitle': 'Subtitle'}.get(kind, 'Text Placeholder')} {shape.shape_id}")
        nv.cNvSpPr.attrib.pop("txBox", None)
        if nv.cNvSpPr.find(qn("a:spLocks")) is None:
            nv.cNvSpPr.append(parse_xml(f'<a:spLocks {nsdecls("a")} noGrp="1"/>'))
        nv.nvPr.insert(0, parse_xml(f'<p:ph {nsdecls("p")} type="{kind}"{idx}/>'))
    shape.text_frame.clear()


def _placeholder_key(layout, ph):
    fmt = ph.placeholder_format
    return layout.part.partname, fmt.type, fmt.idx


def _position(to: Optional[int], count: int, where: str) -> int:
    """Where to insert into a list of ``count`` items so the new one ends
    up at index ``to`` (negative counts from the end; None means last)."""
    if to is None:
        return count
    if not isinstance(to, numbers.Integral) or isinstance(to, bool):
        raise TypeError(f"to must be an index (an int), not {type(to).__name__}")
    if not -count - 1 <= to <= count:
        raise IndexError(f"to={to} is out of range for {where}: use 0 to {count}, or -1 to {-count - 1}")
    return to % (count + 1)


def _drop_slide(prs, slide) -> None:
    """Remove ``slide`` from ``prs``."""
    id_list = prs.slides._sldIdLst
    for sld_id in list(id_list):
        if prs.part.related_part(sld_id.rId) is slide.part:
            prs.part.drop_rel(sld_id.rId)
            id_list.remove(sld_id)
            return


def _take_prototypes(prs, remove: bool = True) -> dict:
    """Return the placeholders on ``prs``'s slides, emptied of text (see
    :func:`_blank_placeholder`), keyed by (layout, type, idx); the first
    slide using a layout wins. With ``remove``, remove every slide too."""
    prototypes = {}
    for slide in prs.slides:
        for ph in slide.placeholders:
            key = _placeholder_key(slide.slide_layout, ph)
            if key not in prototypes:
                prototypes[key] = _blank_placeholder(copy.deepcopy(ph._element))
    if not remove:
        return prototypes
    id_list = prs.slides._sldIdLst
    for sld_id in list(id_list):
        prs.part.drop_rel(sld_id.rId)
        id_list.remove(sld_id)
    return prototypes


def _blank_placeholder(sp):
    """``sp``, a placeholder element, with its text taken out but its first
    line's formatting kept (as the paragraph's end properties, where
    :func:`first_line_format` finds it), so a slide it's copied onto
    doesn't show the example's text."""
    tx_body = sp.find(qn("p:txBody"))
    if tx_body is None:  # a picture or table placeholder
        return sp
    first, *rest = tx_body.findall(qn("a:p"))
    for p in rest:
        tx_body.remove(p)
    rPr = (first.xpath("./a:r/a:rPr") + first.xpath("./a:endParaRPr") or [None])[0]
    end = copy.deepcopy(rPr) if rPr is not None else None
    for child in list(first):
        if child.tag != qn("a:pPr"):
            first.remove(child)
    if end is not None:
        end.tag = qn("a:endParaRPr")
        first.append(end)
    return sp
