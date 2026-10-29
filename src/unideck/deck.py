"""Deck: the main entry point for building presentations."""

from __future__ import annotations

import copy
import difflib
import inspect
import io
import os
import sys
import warnings
from dataclasses import dataclass
from itertools import islice
from typing import Dict, Iterable, List, Optional, Sequence, Union

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches

from pptx.oxml.ns import qn

from ._help import show_help
from .draw import TextMeasure
from .images import ImageLike, render_image
from .templates import ImageSlot, SlideTemplate, TextBox
from .render import ENGINES, RenderError, grid, render_slides, show_image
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
_CAPTION_HEIGHT = Inches(0.45)
_PREVIEW_WIDTH = 960  # pixels
_OVERFLOW = ("warn", "shrink", "ignore")
# Autofit steps for overflow="shrink", largest first: (font scale, line spacing cut).
_SHRINK_STEPS = [(s / 1000, 0.0 if s > 900 else 0.1 if s > 800 else 0.2) for s in range(975, 499, -25)]
_FITS = 0.01  # text this much (a fraction of its box) too tall still counts as fitting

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

    def write(self, text: Optional[TextLike]) -> None:
        """Put ``text`` here, or with None take the text away."""
        if text is None:
            if self.shape is not None:
                self.shape._element.getparent().remove(self.shape._element)
            self.shape = self.refill = None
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
    be swapped or filled in later with :meth:`set_image`. Slots are numbered
    left to right from 0. The python-pptx slide is ``.pptx``; any other
    attribute (``shapes``, ``notes_slide``, ...) is looked up on it.

    In Jupyter a slide shows a picture of itself when it ends a cell (see
    :meth:`Deck.render`).
    """

    def __init__(self, deck: "Deck", pptx_slide, boxes: Sequence[_Box] = ()) -> None:
        self.pptx = pptx_slide
        self._deck = deck
        self._boxes = list(boxes)
        self._pictures = [None] * len(self._boxes)
        # Per slot, None or a function that finishes a new picture (its
        # look and stacking order) on a slide copied by SlideTemplate.from_slide.
        self._finishers: List = [None] * len(self._boxes)
        # Set by Deck.add_slide: the template's builder and the options given,
        # less images (the slots hold those, and figures shouldn't be kept).
        self._template = None
        self._options: Dict = {}
        # Where each text option went, for set_text: {"title": spot, ("captions", 0): spot, ...}.
        self._spots: Dict = {}

    @property
    def slide_template(self) -> Optional[str]:
        """The name of the template the slide was made as, e.g. "image_text"."""
        return getattr(self._template, "name", None) or _builder_names.get(self._template)

    @property
    def slots(self) -> int:
        """How many image slots the slide has."""
        return len(self._boxes)

    @property
    def pictures(self) -> List:
        """The picture shape in each slot, or None where a slot is empty."""
        return list(self._pictures)

    def set_image(self, image: ImageLike, slot: int = 0):
        """Put ``image`` in ``slot``, replacing any picture already there.

        The image is scaled to fit the slot, as when the slide was made.
        Returns the new picture shape.
        """
        self.clear_image(slot)
        picture = self._deck._add_picture(self.pptx, image, self._boxes[slot])
        if self._finishers[slot] is not None:
            self._finishers[slot](picture)
        self._pictures[slot] = picture
        return picture

    def clear_image(self, slot: int = 0) -> None:
        """Remove the picture in ``slot``, leaving the slot empty."""
        if not -self.slots <= slot < self.slots:
            raise IndexError(f"Slide has {self.slots} image slot(s), no slot {slot}")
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

    def set_text(self, **options) -> None:
        """Change the slide's text, by the option names of its template.

        ``slide.set_text(title="New title", text=["a", "b"])`` replaces the
        text, styled as when the slide was made; None removes it, and
        ``notes`` sets the speaker notes. Text can be added where the slide
        has room for it: the ``text`` of "text" and "image_text" slides, a
        :class:`SlideTemplate`'s text boxes, the subtitle of a title slide
        without a template, and captions on a slide made with any. A
        title or caption the slide was made without can't be added later,
        as the layout made no room for it.
        """
        writes = []
        for name, value in options.items():
            if name == "notes":
                continue
            if name == "captions":
                values = list(value) if value is not None else [None, None]
                writes += [(("captions", i), v) for i, v in enumerate(values)]
            else:
                writes.append((name, value))
        for key, _ in writes:
            if key not in self._spots:
                self._no_text_option(key[0] if isinstance(key, tuple) else key)

        changed = []
        for key, value in writes:
            spot = self._spots[key]
            if value is not None and spot.shape is None and spot.make is None:
                self._no_text_option(key[0] if isinstance(key, tuple) else key)
            spot.write(value)
            if spot.shape is not None:
                changed.append(spot.shape)
        if "notes" in options:
            self.pptx.notes_slide.notes_text_frame.text = options["notes"] or ""
        for name, value in options.items():
            if value is None:
                self._options.pop(name, None)
            else:
                self._options[name] = list(value) if name == "captions" else value
        index = next((i for i, s in enumerate(self._deck._slides) if s is self), None)
        self._deck._fit_text(self.pptx, changed, index)

    def _no_text_option(self, name: str):
        text = sorted({k[0] if isinstance(k, tuple) else k for k in self._spots} | {"notes"})
        if self._template is None:
            raise TypeError(f"set_text() got {name!r}, but this slide wasn't made with add_slide, so only its "
                            "notes can be set; change its text through slide.pptx")
        params = inspect.signature(self._template).parameters if self._template is not None else {}
        if name in params and _is_image_option(params[name]):
            raise ValueError(f"{name!r} is an image; use slide.set_image(image, slot)")
        if name in params:
            raise ValueError(f"This slide was made without a {name}, so it has no room for one; "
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
        pptx = self.__dict__.get("pptx")
        if pptx is None:
            raise AttributeError(name)
        return getattr(pptx, name)

    def __repr__(self) -> str:
        filled = sum(p is not None for p in self._pictures)
        template = f" {self.slide_template!r}" if self.slide_template else ""
        return f"<unideck.Slide{template}: {filled} of {self.slots} image slots filled>"


class Deck:
    """A PowerPoint presentation built one slide at a time.

    :meth:`add_slide` appends a slide from any template (1 title, 2 image,
    3 two images, 4 image with text, 5 text, or one of your own made with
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
        Read every plain string of slide text (titles and captions too) as
        Markdown, as if wrapped in :func:`md` (default True). Text in a
        :class:`Span` or :class:`Rich` is always taken as is, and
        ``markdown=False`` takes plain strings as is too. Can be changed
        later through the attribute of the same name.
    template_text:
        With a template, put each slide's body text into the layout's
        content placeholder, so it takes the template's fonts, sizes,
        colors, bullets and spacing instead of the theme's: the ``text`` of
        "text" and "image_text" slides (on "image_text" the placeholder is
        moved beside the image) and the first text box in the "body" style
        of a :class:`SlideTemplate`. ``font_size`` and a text box's ``size`` and
        ``align`` still apply. Text in another style (``text_style=...``),
        captions and further text boxes keep the theme's look. Plain
        strings stay paragraphs and lists stay bullets. Can be changed
        later through the attribute of the same name.
    overflow:
        What to do about text too tall for its box, measured as the
        built-in renderer lays it out (so with the fonts installed here):
        "warn" (default) warns with a :class:`TextOverflowWarning`,
        "shrink" sets the box to shrink its text on overflow (PowerPoint's
        autofit) by as much as it needs, down to half size, and "ignore"
        doesn't check. Can be changed later through the attribute of the
        same name.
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
    ) -> None:
        if template_text and template is None:
            raise ValueError("template_text puts text into a template's placeholders; pass template= too")
        self._setup(
            Presentation(template), path, templated=template is not None, keep_slides=False,
            title_layout=title_layout, content_layout=content_layout, theme=theme, widescreen=widescreen,
            dpi=dpi, close_figures=close_figures, render_engine=render_engine,
            slide_templates=slide_templates, markdown=markdown, template_text=template_text, overflow=overflow,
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
        python-pptx slide is ``.pptx`` as usual, and
        ``slide.set_text(notes=...)`` changes their speaker notes. With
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
        )
        return deck

    def _setup(self, prs, path, *, templated: bool, keep_slides: bool, title_layout, content_layout, theme,
               widescreen, dpi, close_figures, render_engine, slide_templates, markdown, template_text,
               overflow) -> None:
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
        self._spots: Dict = {}  # the text spots of the slide being made
        self.prs = prs
        self._templated = templated
        self._prototypes = _take_prototypes(prs, remove=not keep_slides) if templated else {}
        self._slides: List[Slide] = [Slide(self, slide) for slide in prs.slides]
        self._slide_templates = list(_SLIDE_TEMPLATES.items())
        for template in slide_templates:
            self.add_slide_template(template)
        if self._templated:
            self._title_layout = self._pick_layout(title_layout, title=True)
            self._content_layout = self._pick_layout(content_layout, title=False)
        else:
            self._title_layout = self._content_layout = self.prs.slide_layouts[_BLANK_LAYOUT]
            if widescreen:
                self.prs.slide_width = Emu(12192000)  # 13.333 in
                self.prs.slide_height = Emu(6858000)  # 7.5 in

    # ------------------------------------------------------------------ slides

    def add_slide(self, template: TemplateRef, **options) -> Slide:
        """Append a slide laid out as ``template`` and return it.

        ``template`` is a slide template's number or name (see
        :attr:`slide_templates`), or a :class:`SlideTemplate`. Options are
        passed by keyword and depend on the template. Every template
        takes ``title`` and ``notes`` (speaker notes). Where a template takes an
        image, None (the default) leaves its slot empty for
        :meth:`Slide.set_image`. ``text`` is a string (newlines start
        paragraphs) or a list of bullet points; nested lists become
        sub-bullets. Wherever text goes (titles and captions too), plain
        strings are read as Markdown (unless the deck was made with
        ``markdown=False``), and a :class:`Span` or :class:`Rich` formats
        part of it, taken as is.

        ``deck.help("image_text")`` (or ``deck.help(4)``) prints one template's
        options in full, and ``slide.help()`` those of a slide already made.

        Templates
        ---------
        1, title:
            A centered ``title`` (required), an accent rule and an optional
            ``subtitle``. With a template, the title and subtitle go into the
            title layout's placeholders instead and take the template's
            styling.
        2, image:
            One ``image`` filling the slide below the title, with an optional
            ``caption``.
        3, two_images:
            ``left`` and ``right`` images side by side, each scaled to fit
            half the slide (slot 0 is left, 1 is right). ``captions`` is a
            ``(left, right)`` pair of strings or Nones.
        4, image_text:
            One large ``image`` with ``text`` (required) beside it.
            ``text_side`` is "right" (default) or "left"; ``image_fraction``
            (default 0.62) is the share of the width the image gets;
            ``text_style`` (a theme style name or a :class:`TextStyle`) and
            ``font_size`` change the text's look.
        5, text:
            A full-width block of ``text`` (required) below the title;
            ``text_style`` and ``font_size`` change the text's look.
        6 and up:
            Templates of your own, in the order they were added with
            :meth:`add_slide_template`; see :class:`SlideTemplate`.

        Examples
        --------
        ``deck.add_slide("title", title="Results", subtitle="Batch 7")``
        ``deck.add_slide("image", image=fig, title="EGT", caption="Engine A")``
        ``deck.add_slide("two_images", left=a, right=b, captions=["A", "B"])``
        ``deck.add_slide("image_text", image=fig, text=["Peak 718 °C"])``
        ``deck.add_slide("text", title="Takeaways", text=["Stable", "Quiet"])``
        ``deck.add_slide(5, title="Takeaways", text=["Stable", "Quiet"])``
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
        try:
            slide = build(self, **options)
        except Exception:
            # Don't leave a half-made slide behind, e.g. after a bad style name.
            for extra in list(self.prs.slides)[made:]:
                _drop_slide(self.prs, extra)
            raise
        slide._template = build
        slide._options = {n: v for n, v in options.items() if not _is_image_option(sig.parameters[n])}
        return slide

    def add_slide_template(self, template: SlideTemplate) -> int:
        """Register a :class:`SlideTemplate` and return its number.

        Numbers continue after the built-in templates (1 to 5), so the first
        template added is 6. After that :meth:`add_slide` takes the template's
        number or name. The style names its text boxes use must be in the
        deck's theme.
        """
        if not isinstance(template, SlideTemplate):
            raise TypeError(f"add_slide_template takes a SlideTemplate, not {type(template).__name__}")
        if any(name == template.name for name, _ in self._slide_templates):
            raise ValueError(f"This deck already has a slide template named {template.name!r}")
        for region in template.regions:
            if isinstance(region, TextBox):
                self.theme.style(region.style)  # its style names must be the theme's
        self._slide_templates.append((template.name, template))
        return len(self._slide_templates)

    @property
    def slide_templates(self) -> Dict[int, str]:
        """The slide templates :meth:`add_slide` knows, as ``{number: name}``."""
        return {i: name for i, (name, _) in enumerate(self._slide_templates, 1)}

    def _find_template(self, template: TemplateRef):
        """The builder for ``template``: a number, a name or a SlideTemplate."""
        if isinstance(template, SlideTemplate):
            return template
        if isinstance(template, int) and not isinstance(template, bool):
            if 1 <= template <= len(self._slide_templates):
                return self._slide_templates[template - 1][1]
            raise ValueError(f"No slide template {template}; this deck has {self._template_list()}")
        for name, build in self._slide_templates:
            if name == template:
                return build
        close = difflib.get_close_matches(str(template), [name for name, _ in self._slide_templates], n=1)
        hint = f"; did you mean {close[0]!r}?" if close else ""
        raise ValueError(f"Unknown slide template {template!r}; this deck has {self._template_list()}{hint}")

    def _template_list(self) -> str:
        return ", ".join(f"{i} {name!r}" for i, name in self.slide_templates.items())

    def _title_slide(
        self, *, title: TextLike, subtitle: Optional[TextLike] = None, notes: Optional[str] = None
    ) -> Slide:
        """A centered title, an accent rule and an optional subtitle.

        With a template, the title and subtitle go into the title layout's
        placeholders instead and take the template's styling.

        Options
        -------
        title:
            The title (required).
        subtitle:
            A line or two below the rule: a string or a list of bullets.
        notes:
            Speaker notes.
        """
        if self._templated:
            slide = self._new_slide(self._title_layout)
            self._placeholder_text("title", _placeholder(slide, _TITLE_TYPES), title)
            if subtitle:
                sub = _placeholder(slide, _SUBTITLE_TYPES)
                if sub is None:
                    raise ValueError(f"Layout {slide.slide_layout.name!r} has no subtitle placeholder")
                self._placeholder_text("subtitle", sub, subtitle)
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
        caption: Optional[TextLike] = None,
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
        caption:
            A line of muted text under the image.
        notes:
            Speaker notes.
        """
        slide = self._new_slide()
        content = self._content_box(slide, title)
        caption_h = _CAPTION_HEIGHT if caption else 0
        slot = _Box(content.left, content.top, content.width, content.height - caption_h)
        if caption:
            box = _Box(slot.left, slot.bottom, slot.width, caption_h)
            self._text("caption", caption, lambda t: self._add_caption(slide, box, t))
        return self._finish(slide, notes, [(slot, image)])

    def _two_images_slide(
        self,
        *,
        left: Optional[ImageLike] = None,
        right: Optional[ImageLike] = None,
        title: Optional[TextLike] = None,
        captions: Optional[Sequence[Optional[TextLike]]] = None,
        notes: Optional[str] = None,
    ) -> Slide:
        """Two images side by side, each scaled to fit half the slide.

        Options
        -------
        left:
            The left picture (slot 0). None leaves the slot empty for
            :meth:`Slide.set_image`.
        right:
            The right picture (slot 1), likewise.
        title:
            The slide title.
        captions:
            A ``(left, right)`` pair of captions, either of which may be None.
        notes:
            Speaker notes.
        """
        slide = self._new_slide()
        content = self._content_box(slide, title)
        captions = list(captions or [])
        caption_h = _CAPTION_HEIGHT if any(captions) else 0
        half = (content.width - _GAP) // 2

        slots = []
        for i, image in enumerate((left, right)):
            slot = _Box(content.left + i * (half + _GAP), content.top, half, content.height - caption_h)
            slots.append((slot, image))
            if caption_h:
                box = _Box(slot.left, slot.bottom, half, caption_h)
                self._text(("captions", i), captions[i] if i < len(captions) else None,
                           lambda t, box=box: self._add_caption(slide, box, t))

        return self._finish(slide, notes, slots)

    def _image_text_slide(
        self,
        *,
        text: TextLike,
        image: Optional[ImageLike] = None,
        title: Optional[TextLike] = None,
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
            The text (required): a string, where newlines start paragraphs,
            or a list of bullets, where a nested list becomes sub-bullets.
        image:
            The picture (slot 0), scaled to fit. None leaves the slot empty
            for :meth:`Slide.set_image`.
        title:
            The slide title.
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
        image_w = int((content.width - _GAP) * image_fraction)
        text_w = content.width - _GAP - image_w

        if text_side == "right":
            image_left, text_left = content.left, content.left + image_w + _GAP
        else:
            text_left, image_left = content.left, content.left + text_w + _GAP

        box = _Box(text_left, content.top, text_w, content.height)
        self._text("text", text, lambda t: self._add_body(slide, box, t, text_style, size=font_size,
                                                          anchor=MSO_ANCHOR.MIDDLE))
        return self._finish(slide, notes, [(_Box(image_left, content.top, image_w, content.height), image)])

    def _text_slide(
        self,
        *,
        text: TextLike,
        title: Optional[TextLike] = None,
        font_size: Optional[float] = None,
        text_style: StyleRef = "body",
        notes: Optional[str] = None,
    ) -> Slide:
        """A full-width block of text below the title.

        Options
        -------
        text:
            The text (required): a string, where newlines start paragraphs,
            or a list of bullets, where a nested list becomes sub-bullets.
        title:
            The slide title.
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
        content = self._content_box(slide, title)
        self._text("text", text, lambda t: self._add_body(slide, content, t, text_style, size=font_size,
                                                          anchor=MSO_ANCHOR.TOP))
        return self._finish(slide, notes)

    def _custom_slide(self, template: SlideTemplate, *, title=None, notes=None, **values) -> Slide:
        if template._copy is not None:
            return self._copied_slide(template, title=title, notes=notes, **values)
        for region in template.regions:
            if isinstance(region, TextBox):
                self.theme.style(region.style)  # an unknown name fails before the slide is made
        slide = self._new_slide()
        content = self._content_box(slide, title)
        # The content area depends on the slide's layout, so a gap too wide
        # for a region only shows up here; take the slide back out if so.
        boxes = [_region_box(content, region, Inches(template.gap)) for region in template.regions]
        for region, box in zip(template.regions, boxes):
            if box.width <= 0 or box.height <= 0:
                _drop_slide(self.prs, slide)
                raise ValueError(
                    f"SlideTemplate {template.name!r}: region {region.name!r} has no room left "
                    f"with gap={template.gap} in; make it bigger or the gap smaller"
                )
        slots = []
        for region, box in zip(template.regions, boxes):
            value = values.get(region.name)
            if isinstance(region, ImageSlot):
                slots.append((box, value))
            else:
                self._text(region.name, value, lambda t, region=region, box=box: self._add_body(
                    slide, box, t, region.style, size=region.size, align=region.align,
                    anchor=_ANCHORS[region.anchor]))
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
        values["title"] = title
        for name in names:
            if name in images:
                slots.append((_Box(*source.box(name, size)), values.get(name)))
                finishers.append(lambda pic, name=name: source.frame(pic, name, below[name]))
            else:
                self._text(name, values.get(name), lambda t, name=name: self._copied_text(
                    slide, source, name, size, below[name], t))
        return self._finish(slide, notes, slots, finishers)

    def _copied_text(self, slide, source, name: str, size, below, text: TextLike):
        """Option ``name``'s text box on a copied slide, holding ``text``."""
        shape = source.add_text(slide, name, size, below)
        bulleted = source.bulleted(name)
        return shape, self._fill_placeholder(shape, text, bullets=bulleted, make_bullets=not bulleted)

    # ------------------------------------------------------------------- batch

    def add_image_pairs(
        self,
        images: Iterable[ImageLike],
        *,
        titles: Optional[Iterable[Optional[TextLike]]] = None,
        captions: Optional[Iterable[Optional[TextLike]]] = None,
    ) -> List[Slide]:
        """Lay out a stream of images two per slide.

        ``images`` may be a generator, so plots can be produced lazily and
        (with ``close_figures=True``) released as they are placed. ``titles``
        gives one title per slide; ``captions`` gives one caption per image.
        An odd final image gets a slide of its own in the left slot.
        """
        images = iter(images)
        titles = iter(titles) if titles is not None else None
        captions = iter(captions) if captions is not None else None
        slides = []
        while True:
            # Render each image as soon as it's drawn: some plotting tools
            # (e.g. unichart) wipe the previous figure when making the next.
            pair = [self._render(image) for image in islice(images, 2)]
            if not pair:
                return slides
            slides.append(
                self.add_slide(
                    "two_images",
                    left=pair[0],
                    right=pair[1] if len(pair) > 1 else None,
                    title=next(titles, None) if titles else None,
                    captions=list(islice(captions, len(pair))) if captions else None,
                )
            )

    # ----------------------------------------------------------------- output

    def save(self, path: Optional[PathLike] = None) -> PathLike:
        """Write the .pptx file and return its path.

        ``path`` defaults to :attr:`path`. A path given here becomes the
        deck's :attr:`path`, so later saves without one go to the same file.
        """
        path = path or self.path
        if path is None:
            raise ValueError("No path given to save() and none set on the Deck")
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
          charts, tables, rotation and effects). It prints a one-line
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

    @property
    def slides(self) -> List[Slide]:
        """Every slide added so far, in order."""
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
        """Draw the slide title (if any) and return the area left below it."""
        if self._templated:
            title_ph = _placeholder(slide, _TITLE_TYPES)
            if title:
                self._placeholder_text("title", title_ph, title)
            return self._template_content_box(slide, title_ph)

        top = _MARGIN
        if title:
            width = self._width - 2 * _MARGIN
            box = _Box(_MARGIN, _TITLE_TOP, width, _TITLE_HEIGHT)
            self._text("title", title, lambda t: self._add_text(slide, box, t, "title", anchor=MSO_ANCHOR.MIDDLE))
            # The accent rule sits under the title wherever it's aligned.
            rule_top, rule_width = _TITLE_TOP + _TITLE_HEIGHT, Inches(0.8)
            shift = {"center": (width - rule_width) // 2, "right": width - rule_width}
            self._add_rule(slide, _MARGIN + shift.get(self.theme.style("title").align, 0), rule_top, rule_width)
            top = rule_top + Inches(0.3)
        return _Box(_MARGIN, top, self._width - 2 * _MARGIN, self._height - _MARGIN - top)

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

    def _add_picture(self, slide, image: ImageLike, box: _Box):
        """Insert ``image`` scaled to fit ``box`` and centered in it."""
        stream, (px_w, px_h) = render_image(image, dpi=self.dpi, close_figures=self.close_figures)
        scale = min(box.width / px_w, box.height / px_h)
        width, height = int(px_w * scale), int(px_h * scale)
        return slide.shapes.add_picture(
            stream,
            box.left + (box.width - width) // 2,
            box.top + (box.height - height) // 2,
            width,
            height,
        )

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
                  size=None, align=None, anchor):
        """Body text: with ``template_text``, in the "body" style and while
        the layout's content placeholder is still empty, into that
        placeholder, moved to ``box``; otherwise a text box (see
        :meth:`_add_text`). Returns the shape and, for the placeholder, how
        to rewrite it (see :meth:`_fill_placeholder`)."""
        ph = None
        if self.template_text and self._templated and style == "body":
            ph = self._content_placeholder(slide)
        if ph is None or ph.placeholder_format.type == PP_PLACEHOLDER.PICTURE or ph.text_frame.text:
            return self._add_text(slide, box, text, style, size=size, align=align, anchor=anchor), None
        if (ph.left, ph.top, ph.width, ph.height) != (box.left, box.top, box.width, box.height):
            ph.left, ph.top, ph.width, ph.height = box.left, box.top, box.width, box.height
        return ph, self._fill_placeholder(ph, text, bullets=True, size=size, align=_ALIGNS.get(align))

    def _fill_placeholder(self, ph, text: TextLike, **options):
        """Write ``text`` into placeholder ``ph`` (see :func:`fill_placeholder`)
        and return a function that rewrites it with the same formatting."""
        keep = first_line_format(ph.text_frame)

        def refill(new_text):
            fill_placeholder(ph.text_frame, new_text, keep=keep, **options, **self._text_options)

        refill(text)
        return refill

    def _placeholder_text(self, name, ph, text: TextLike) -> None:
        """Write option ``name``'s ``text`` into placeholder ``ph``, for good:
        once removed with :meth:`Slide.set_text` it can't come back."""
        spot = _TextSpot()
        spot.shape, spot.refill = ph, self._fill_placeholder(ph, text)
        self._spots[name] = spot

    def _text(self, name, text: Optional[TextLike], make) -> None:
        """Write option ``name``'s ``text`` (if any) with ``make``, which
        takes text and returns the new shape (or a ``(shape, refill)``
        pair), and remember how so :meth:`Slide.set_text` can change it."""
        spot = _TextSpot(make)
        if text:
            spot.write(text)
        self._spots[name] = spot

    def _add_caption(self, slide, box: _Box, caption: TextLike):
        return self._add_text(slide, box, caption, "caption", anchor=MSO_ANCHOR.TOP)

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
        for ph in list(slide.placeholders):
            if not (ph.has_text_frame and ph.text_frame.text.strip()):
                ph._element.getparent().remove(ph._element)
        if notes:
            slide.notes_slide.notes_text_frame.text = notes
        wrapped = Slide(self, slide, [box for box, _ in images])
        wrapped._finishers[:len(finishers)] = finishers
        wrapped._spots = self._spots
        self._spots = {}
        for i, (_, image) in enumerate(images):
            if image is not None:
                wrapped.set_image(image, i)
        self._fit_text(slide, [s.shape for s in wrapped._spots.values() if s.shape is not None], len(self._slides))
        self._slides.append(wrapped)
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
        body_pr = shape.text_frame._txBody.bodyPr
        shrink = self.overflow == "shrink"
        if shrink:
            _set_autofit(body_pr, None)  # measure the text at full size
        over = measure.overflow(shape._element)
        if over <= _FITS:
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


# The built-in slide templates, numbered from 1 in this order, and the Deck
# method that builds each.
_SLIDE_TEMPLATES = {
    "title": Deck._title_slide,
    "image": Deck._image_slide,
    "two_images": Deck._two_images_slide,
    "image_text": Deck._image_text_slide,
    "text": Deck._text_slide,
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
    attrs = {"fontScale": str(round(font_scale * 100000))}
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


def _placeholder(slide, types):
    """The first placeholder on ``slide`` whose type is in ``types``."""
    for ph in slide.placeholders:
        if ph.placeholder_format.type in types:
            return ph
    return None


def _placeholder_key(layout, ph):
    fmt = ph.placeholder_format
    return layout.part.partname, fmt.type, fmt.idx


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
