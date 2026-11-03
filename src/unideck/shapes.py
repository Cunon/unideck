"""The text boxes and pictures on a slide, as objects whose attributes read
and change their formatting: ``slide.text_boxes["text"].font_size = 20``."""

from __future__ import annotations

import inspect
import math
from typing import Optional

from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from .theme import TextStyle

# Border line styles, by the names of PowerPoint's Dash type menu.
LINESTYLES = {
    "solid": MSO_LINE_DASH_STYLE.SOLID,
    "dot": MSO_LINE_DASH_STYLE.ROUND_DOT,
    "square_dot": MSO_LINE_DASH_STYLE.SQUARE_DOT,
    "dash": MSO_LINE_DASH_STYLE.DASH,
    "dash_dot": MSO_LINE_DASH_STYLE.DASH_DOT,
    "long_dash": MSO_LINE_DASH_STYLE.LONG_DASH,
    "long_dash_dot": MSO_LINE_DASH_STYLE.LONG_DASH_DOT,
    "long_dash_dot_dot": MSO_LINE_DASH_STYLE.DASH_DOT_DOT,
}
_LINESTYLE_NAMES = {style.xml_value: name for name, style in LINESTYLES.items()}
_ALIGNS = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
_ANCHORS = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}
_DEFAULT_BORDER = 1.0  # points, for a border given a color or style but no width
_LINE_FILLS = {qn(f"a:{t}") for t in ("solidFill", "gradFill", "pattFill")}
_INSETS = {"left": "lIns", "top": "tIns", "right": "rIns", "bottom": "bIns"}
FITS = ("contain", "cover", "stretch")


class _Format:
    """One formatting attribute of a shape view. Reading it reads the shape
    (None where it's unset, inherited or mixed); setting it changes the shape
    and is remembered, so it carries over to text or a picture that later
    replaces the shape's."""

    def __init__(self, check, read, write, *, refit: bool = False, listed: bool = True, doc: str = "") -> None:
        self.check, self.read, self.write, self.refit = check, read, write, refit
        self.listed = listed  # whether it's in ``formatting``; position and size aren't
        self.__doc__ = inspect.cleandoc(doc)  # shown by help() and editors, as a property's would be

    def __set_name__(self, owner, name: str) -> None:
        self.name = name

    def __get__(self, view, owner=None):
        if view is None:
            return self
        shape = view.shape
        return None if shape is None else self.read(shape)

    def __set__(self, view, value) -> None:
        value = self.check(f"{type(view).__name__} {self.name}", value)
        shape = view.shape
        if shape is not None:
            self.write(view, shape, value)  # first: a value it can't take isn't kept
        formats = view._formats
        formats.pop(self.name, None)  # kept in the order last set, to replay that way
        formats[self.name] = value
        if shape is not None and self.refit:
            view._refit()


class _NothingToChange(ValueError):
    """A value set on a shape that has nothing it applies to, such as a fill's
    transparency on a box with no fill. Raised when it's set; when it's set
    again on a new shape, it's skipped."""


# ------------------------------------------------------------------ checks


def _check_style(field: str):
    """A check for one :class:`TextStyle` field, which validates and
    normalizes it as TextStyle does."""
    def check(what, value):
        try:
            return getattr(TextStyle(**{field: value}), field)
        except ValueError as exc:  # "TextStyle color must be ..." -> "TextBoxShape font_color must be ..."
            raise ValueError(str(exc).replace(f"TextStyle {field}", what, 1)) from None
    return check


def _check_choice(choices):
    def check(what, value):
        if value is not None and value not in choices:
            raise ValueError(f"{what} must be one of {tuple(choices)} or None, not {value!r}")
        return value
    return check


def _is_number(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _check_width(what, value):
    if value is not None and not (_is_number(value) and value > 0):
        raise ValueError(f"{what} must be a positive number of points or None, not {value!r}")
    return value


def _check_length(unit: str):
    def check(what, value):
        if value is not None and not (_is_number(value) and value >= 0):
            raise ValueError(f"{what} must be a number of {unit}, 0 or more, or None, not {value!r}")
        return value
    return check


def _check_position(what, value):
    if not (_is_number(value) and math.isfinite(value)):
        raise ValueError(f"{what} must be a number of inches, not {value!r}")
    return value


def _check_size(what, value):
    if not (_is_number(value) and math.isfinite(value) and value > 0):
        raise ValueError(f"{what} must be a positive number of inches, not {value!r}")
    return value


def _check_transparency(what, value):
    if value is not None and not (_is_number(value) and 0 <= value <= 1):
        raise ValueError(f"{what} must be a fraction from 0 (opaque) to 1 (invisible), or None, not {value!r}")
    return value


def _fraction(value: float) -> float:
    value = round(value, 4)
    return int(value) if value == int(value) else value


def _check_multiple(what, value):
    if value is not None and not (_is_number(value) and value > 0):
        raise ValueError(f"{what} must be a positive multiple of single spacing (1.2, say) or None, not {value!r}")
    return None if value is None else float(value)


# ------------------------------------------------------------------- text


def _runs(shape):
    return [run for p in shape.text_frame.paragraphs for run in p.runs]


def _same(values):
    """The one value all of ``values`` share, or None."""
    values = list(values)
    return values[0] if values and all(v == values[0] for v in values) else None


def _points(length) -> Optional[float]:
    if length is None:
        return None
    pt = round(Emu(length).pt, 2)
    return int(pt) if pt == int(pt) else pt


def _run_format(read, write, check, **options) -> _Format:
    """An attribute set on every run of a text box."""
    return _Format(check, lambda shape: _same(read(run) for run in _runs(shape)),
                   lambda view, shape, value: [write(run, value) for run in _runs(shape)], **options)


def _read_font(run) -> Optional[str]:
    return run.font.name


def _write_font(run, value) -> None:
    run.font.name = value


def _read_flag(name: str):
    def read(run):
        value = getattr(run.font, name)
        return value if value is None or isinstance(value, bool) else True  # e.g. a double underline
    return read


def _flag(name: str, **options) -> _Format:
    return _run_format(_read_flag(name), lambda run, value: setattr(run.font, name, value),
                       _check_style(name), **options)


def _read_size(run) -> Optional[float]:
    return _points(run.font.size)


def _write_size(run, value) -> None:
    run.font.size = None if value is None else Pt(value)


def _srgb(parent) -> Optional[str]:
    """The hex color of ``parent``'s own solid fill, or None.
    (python-pptx's ``font.color`` and ``line.fill`` would add elements
    just to be read.)"""
    color = parent.find(f"{qn('a:solidFill')}/{qn('a:srgbClr')}") if parent is not None else None
    return color.get("val").upper() if color is not None else None


def _read_run_color(run) -> Optional[str]:
    return _srgb(run._r.rPr)


def _write_run_color(run, value) -> None:
    if value is not None:
        run.font.color.rgb = RGBColor.from_string(value)
        return
    rPr = run._r.get_or_add_rPr()
    for fill in rPr.findall(qn("a:solidFill")):
        rPr.remove(fill)


def _check_color(what, value):
    return None if value is None else _check_style("color")(what, value)


def _read_align(shape) -> Optional[str]:
    # From the XML, as python-pptx's alignment adds a pPr just to be read.
    names = {"l": "left", "ctr": "center", "r": "right"}
    return _same(names.get(p._p.pPr.get("algn")) if p._p.pPr is not None else None
                 for p in shape.text_frame.paragraphs)


def _write_align(view, shape, value) -> None:
    for p in shape.text_frame.paragraphs:
        p.alignment = _ALIGNS.get(value)


def _read_anchor(shape) -> Optional[str]:
    return {v: k for k, v in _ANCHORS.items()}.get(shape.text_frame.vertical_anchor)


def _write_anchor(view, shape, value) -> None:
    shape.text_frame.vertical_anchor = _ANCHORS.get(value)


def _margin(*sides: str, doc: str) -> _Format:
    """The inset between a text box's edges and its text, on ``sides``, in inches."""
    def read(shape):
        body = shape.text_frame._txBody.bodyPr
        return _same(_inches(body.get(_INSETS[side])) for side in sides)

    def write(view, shape, value):
        body = shape.text_frame._txBody.bodyPr
        for side in sides:
            if value is None:
                body.attrib.pop(_INSETS[side], None)
            else:
                body.set(_INSETS[side], str(int(Inches(value))))

    return _Format(_check_length("inches"), read, write, refit=True, doc=doc)


def _inches(emu) -> Optional[float]:
    if emu is None:
        return None
    inches = round(Emu(int(emu)).inches, 3)
    return int(inches) if inches == int(inches) else inches


def _geometry(side: str, doc: str) -> _Format:
    """A text box's ``side`` ("left", "top", "width" or "height"), in inches."""
    def read(shape):
        return _inches(getattr(shape, side))

    def write(view, shape, value):
        setattr(shape, side, int(Inches(value)))

    check = _check_size if side in ("width", "height") else _check_position
    return _Format(check, read, write, refit=side in ("width", "height"), listed=False, doc=doc)


def _paragraph_format(read, write, check, doc: str) -> _Format:
    """An attribute set on every paragraph of a text box."""
    return _Format(check, lambda shape: _same(read(p) for p in shape.text_frame.paragraphs),
                   lambda view, shape, value: [write(p, value) for p in shape.text_frame.paragraphs],
                   refit=True, doc=doc)


def _read_line_spacing(p) -> Optional[float]:
    spacing = p.line_spacing
    return spacing if isinstance(spacing, float) else None  # a Length is spacing in points


def _write_line_spacing(p, value) -> None:
    p.line_spacing = value


def _space(side: str):
    def read(p):
        return _points(getattr(p, f"space_{side}"))

    def write(p, value):
        setattr(p, f"space_{side}", None if value is None else Pt(value))

    return read, write


def _read_fill(shape) -> Optional[str]:
    return _srgb(shape._element.spPr)


def _write_fill(view, shape, value) -> None:
    if value is None:
        shape.fill.background()
        view._formats.pop("fill_transparency", None)  # nothing left to see through
        return
    transparency = _read_fill_transparency(shape)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(value)  # a new color element, without the alpha
    if transparency:
        _set_alpha(_fill_color(shape), transparency)


def _fill_color(shape):
    """The color element of the shape's own solid fill, or None."""
    fill = shape._element.spPr.find(qn("a:solidFill"))
    return fill[0] if fill is not None and len(fill) else None


def _read_fill_transparency(shape) -> Optional[float]:
    color = _fill_color(shape)
    if color is None:
        return None
    alpha = color.find(qn("a:alpha"))
    return 0 if alpha is None else _fraction(1 - int(alpha.get("val", "100000")) / 100000)


def _write_fill_transparency(view, shape, value) -> None:
    color = _fill_color(shape)
    if color is None:
        if value:
            raise _NothingToChange("TextBoxShape fill_transparency makes the box's fill see-through, and it has "
                                   "no fill of its own; set fill_color first")
        return
    _set_alpha(color, value)


def _set_alpha(color, transparency) -> None:
    """Make ``color`` (an a:srgbClr, a:schemeClr, ...) ``transparency`` see-through."""
    for alpha in color.findall(qn("a:alpha")):
        color.remove(alpha)
    if transparency:
        color.append(color.makeelement(qn("a:alpha"), {"val": str(round((1 - transparency) * 100000))}))


# ----------------------------------------------------------------- borders


def _ln(shape):
    return shape._element.spPr.find(qn("a:ln"))


def _has_border(shape) -> bool:
    """Whether the shape's outline shows: by its own line fill, or else its style's."""
    ln = _ln(shape)
    if ln is not None:
        if ln.find(qn("a:noFill")) is not None:
            return False
        if any(child.tag in _LINE_FILLS for child in ln):
            return True
    ref = shape._element.find(f"{qn('p:style')}/{qn('a:lnRef')}")
    return ref is not None and ref.get("idx", "0") != "0"


def _show_border(view, shape) -> None:
    """Give a shape without a border one: solid, 1 pt, in the theme's text
    color. A width or style it already has is kept."""
    if _has_border(shape):
        return
    ln = _ln(shape)
    if ln is None or ln.get("w") is None:
        shape.line.width = Pt(_DEFAULT_BORDER)
    shape.line.color.rgb = RGBColor.from_string(view._slide._deck.theme.text_color)


def _read_border_color(shape) -> Optional[str]:
    return _srgb(_ln(shape)) if _has_border(shape) else None


def _write_border_color(view, shape, value) -> None:
    if value is None:
        shape.line.fill.background()
        return
    _show_border(view, shape)
    shape.line.color.rgb = RGBColor.from_string(value)


def _read_border_width(shape) -> Optional[float]:
    ln = _ln(shape)
    if not _has_border(shape) or ln is None or ln.get("w") is None:
        return None
    return _points(int(ln.get("w")))


def _write_border_width(view, shape, value) -> None:
    if value is None:
        shape.line.fill.background()
        return
    shape.line.width = Pt(value)
    _show_border(view, shape)


def _read_border_linestyle(shape) -> Optional[str]:
    if not _has_border(shape):
        return None
    ln = _ln(shape)
    dash = ln.find(qn("a:prstDash")) if ln is not None else None
    if dash is None:
        return "solid"
    return _LINESTYLE_NAMES.get(dash.get("val"), dash.get("val"))


def _write_border_linestyle(view, shape, value) -> None:
    if value is None:
        shape.line.fill.background()
        return
    _show_border(view, shape)
    shape.line.dash_style = LINESTYLES[value]


# ---------------------------------------------------------------- pictures


NO_CROP = (0.0, 0.0, 0.0, 0.0)
_CROP_SIDES = ("left", "top", "right", "bottom")


def place_picture(picture, box, fit: str, size=None, crop=NO_CROP) -> None:
    """Fit ``picture`` to ``box`` (anything with ``left``, ``top``, ``width``
    and ``height`` in EMU) as ``fit`` says: "contain" scales it to fit
    inside, centered; "cover" scales it to fill the box and crops what's
    over, evenly from both sides; "stretch" fills the box, distorted.
    ``crop`` is the ``(left, top, right, bottom)`` fractions of the image
    to cut off first, so it's the rest that's fitted. ``size`` is the
    image's size in pixels, read from the picture if None."""
    px_w, px_h = size or picture.image.size
    crop_l, crop_t, crop_r, crop_b = crop
    keep_x, keep_y = 1 - crop_l - crop_r, 1 - crop_t - crop_b  # the share of the image left
    shown_w, shown_h = px_w * keep_x, px_h * keep_y
    left, top, width, height = box.left, box.top, box.width, box.height
    if fit == "contain":
        scale = min(box.width / shown_w, box.height / shown_h)
        width, height = int(shown_w * scale), int(shown_h * scale)
        left, top = box.left + (box.width - width) // 2, box.top + (box.height - height) // 2
    elif fit == "cover":
        # Cut what's over evenly from both sides of what the crop left.
        scale = max(box.width / shown_w, box.height / shown_h)
        over_x = (1 - box.width / (shown_w * scale)) / 2 * keep_x
        over_y = (1 - box.height / (shown_h * scale)) / 2 * keep_y
        crop_l, crop_r, crop_t, crop_b = crop_l + over_x, crop_r + over_x, crop_t + over_y, crop_b + over_y
    picture.left, picture.top, picture.width, picture.height = int(left), int(top), int(width), int(height)
    _set_crop(picture, (crop_l, crop_t, crop_r, crop_b))


def _set_crop(picture, crop) -> None:
    """Crop ``picture`` to ``(left, top, right, bottom)`` fractions of its
    image, leaving no crop element where there's no crop."""
    blip_fill = picture._element.blipFill
    old = blip_fill.find(qn("a:srcRect"))
    if old is not None:
        blip_fill.remove(old)
    if any(c > 1e-6 for c in crop):
        for side, value in zip(_CROP_SIDES, crop):
            setattr(picture, f"crop_{side}", value)


def _read_crop(picture):
    return tuple(getattr(picture, f"crop_{side}") for side in _CROP_SIDES)


def _crop_in_place(picture, crop) -> None:
    """Crop ``picture`` to ``crop`` as PowerPoint's Crop tool does: its
    edges move in or out by what's cut or uncovered, at the same scale."""
    old = _read_crop(picture)
    for start, size, a, b in (("left", "width", 0, 2), ("top", "height", 1, 3)):
        whole = getattr(picture, size) / (1 - old[a] - old[b])  # the uncropped image, in EMU
        setattr(picture, start, int(getattr(picture, start) + whole * (crop[a] - old[a])))
        setattr(picture, size, int(whole * (1 - crop[a] - crop[b])))
    _set_crop(picture, crop)


def _blip(shape):
    """A picture's ``a:blip``, or None for a shape holding no picture."""
    blip_fill = getattr(shape._element, "blipFill", None)
    return blip_fill.find(qn("a:blip")) if blip_fill is not None else None


def _read_transparency(shape) -> Optional[float]:
    blip = _blip(shape)
    if blip is None:
        return None
    amount = blip.find(qn("a:alphaModFix"))
    return 0 if amount is None else _fraction(1 - int(amount.get("amt", "100000")) / 100000)


def _write_transparency(view, shape, value) -> None:
    blip = _blip(shape)
    if blip is None:
        raise _NothingToChange(f"Image {view.name!r} is an empty picture placeholder, with no picture to make "
                               "see-through")
    for amount in blip.findall(qn("a:alphaModFix")):
        blip.remove(amount)
    if value:  # the blip's effects come before its extLst
        blip.insert(0, blip.makeelement(qn("a:alphaModFix"), {"amt": str(round((1 - value) * 100000))}))


def _cnvpr(shape):
    """A shape's ``p:cNvPr``: its id, name and alt text."""
    return shape._element.find(f"./*/{qn('p:cNvPr')}")


def set_alt_text(shape, text: Optional[str]) -> None:
    """Describe ``shape`` for screen readers, or with None remove its description."""
    if text:
        _cnvpr(shape).set("descr", text)
    else:
        _cnvpr(shape).attrib.pop("descr", None)


class _SlotBox:
    """An image slot's left, top, width or height, in inches. Setting it
    moves or resizes the slot and fits its picture again; on a slide
    unideck didn't make, it moves or resizes the picture itself."""

    def __init__(self, doc: str) -> None:
        self.__doc__ = inspect.cleandoc(doc)

    def __set_name__(self, owner, name: str) -> None:
        self.name = name

    def __get__(self, view, owner=None):
        if view is None:
            return self
        box = view._box()
        return None if box is None else _inches(getattr(box, self.name))

    def __set__(self, view, value) -> None:
        check = _check_size if self.name in ("width", "height") else _check_position
        value = check(f"ImageShape {self.name}", value)
        if view._fixed is not None:
            setattr(view._fixed, self.name, int(Inches(value)))
            return
        setattr(view._slide._boxes[view._key], self.name, int(Inches(value)))
        view._place()


class _Crop:
    """How much of one side of an image slot's picture is cut off, as a
    fraction of the image."""

    def __init__(self, doc: str) -> None:
        self.__doc__ = inspect.cleandoc(doc)

    def __set_name__(self, owner, name: str) -> None:
        self.name = name
        self.index = _CROP_SIDES.index(name[len("crop_"):])

    def __get__(self, view, owner=None):
        if view is None:
            return self
        crop = view._crop()
        return None if crop is None else round(crop[self.index], 4)

    def __set__(self, view, value) -> None:
        value = 0.0 if value is None else value
        if not (_is_number(value) and 0 <= value < 1):
            raise ValueError(f"ImageShape {self.name} must be a fraction of the image, 0 or more and less "
                             f"than 1, or None, not {value!r}")
        crop = view._crop()
        if crop is None:
            raise ValueError(f"Image {view.name!r} is an empty picture placeholder, with no picture to crop")
        crop = list(crop)
        crop[self.index] = float(value)
        opposite = crop[(self.index + 2) % 4]
        if crop[self.index] + opposite >= 1:
            raise ValueError(f"ImageShape {self.name} = {value!r} with {opposite!r} cut off the other side "
                             "would leave nothing of the picture")
        view._set_crop(tuple(crop))


# ------------------------------------------------------------------- views


class _ShapeView:
    """The base of :class:`TextBoxShape` and :class:`ImageShape`: the
    border they share, and how what's set on them is read, kept and set
    again on a shape that replaces theirs."""

    border_color = _Format(_check_color, _read_border_color, _write_border_color, doc="""
        The border's color, as a hex string like ``"DC2626"`` (a leading
        ``#`` is fine; it's read back in capitals). None reads as no border,
        or one in a theme color; setting None takes the border away. A
        border made by setting only the color is solid and 1 pt wide.""")
    border_width = _Format(_check_width, _read_border_width, _write_border_width, doc="""
        The border's width in points, a positive number. None reads as no
        border, or one of the default width; setting None takes the border
        away. A border made by setting only the width is solid, in the
        theme's text color.""")
    border_linestyle = _Format(_check_choice(LINESTYLES), _read_border_linestyle, _write_border_linestyle, doc="""
        The border's dash style, by the names of PowerPoint's Dash type
        menu: "solid", "dot", "square_dot", "dash", "dash_dot",
        "long_dash", "long_dash_dot" or "long_dash_dot_dot". None reads as
        no border; setting None takes the border away. A border made by
        setting only the style is 1 pt wide, in the theme's text color.""")

    def __init__(self, slide, key, shape=None) -> None:
        self._slide = slide
        self._key = key
        # The shape, on a slide unideck didn't make: nothing replaces it, so
        # what's set needn't be kept for another.
        self._fixed = shape
        self._fixed_formats: dict = {}

    @property
    def shape(self):
        """The python-pptx shape, or None while there's nothing here (a text
        option with no text, an empty image slot). Use it for anything the
        attributes don't cover."""
        return self._fixed if self._fixed is not None else self._made_shape()

    @property
    def _formats(self) -> dict:
        return self._fixed_formats if self._fixed is not None else self._made_formats()

    @property
    def formatting(self) -> dict:
        """Every formatting attribute and its value, as ``{name: value}``;
        all None while there's no shape."""
        names = dict.fromkeys(n for klass in type(self).__mro__ for n, v in vars(klass).items()
                              if isinstance(v, _Format) and v.listed)
        return {name: getattr(self, name) for name in names}

    def _reapply(self) -> None:
        """Set what was set through this view on its shape, which is new, in
        the order it was set, but with ``_replay_first`` first (a fill's
        color before its transparency)."""
        shape = self.shape
        if shape is None:
            return
        formats = sorted(self._formats.items(), key=lambda item: item[0] not in self._replay_first)
        for name, value in formats:
            try:
                getattr(type(self), name).write(self, shape, value)
            except _NothingToChange:
                pass  # e.g. a fill's transparency, with no fill to apply it to

    _replay_first: tuple = ()
    def _refit(self) -> None:
        pass

    def __repr__(self) -> str:
        if self.shape is None:
            return f"{type(self).__name__}({self.name!r}, empty)"
        formatting = self.formatting
        implied = {n for key, names in self._implied.items() if formatting.get(key) is not None for n in names}
        values = [f"{n}={v!r}" for n, v in formatting.items()
                  if v is not None and self._defaults.get(n) != v and n not in implied]
        return f"{type(self).__name__}({', '.join([repr(self.name), *values])})"

    _defaults: dict = {}  # values repr leaves out
    _implied: dict = {}  # attributes repr leaves out while another one, which sets them all, is set


def found_shapes(slide):
    """A slide's text boxes and images as views, by option name and in
    reading order, for a slide unideck didn't make (see
    :func:`slide_copy.options`)."""
    from .slide_copy import options

    found = options(slide.pptx)
    text = {name: TextBoxShape(slide, name, shape) for name, role, shape in found if role == "text"}
    pictures = [(name, shape) for name, role, shape in found if role == "image"]
    images = {name: ImageShape(slide, i, shape, name=name) for i, (name, shape) in enumerate(pictures)}
    return text, images


class TextBoxShape(_ShapeView):
    """A text box on a slide (its title, text, a caption, ...), whose
    attributes read and change its formatting, position and size.

    Get one from :attr:`Slide.text_boxes`, by the slide template's option
    name: ``slide.text_boxes["text"]``. Reading an attribute reads the text
    box on the slide; setting one changes it there at once.

    Attributes
    ----------
    font : str or None
        The typeface, e.g. "Arial".
    font_size : float or None
        The text size in points.
    font_color : str or None
        The text color, a hex string like "DC2626".
    bold, italic, underline : bool or None
        Whether the text is bold, italic, underlined.
    align : str or None
        The horizontal alignment: "left", "center" or "right".
    anchor : str or None
        Where the text sits in the box, top to bottom: "top", "middle" or
        "bottom".
    line_spacing : float or None
        The space from one line to the next, as a multiple of single
        spacing: 1.0 is single, 1.5 one and a half.
    space_before, space_after : float or None
        The space before and after each paragraph, in points.
    margin : float or None
        The space between the box's edges and its text, in inches, on all
        four sides.
    margin_left, margin_top, margin_right, margin_bottom : float or None
        The same, on one side.
    fill_color : str or None
        The box's background, a hex string; None when it has none.
    fill_transparency : float or None
        How see-through the fill is, from 0 (opaque) to 1 (invisible).
    border_color : str or None
        The border's color, a hex string.
    border_width : float or None
        The border's width in points.
    border_linestyle : str or None
        The border's dash style: "solid", "dot", "square_dot", "dash",
        "dash_dot", "long_dash", "long_dash_dot" or "long_dash_dot_dot".
    left, top : float or None
        Where the box is: its distance from the slide's left and top edges,
        in inches.
    width, height : float or None
        The box's size, in inches.
    name : str
        The text option, e.g. "title" or "text"; "captions[0]" and
        "captions[1]" for the captions of a "two_images" slide. Read only.
    text : str or None
        The text, as plain text, or None while there's none. Read only;
        change it with :meth:`Slide.set_text`.
    shape : python-pptx shape or None
        The shape holding the text, or None while there's no text. Read only.
    formatting : dict
        Every formatting attribute above and its value; not the position
        and size. Read only.

    Notes
    -----
    The font attributes (``font`` to ``underline``) apply to all of the
    box's text, Spans and sub-bullets included, so ``font_size = 20``
    makes sub-bullets 20 pt too and ``font_color`` overrides a Span's
    color. Reading one gives None where the text doesn't set it itself
    (it's inherited, from the template, say) or where parts of the text
    differ, such as a bold word in a line that isn't.

    The spacing attributes apply to every paragraph. Space before the
    first paragraph of a box doesn't show, in PowerPoint or in previews.
    Margins left unset are PowerPoint's: 0.1 in on the left and right and
    0.05 in at the top and bottom.

    None takes things away: ``fill_color = None`` leaves the box with no
    fill, and None for any border attribute leaves it with no border.
    ``fill_transparency`` needs a fill to see through: set ``fill_color``
    first (or give the box one in PowerPoint). Set on a text option with no
    text yet, it waits for the text, and applies if the box has a fill
    by then.
    Setting None for a font, spacing or margin attribute, ``align`` or
    ``anchor`` clears it, so the text inherits it again (margins go back
    to PowerPoint's). A border given only a color or a style is 1 pt wide,
    and one given only a width or a style is in the theme's text color. A
    bad value raises ValueError and changes nothing.

    ``left``, ``top``, ``width`` and ``height`` move and resize the box; the
    text wraps to the new width. They take numbers only, as a box can't
    go back to where its template put it. None reads where the box has
    no size of its own (a placeholder whose layout gives it none).

    After changing ``font``, ``font_size``, ``bold``, ``italic``, a
    spacing, a margin, ``width`` or ``height``, the text is checked again
    for being too tall for its box, as ``Deck(overflow=...)`` says: a
    warning, or shrinking.

    What you set is kept. :meth:`Slide.set_text` writes new text in the
    same formatting, in the same place, and an option with no text yet
    (``shape`` is None) takes it when :meth:`Slide.set_text` adds text.

    On a slide unideck didn't make, one kept by
    :meth:`Deck.from_presentation`, the text boxes are the shapes holding
    text and the text placeholders, named as
    :meth:`SlideTemplate.from_slide` names them: "title", "subtitle", then
    "text", "text_2", ... top to bottom, then left to right.

    Examples
    --------
    ``tb = slide.text_boxes["text"]``
    ``tb.font, tb.font_size = "Arial", 20``
    ``tb.border_linestyle, tb.border_color = "dash", "DC2626"``
    ``tb.fill_color, tb.fill_transparency = "1E3A8A", 0.8   # a light tint``
    ``tb.fill_color = None``
    ``tb.margin, tb.line_spacing, tb.space_after = 0.2, 1.15, 6``
    ``tb.top, tb.height = 1.5, 4   # inches``
    ``slide.text_boxes["captions", 1].italic = True``
    """

    font = _run_format(_read_font, _write_font, _check_style("font"), refit=True, doc="""
        The typeface of all of the text, e.g. "Arial". None reads as
        inherited or mixed; setting None clears it, so the text inherits
        the template's.""")
    font_size = _run_format(_read_size, _write_size, _check_style("size"), refit=True, doc="""
        The size of all of the text in points, sub-bullets included. None
        reads as inherited or mixed (sub-bullets are a little smaller than
        top-level text); setting None clears it.""")
    font_color = _run_format(_read_run_color, _write_run_color, _check_color, doc="""
        The color of all of the text, as a hex string like "DC2626". None
        reads as inherited, mixed or a theme color; setting None clears it.""")
    bold = _flag("bold", refit=True, doc="""
        Whether all of the text is bold. None reads as inherited or mixed;
        setting None clears it.""")
    italic = _flag("italic", refit=True, doc="""
        Whether all of the text is italic. None reads as inherited or
        mixed; setting None clears it.""")
    underline = _flag("underline", doc="""
        Whether all of the text is underlined (any underline style reads as
        True). None reads as inherited or mixed; setting None clears it.""")
    align = _Format(_check_choice(_ALIGNS), _read_align, _write_align, doc="""
        The horizontal alignment of every paragraph: "left", "center" or
        "right". None reads as inherited or mixed; setting None clears it.""")
    anchor = _Format(_check_choice(_ANCHORS), _read_anchor, _write_anchor, doc="""
        Where the text sits in the box, top to bottom: "top", "middle" or
        "bottom". None reads as inherited; setting None clears it.""")
    line_spacing = _paragraph_format(_read_line_spacing, _write_line_spacing, _check_multiple, doc="""
        The space from one line to the next in every paragraph, as a
        multiple of single spacing: 1.0 is single, 1.5 one and a half.
        None reads as inherited, mixed or spacing in points; setting None
        clears it.""")
    space_before = _paragraph_format(*_space("before"), _check_length("points"), doc="""
        The space before every paragraph, in points (not shown before the
        first). None reads as inherited or mixed, which unideck's own text
        boxes are, having no space before their first paragraph; setting
        None clears it.""")
    space_after = _paragraph_format(*_space("after"), _check_length("points"), doc="""
        The space after every paragraph, in points. None reads as
        inherited or mixed; setting None clears it.""")
    margin = _margin("left", "top", "right", "bottom", doc="""
        The space between the box's edges and its text on all four sides,
        in inches. None reads as unset (PowerPoint's 0.1 in on the left and
        right, 0.05 in at the top and bottom) or as sides that differ;
        setting None goes back to PowerPoint's.""")
    margin_left = _margin("left", doc="""
        The space between the box's left edge and its text, in inches.
        None reads as unset (0.1 in); setting None goes back to that.""")
    margin_top = _margin("top", doc="""
        The space between the box's top edge and its text, in inches.
        None reads as unset (0.05 in); setting None goes back to that.""")
    margin_right = _margin("right", doc="""
        The space between the box's right edge and its text, in inches.
        None reads as unset (0.1 in); setting None goes back to that.""")
    margin_bottom = _margin("bottom", doc="""
        The space between the box's bottom edge and its text, in inches.
        None reads as unset (0.05 in); setting None goes back to that.""")
    fill_color = _Format(_check_color, _read_fill, _write_fill, doc="""
        The box's background color, as a hex string like "FEF3C7". None
        reads as no fill, or a theme color or gradient; setting None takes
        the fill away, and its transparency with it. A new color keeps the
        fill's transparency.""")
    fill_transparency = _Format(_check_transparency, _read_fill_transparency, _write_fill_transparency, doc="""
        How see-through the box's fill is, from 0 (opaque) to 1 (invisible):
        0.5 lets half of what's behind show through. None reads as no fill
        of its own; setting None or 0 makes it opaque. Needs a fill: setting
        it on a box with none raises ValueError, so set ``fill_color``
        first. The text stays opaque.""")
    left = _geometry("left", doc="""
        How far the box is from the slide's left edge, in inches. Setting
        it moves the box. Not in ``formatting``.""")
    top = _geometry("top", doc="""
        How far the box is from the slide's top edge, in inches. Setting it
        moves the box. Not in ``formatting``.""")
    width = _geometry("width", doc="""
        The box's width in inches, a positive number. The text wraps to it,
        and is checked again for overflow. Not in ``formatting``.""")
    height = _geometry("height", doc="""
        The box's height in inches, a positive number. The text is checked
        again for overflow. Not in ``formatting``.""")

    _implied = {"margin": ("margin_left", "margin_top", "margin_right", "margin_bottom")}
    _defaults = {"fill_transparency": 0}
    _replay_first = ("fill_color",)

    @property
    def name(self) -> str:
        """The text option, e.g. "title", or "captions[0]" for the first
        caption of a "two_images" slide."""
        key = self._key
        return f"{key[0]}[{key[1]}]" if isinstance(key, tuple) else key

    def _made_shape(self):
        spot = self._slide._spots.get(self._key)
        return spot.shape if spot is not None else None

    @property
    def text(self) -> Optional[str]:
        """The text, as plain text, or None while there's none. Change it
        with :meth:`Slide.set_text`."""
        shape = self.shape
        return shape.text_frame.text if shape is not None else None

    def _made_formats(self) -> dict:
        return self._slide._text_formats.setdefault(self._key, {})

    def _refit(self) -> None:
        self._slide._deck._fit_text(self._slide.pptx, [self.shape], self._slide._index)


class ImageShape(_ShapeView):
    """An image slot on a slide, whose attributes read and change where it
    is, how its picture is fitted and cropped, its border and its alt text.

    Get one from :attr:`Slide.images`, by the slide template's image
    option name: ``slide.images["image"]``. Reading an attribute reads
    the picture on the slide; setting one changes it there at once.

    Attributes
    ----------
    fit : str
        How the picture fills its slot: "contain" (the default) scales it
        to fit inside, centered; "cover" scales it to fill the slot,
        cropping what's over evenly from both sides; "stretch" fills the
        slot, distorting it.
    crop_left, crop_top, crop_right, crop_bottom : float
        The fraction of the image cut off each side before it's fitted,
        0 (the default) to just under 1.
    transparency : float or None
        How see-through the picture is, from 0 (opaque, the default) to 1
        (invisible).
    left, top : float
        Where the slot is: its distance from the slide's left and top
        edges, in inches.
    width, height : float
        The slot's size, in inches.
    alt_text : str or None
        The picture's description for screen readers (PowerPoint's Alt
        Text), or None for none.
    border_color : str or None
        The border's color, a hex string like "DC2626".
    border_width : float or None
        The border's width in points.
    border_linestyle : str or None
        The border's dash style: "solid", "dot", "square_dot", "dash",
        "dash_dot", "long_dash", "long_dash_dot" or "long_dash_dot_dot".
    name : str
        The slot's image option name, e.g. "image" or "left". Read only.
    slot : int
        The slot's number: the template's image options in order, from 0.
        Read only.
    shape : python-pptx picture or None
        The picture in the slot, or None while the slot is empty. Read only.
    formatting : dict
        ``fit``, the crop, ``transparency`` and the border attributes, and
        their values; not the position and size. Read only.

    Notes
    -----
    ``fit``, the crop, the position and the size belong to the slot: set
    on an empty slot, they apply to the picture that fills it, a picture
    put in the slot later with :meth:`Slide.set_image` takes them, and
    changing one moves, resizes or crops the picture already there. The
    picture is fitted to the slot's box: ``left``, ``top``, ``width`` and
    ``height`` read the slot, and ``shape.width`` the picture itself, which
    "contain" makes smaller than the slot in one direction.

    The crop is cut first, and then what's left is fitted, so cropping the
    white margin off a plot lets "contain" make the plot itself bigger.
    "cover" crops further, evenly from both sides of what's left. Cropping
    only hides part of the picture: the whole image is still in the file,
    and PowerPoint's Crop tool can move or undo it. Setting ``fit`` to
    None goes back to "contain", and a crop side to None back to 0.

    ``alt_text`` belongs to the picture: a picture put in the slot later
    gets the alt text passed to :meth:`Slide.set_image`, not this one. An
    empty slot has none, and setting one raises ValueError.

    None for any border attribute takes the border away. A border given
    only a color or a style is 1 pt wide, and one given only a width or a
    style is in the theme's text color. On a slide copied by
    :meth:`SlideTemplate.from_slide`, the picture starts with the original
    picture's outline, which these attributes read and change. A bad value
    raises ValueError and changes nothing.

    The transparency and border are kept. A picture put in the slot later
    with :meth:`Slide.set_image` gets the same, and an empty slot (``shape``
    is None) gives them to the picture that fills it.

    On a slide unideck didn't make, one kept by
    :meth:`Deck.from_presentation`, the images are its pictures and picture
    placeholders, named as :meth:`SlideTemplate.from_slide` would name
    them ("image", "image_2", ...) top to bottom, then left to right, and
    ``slot`` is a picture's place in that order. Such slides have no slots for
    :meth:`Slide.set_image`, so ``fit`` reads None and can't be set. The
    position and size are the picture's own, and changing ``width`` or
    ``height`` stretches it; set both to keep its shape. Cropping moves
    the picture's edges in, at the same scale, as PowerPoint's Crop tool
    does. The alt text and the border can be changed too.

    Examples
    --------
    ``img = slide.images["image"]``
    ``img.border_width = 1.5``
    ``img.border_linestyle = "dash"``
    ``img.border_color = None   # no border``
    ``img.fit = "cover"``
    ``img.crop_top, img.crop_bottom = 0.05, 0.1``
    ``img.transparency = 0.6   # faded``
    ``img.width = 5   # inches; the slot, and the picture fitted to it``
    ``img.alt_text = "EGT of engines A to C over the 120 s run"``
    """

    _defaults = {"fit": "contain", "crop_left": 0, "crop_top": 0, "crop_right": 0, "crop_bottom": 0,
                 "transparency": 0}

    transparency = _Format(_check_transparency, _read_transparency, _write_transparency, doc="""
        How see-through the picture is, from 0 (opaque, the default) to 1
        (invisible): 0.5 lets half of what's behind show through. Setting
        None or 0 makes it opaque. It belongs to the slot, like the border:
        a picture put in the slot later is as see-through.""")

    left = _SlotBox("""
        How far the slot is from the slide's left edge, in inches. Setting
        it moves the slot, and its picture with it. On a slide unideck
        didn't make: the picture's own position.""")
    top = _SlotBox("""
        How far the slot is from the slide's top edge, in inches. Setting
        it moves the slot, and its picture with it. On a slide unideck
        didn't make: the picture's own position.""")
    width = _SlotBox("""
        The slot's width in inches, a positive number. Setting it resizes
        the slot and fits the picture to it again, as ``fit`` says, so the
        picture isn't distorted (unless ``fit`` is "stretch"). On a slide
        unideck didn't make: the picture's own width, and changing it
        stretches the picture, so set ``height`` to match.""")
    height = _SlotBox("""
        The slot's height in inches, a positive number. Setting it resizes
        the slot and fits the picture to it again, as ``fit`` says. On a
        slide unideck didn't make: the picture's own height, and changing
        it stretches the picture, so set ``width`` to match.""")
    crop_left = _Crop("""
        The fraction of the image cut off its left side, 0 (the default) to
        just under 1. The rest is what's fitted to the slot. Setting None
        means 0. On a slide unideck didn't make, the picture's left edge
        moves in by what's cut, as with PowerPoint's Crop tool.""")
    crop_top = _Crop("""
        The fraction of the image cut off its top, 0 (the default) to just
        under 1. The rest is what's fitted to the slot. Setting None means 0.
        On a slide unideck didn't make, the picture's top edge moves down by
        what's cut.""")
    crop_right = _Crop("""
        The fraction of the image cut off its right side, 0 (the default)
        to just under 1. The rest is what's fitted to the slot. Setting None
        means 0. On a slide unideck didn't make, the picture's right edge
        moves in by what's cut.""")
    crop_bottom = _Crop("""
        The fraction of the image cut off its bottom, 0 (the default) to
        just under 1. The rest is what's fitted to the slot. Setting None
        means 0. On a slide unideck didn't make, the picture's bottom edge
        moves up by what's cut.""")

    def __init__(self, slide, slot: int, shape=None, *, name: Optional[str] = None) -> None:
        super().__init__(slide, slot, shape)
        self._name = name

    def _box(self):
        """What ``left, ``top``, ``width`` and ``height`` describe: the slot's
        box, or a picture on a slide unideck didn't make."""
        return self._fixed if self._fixed is not None else self._slide._boxes[self._key]

    def _crop(self):
        """The ``(left, top, right, bottom)`` crop: the slot's, or the picture's on a
        slide unideck didn't make (None for an empty picture placeholder)."""
        if self._fixed is None:
            return self._slide._crops[self._key]
        return _read_crop(self._fixed) if getattr(self._fixed._element, "blipFill", None) is not None else None

    def _set_crop(self, crop) -> None:
        if self._fixed is not None:
            _crop_in_place(self._fixed, crop)
            return
        self._slide._crops[self._key] = crop
        self._place()

    def _place(self) -> None:
        """Fit the slot's picture, if any, to the slot's box, fit and crop."""
        if self.shape is not None:
            key = self._key
            place_picture(self.shape, self._slide._boxes[key], self._slide._fits[key], crop=self._slide._crops[key])

    @property
    def fit(self) -> Optional[str]:
        """How the picture fills its slot: "contain" (the default), "cover"
        or "stretch". None on a slide unideck didn't make, which has no
        slots. Setting None goes back to "contain"."""
        return None if self._fixed is not None else self._slide._fits[self._key]

    @fit.setter
    def fit(self, value: Optional[str]) -> None:
        value = "contain" if value is None else value
        if value not in FITS:
            raise ValueError(f"ImageShape fit must be one of {FITS} or None, not {value!r}")
        if self._fixed is not None:
            raise ValueError("ImageShape fit needs an image slot to fit the picture to, and this slide wasn't "
                             "made by unideck, so it has none; resize the picture with width and height")
        self._slide._fits[self._key] = value
        self._place()

    @property
    def alt_text(self) -> Optional[str]:
        """The picture's description for screen readers (PowerPoint's Alt
        Text), or None for none. Setting None removes it. It isn't kept for
        another picture: pass ``alt_text=`` to :meth:`Slide.set_image`."""
        shape = self.shape
        return _cnvpr(shape).get("descr") or None if shape is not None else None

    @alt_text.setter
    def alt_text(self, value: Optional[str]) -> None:
        if value is not None and not isinstance(value, str):
            raise TypeError(f"ImageShape alt_text must be a string or None, not {type(value).__name__}")
        shape = self.shape
        if shape is None:
            raise ValueError(f"Image {self.name!r} is empty, so it has no picture to describe; "
                             "pass alt_text= to slide.set_image")
        set_alt_text(shape, value)

    @property
    def formatting(self) -> dict:
        """``fit``, the crop and the border attributes, and their values, as
        ``{name: value}``. Position and size aren't included."""
        crop = {f"crop_{side}": getattr(self, f"crop_{side}") for side in _CROP_SIDES}
        return {"fit": self.fit, **crop, **_ShapeView.formatting.fget(self)}

    @property
    def slot(self) -> int:
        """The slot's number, the template's image options counted in order
        from 0; on a slide unideck didn't make, the picture's place in
        reading order."""
        return self._key

    @property
    def name(self) -> str:
        """The slot's image option name, e.g. "image" or "left"; on a slide
        unideck didn't make, "image", "image_2", ... in reading order."""
        return self._name if self._name is not None else self._key

    def _made_shape(self):
        return self._slide._pictures[self._key]

    def _made_formats(self) -> dict:
        return self._slide._image_formats[self._key]
