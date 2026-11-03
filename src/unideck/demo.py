"""Fill a slide with labeled samples, for :meth:`Deck.render_template`: each
object the slide's template has, showing the option name that fills it."""

from __future__ import annotations

from typing import Sequence, Tuple

from PIL import Image, ImageDraw

from .draw import _font, _font_path
from .text import Span

_LONG_SIDE = 800  # pixels, of a sample image
_IMAGE_FILL, _IMAGE_LINE, _IMAGE_TEXT = "#E5E7EB", "#CBD5E1", "#4B5563"
_OUTLINE = "9CA3AF"  # around text boxes, whose extent wouldn't show otherwise


def fill_demo(slide, image_names: Sequence[str]) -> None:
    """Label every text box, table and image slot of ``slide``, an empty slide
    just made by :meth:`Deck.add_slide`. ``image_names`` are the template's
    image options, in slot order. Asking the slide what it has covers every
    kind of template, and a PowerPoint layout lacking, say, a subtitle."""
    text = {}
    for key in slide._spots:
        if isinstance(key, tuple):  # ("captions", 0): one of a list
            text.setdefault(key[0], []).append(Span(f"{key[0]}[{key[1]}]"))
        elif key == "title":
            text[key] = Span(f"title ({slide.slide_template} template)")
        else:
            text[key] = Span(str(key))
    slide.set_text(**text)  # first: a title or caption changes the room left for images
    for box in slide.text_boxes.values():
        box.border_color = _OUTLINE
        box.border_width = 0.75
        box.border_linestyle = "dash"
    for name in slide._tables:
        slide.set_table(**{name: [[name, "Column 2", "Column 3"], ["Row 1", "...", "..."], ["Row 2", "...", "..."]]})
    for slot, name in enumerate(image_names):
        box = slide._boxes[slot]
        slide.set_image(**{name: sample_image(name, (box.width, box.height))}, alt_text=f"Sample image: {name}")


def sample_image(label: str, shape: Tuple[int, int]) -> Image.Image:
    """A gray crossed box named ``label``, shaped like ``shape`` (a width and
    a height in any unit), so it fills a slot of that shape."""
    scale = _LONG_SIDE / max(shape)
    width, height = max(1, round(shape[0] * scale)), max(1, round(shape[1] * scale))
    image = Image.new("RGB", (width, height), _IMAGE_FILL)
    pen = ImageDraw.Draw(image)
    corner = (width - 1, height - 1)
    pen.rectangle(((0, 0), corner), outline=_IMAGE_LINE, width=3)
    pen.line(((0, 0), corner), fill=_IMAGE_LINE, width=3)
    pen.line(((0, height - 1), (width - 1, 0)), fill=_IMAGE_LINE, width=3)

    path = _font_path("", False, False)
    size = max(10, min(height // 6, 64))
    font = _font(path, size)
    length = font.getlength(label)
    if length > 0.85 * width:  # a long name in a narrow slot
        font = _font(path, max(8, int(size * 0.85 * width / length)))
    middle = (width / 2, height / 2)
    left, top, right, bottom = pen.textbbox(middle, label, font=font, anchor="mm")
    pen.rectangle((left - 12, top - 8, right + 12, bottom + 8), fill=_IMAGE_FILL)  # keeps the cross off the name
    pen.text(middle, label, fill=_IMAGE_TEXT, font=font, anchor="mm")
    return image
