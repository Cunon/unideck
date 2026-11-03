import base64
import io

import matplotlib

matplotlib.use("Agg")

import matplotlib.pyplot as plt
import numpy as np
import pytest
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from unideck import Deck, ImageSlot, SlideTemplate, TextBox, Theme, render_image


def _figure(aspect=(6, 4)):
    fig, ax = plt.subplots(figsize=aspect)
    ax.plot([0, 1, 2], [0, 1, 4])
    return fig


def _pictures(slide):
    return [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]


def _texts(slide):
    return [s.text_frame.text for s in slide.shapes if s.has_text_frame and s.text_frame.text]


@pytest.fixture(autouse=True)
def _close_all():
    yield
    plt.close("all")


@pytest.mark.parametrize(
    "make",
    [
        lambda tmp: _figure(),
        lambda tmp: _figure().axes[0],
        lambda tmp: plt.subplots(1, 2)[1],
        lambda tmp: Image.new("RGB", (300, 200), "red"),
        lambda tmp: np.random.rand(40, 60),
        lambda tmp: (np.random.rand(40, 60, 3) * 255).astype(np.uint8),
        lambda tmp: np.zeros((10, 10), dtype=bool),
        lambda tmp: _png_bytes(),
        lambda tmp: io.BytesIO(_png_bytes()),
        lambda tmp: _png_file(tmp),
        lambda tmp: str(_png_file(tmp)),
    ],
    ids=["figure", "axes", "axes-array", "pil", "float-array", "uint8-rgb", "bool", "bytes",
         "bytesio", "path", "str-path"],
)
def test_render_image_accepts_image_likes(make, tmp_path):
    stream, (w, h) = render_image(make(tmp_path))
    assert w > 0 and h > 0
    with Image.open(stream) as im:
        assert im.size == (w, h)


def test_render_image_reencodes_unsupported_formats():
    buf = io.BytesIO()
    Image.new("RGB", (20, 10)).save(buf, format="WEBP")
    stream, size = render_image(buf.getvalue())
    assert size == (20, 10)
    assert Image.open(stream).format == "PNG"


class _ReprPng:
    """Stands in for IPython's Image and similar: only ``_repr_png_``."""

    def __init__(self, result):
        self._result = result

    def _repr_png_(self):
        return self._result


@pytest.mark.parametrize("wrap", [
    lambda png: png,
    lambda png: base64.b64encode(png).decode(),
    lambda png: (base64.b64encode(png).decode(), {"width": 10}),
], ids=["bytes", "base64", "with-metadata"])
def test_render_image_reads_repr_png(wrap):
    buf = io.BytesIO()
    Image.new("RGB", (20, 10)).save(buf, format="PNG")
    stream, size = render_image(_ReprPng(wrap(buf.getvalue())))
    assert size == (20, 10)


def test_render_image_rejects_unknown_objects():
    with pytest.raises(TypeError):
        render_image(object())


def test_close_figures_releases_matplotlib_figures():
    fig = _figure()
    render_image(fig, close_figures=True)
    assert not plt.fignum_exists(fig.number)


def _plotly_figure(width=400, height=300):
    go = pytest.importorskip("plotly.graph_objects")
    pytest.importorskip("kaleido")
    fig = go.Figure(go.Scatter(x=[0, 1, 2], y=[0, 1, 4]))
    fig.update_layout(width=width, height=height)
    return fig


@pytest.mark.parametrize("dpi, scale", [(200, 2), (100, 1), (50, 1)], ids=["dpi200", "dpi100", "dpi50-floor"])
def test_render_image_renders_plotly_figures(dpi, scale):
    stream, size = render_image(_plotly_figure(), dpi=dpi)
    assert size == (400 * scale, 300 * scale)
    with Image.open(stream) as im:
        assert im.format == "PNG"


def test_plotly_figure_fills_a_slide(tmp_path):
    out = tmp_path / "deck.pptx"
    with Deck(out) as deck:
        deck.add_slide("image", image=_plotly_figure(), title="Plotly")
    pictures = _pictures(Presentation(out).slides[0])
    assert len(pictures) == 1
    assert pictures[0].width / pictures[0].height == pytest.approx(400 / 300, rel=0.01)


def test_all_slide_types_roundtrip(tmp_path):
    out = tmp_path / "deck.pptx"
    with Deck(out) as deck:
        deck.add_slide("title", title="Results", subtitle="Batch 1", notes="hello")
        deck.add_slide("image", image=_figure(), title="Single", takeaway="cap")
        deck.add_slide("two_images", left_image=_figure(), right_image=_figure(), title="Pair", takeaway="both")
        deck.add_slide("image_text", image=_figure(), text=["one", ["one.a"], "two"], title="Detail")
        deck.add_slide("image_text", image=_figure(), text="para 1\npara 2", text_side="left")
        deck.add_slide("text", title="Summary", text=["a", "b"])

    prs = Presentation(out)
    slides = list(prs.slides)
    assert len(slides) == 6
    assert "Results" in _texts(slides[0])
    assert slides[0].notes_slide.notes_text_frame.text == "hello"
    assert len(_pictures(slides[1])) == 1
    assert {"Single", "cap"} <= set(_texts(slides[1]))
    assert len(_pictures(slides[2])) == 2
    assert {"Pair", "both"} <= set(_texts(slides[2]))
    assert len(_pictures(slides[3])) == 1
    assert "one\none.a\ntwo" in _texts(slides[3])
    assert len(_pictures(slides[5])) == 0


def test_pictures_keep_aspect_ratio_and_stay_on_slide():
    deck = Deck()
    for slide in (
        deck.add_slide("two_images", left_image=_figure((3, 8)), right_image=_figure((10, 2)), title="t", takeaway="a"),
        deck.add_slide("image_text", image=_figure((12, 3)), text="text"),
        deck.add_slide("image_text", image=_figure((3, 9)), text="text", text_side="left"),
    ):
        for pic in _pictures(slide):
            src_w, src_h = Image.open(io.BytesIO(pic.image.blob)).size
            assert pic.width / pic.height == pytest.approx(src_w / src_h, rel=0.01)
            assert pic.left >= 0 and pic.top >= 0
            assert pic.left + pic.width <= deck.prs.slide_width
            assert pic.top + pic.height <= deck.prs.slide_height


def test_text_side_puts_text_on_requested_side():
    deck = Deck()
    for side in ("left", "right"):
        slide = deck.add_slide("image_text", image=_figure(), text="words", text_side=side)
        (pic,) = _pictures(slide)
        (box,) = [s for s in slide.shapes if s.has_text_frame and s.text_frame.text == "words"]
        assert (box.left > pic.left) == (side == "right")


def test_add_image_pairs_handles_generators_and_odd_counts():
    deck = Deck(close_figures=True)
    figs = (_figure() for _ in range(5))
    slides = deck.add_image_pairs(figs, titles=["p1", "p2", "p3"], takeaways=list("abc"))
    assert len(slides) == 3
    assert [len(_pictures(s)) for s in slides] == [2, 2, 1]
    assert {"p3", "c"} <= set(_texts(slides[2]))
    assert plt.get_fignums() == []


def test_add_image_pairs_renders_each_image_before_drawing_the_next():
    def images():
        # Like unichart: making a new plot wipes the previous one.
        prev = None
        for color in ("red", "blue"):
            if prev is not None:
                prev.paste("black", (0, 0, *prev.size))
            prev = Image.new("RGB", (30, 20), color)
            yield prev

    (slide,) = Deck().add_image_pairs(images())
    colors = [Image.open(io.BytesIO(p.image.blob)).getpixel((0, 0)) for p in _pictures(slide)]
    assert colors == [(255, 0, 0), (0, 0, 255)]


def _image_rels(slide):
    return [r for r in slide.part.rels.values() if r.reltype.endswith("/image")]


def _color(picture):
    return Image.open(io.BytesIO(picture.image.blob)).getpixel((0, 0))


def test_slides_are_listed_in_order():
    deck = Deck()
    made = [
        deck.add_slide("title", title="t"),
        deck.add_slide("image", image=_figure()),
        deck.add_slide("text", title="x", text="y"),
    ]
    made += deck.add_image_pairs([_figure()] * 3)
    assert deck.slides == made
    assert [s.slots for s in deck.slides] == [0, 1, 0, 2, 2]
    assert [s.pptx for s in deck.slides] == list(deck.prs.slides)


def test_set_image_replaces_picture_and_drops_old_image(tmp_path):
    deck = Deck(tmp_path / "d.pptx")
    slide = deck.add_slide("image", image=Image.new("RGB", (30, 20), "red"), title="t", takeaway="c")
    old = slide.pictures["image"]

    slide.set_image(image=Image.new("RGB", (10, 40), "blue"))
    new = slide.pictures["image"]
    assert _pictures(slide) == [new] and slide.pictures == {"image": new}
    assert _color(new) == (0, 0, 255)
    assert new.width / new.height == pytest.approx(10 / 40, rel=0.01)
    assert new.top == old.top or new.left == old.left  # same slot, refitted
    assert len(_image_rels(slide)) == 1

    deck.save()
    (reopened,) = Presentation(tmp_path / "d.pptx").slides
    assert [_color(p) for p in _pictures(reopened)] == [(0, 0, 255)]


def test_empty_slots_can_be_filled_later():
    deck = Deck()
    pair = deck.add_slide("two_images", title="later", takeaway="a")
    single = deck.add_slide("image_text", text="words")
    deck.add_slide("text", title="in between", text="x")
    assert _pictures(pair) == [] and pair.pictures == {"left_image": None, "right_image": None}

    pair.set_image(right_image=_figure())
    pair.set_image(left_image=_figure())
    left, right = pair.pictures.values()
    single.set_image(image=_figure())
    assert left.left < right.left
    assert len(_pictures(pair)) == 2 and len(_pictures(single)) == 1

    pair.clear_image("left_image")
    assert _pictures(pair) == [right] and pair.pictures == {"left_image": None, "right_image": right}
    pair.set_image(right_image=None)  # None empties a slot, as clear_image does
    assert pair.pictures == {"left_image": None, "right_image": None}
    pair.set_image(left_image=_figure(), right_image=_figure())
    assert len(_pictures(pair)) == 2
    with pytest.raises(TypeError, match=r"clear_image\(\) got an unknown option 'middle'"):
        pair.clear_image("middle")
    with pytest.raises(TypeError, match="unknown option 'middle'; this slide's image options are left_image, right_image"):
        pair.set_image(middle=_figure())
    with pytest.raises(ValueError, match=r"set_text\(takeaway=\.\.\.\)"):
        pair.set_image(takeaway=_figure())
    with pytest.raises(TypeError, match="image options are none"):
        deck.slides[-1].set_image(image=_figure())


def test_replacing_one_copy_of_a_shared_image_keeps_the_other(tmp_path):
    img = Image.new("RGB", (20, 20), "red")
    deck = Deck(tmp_path / "d.pptx")
    slide = deck.add_slide("two_images", left_image=img, right_image=img)
    assert len(_image_rels(slide)) == 1  # python-pptx stores the image once

    slide.set_image(left_image=Image.new("RGB", (20, 20), "blue"))
    deck.save()
    (reopened,) = Presentation(tmp_path / "d.pptx").slides
    assert sorted(_color(p) for p in _pictures(reopened)) == [(0, 0, 255), (255, 0, 0)]


def test_theme_background_and_validation():
    deck = Deck(theme=Theme(background_color="000000"), widescreen=False)
    slide = deck.add_slide("text", title="t", text="x")
    assert str(slide.background.fill.fore_color.rgb) == "000000"
    assert deck.prs.slide_width == 9144000
    with pytest.raises(ValueError):
        deck.add_slide("image_text", image=_figure(), text="x", text_side="top")


def _template(tmp_path):
    """A template with one example title slide whose title was moved and
    restyled, as people do when building a template in PowerPoint."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.left, slide.shapes.title.top = Inches(4), Inches(1)
    slide.shapes.title.text = "Example"
    slide.shapes.title.text_frame.paragraphs[0].runs[0].font.size = Pt(60)
    path = tmp_path / "template.pptx"
    prs.save(path)
    return path


def test_template_reuses_layouts_and_example_placeholders(tmp_path):
    deck = Deck(template=_template(tmp_path))
    title = deck.add_slide("title", title="Results", subtitle="Batch 1")
    image = deck.add_slide("image", image=_figure(), title="One", takeaway="c")
    text = deck.add_slide("text", title="Words", text=["a", "b"])

    assert len(deck) == 3  # the template's example slide is gone
    assert title.slide_layout.name == "Title Slide"
    assert image.slide_layout.name == "Title and Content"
    assert (title.shapes.title.left, title.shapes.title.top) == (Inches(4), Inches(1))
    assert title.shapes.title.text_frame.paragraphs[0].runs[0].font.size == Pt(60)
    assert "Batch 1" in _texts(title)

    # The picture sits inside the content placeholder, which is then removed.
    body = image.slide_layout.placeholders[1]
    (pic,) = _pictures(image)
    assert body.left <= pic.left and pic.left + pic.width <= body.left + body.width
    assert body.top <= pic.top and pic.top + pic.height <= body.top + body.height
    assert [ph.placeholder_format.type for ph in image.placeholders] == [PP_PLACEHOLDER.TITLE]
    assert {"One", "c"} <= set(_texts(image))
    assert "a\nb" in _texts(text)


def test_template_layout_choice(tmp_path):
    deck = Deck(template=_template(tmp_path), content_layout="Title Only")
    slide = deck.add_slide("image_text", image=_figure(), text="x", title="t")
    assert slide.slide_layout.name == "Title Only"
    (pic,) = _pictures(slide)
    assert pic.top > slide.shapes.title.top + slide.shapes.title.height
    with pytest.raises(ValueError):
        Deck(template=_template(tmp_path), title_layout="Nope")


def test_template_example_text_does_not_carry_over(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Old title"
    slide.placeholders[1].text = "Old body"
    slide.placeholders[1].text_frame.paragraphs[0].runs[0].font.size = Pt(13)
    path = tmp_path / "template.pptx"
    prs.save(path)

    deck = Deck(template=path, template_text=True)
    untitled = deck.add_slide("image", image=_figure())
    text = deck.add_slide("text", title="New", text="New body")
    assert _texts(untitled) == []
    assert _texts(text) == ["New", "New body"]
    assert text.placeholders[1].text_frame.paragraphs[0].runs[0].font.size == Pt(13)


def _presentation():
    prs = Presentation()
    first = prs.slides.add_slide(prs.slide_layouts[0])
    first.shapes.title.text = "Existing title"
    second = prs.slides.add_slide(prs.slide_layouts[1])
    second.shapes.title.text = "Existing content"
    second.placeholders[1].text = "Kept text"
    return prs


def test_from_presentation_keeps_slides_and_adds_to_the_same_presentation(tmp_path):
    prs = _presentation()
    deck = Deck.from_presentation(prs, tmp_path / "out.pptx")
    assert deck.prs is prs
    assert len(deck) == len(deck.slides) == 2
    assert deck.slides[1].pptx is prs.slides[1]
    assert deck.slides[0].slide_template is None and deck.slides[0].slots == 0

    new = deck.add_slide("text", title="Added", text="New text")
    assert len(prs.slides) == 3 and deck.slides[2] is new
    assert new.slide_layout.name == "Title and Content"
    assert "Kept text" not in _texts(new)
    assert deck.render(new, engine="builtin")  # indexes line up with prs.slides

    deck.save()
    reopened = Presentation(tmp_path / "out.pptx")
    assert [s.shapes.title.text for s in reopened.slides] == ["Existing title", "Existing content", "Added"]
    assert "Kept text" in _texts(reopened.slides[1])


def test_from_presentation_without_keeping_slides():
    prs = _presentation()
    deck = Deck.from_presentation(prs, keep_slides=False, content_layout="Title Only")
    assert len(prs.slides) == 0 and deck.slides == []
    slide = deck.add_slide("image", image=_figure(), title="t")
    assert slide.slide_layout.name == "Title Only"


def test_kept_slides_take_notes_but_no_other_text():
    deck = Deck.from_presentation(_presentation())
    kept = deck.slides[0]
    kept.set_text(notes="Speaker notes")
    assert kept.pptx.notes_slide.notes_text_frame.text == "Speaker notes"
    with pytest.raises(TypeError, match="wasn't made with add_slide"):
        kept.set_text(title="New")


def test_add_slide_rejects_unknown_templates_and_options():
    deck = Deck()
    with pytest.raises(ValueError, match="did you mean 'image'"):
        deck.add_slide("imag", image=_figure())
    with pytest.raises(TypeError, match="add_slide\\('title'\\).*caption.*it takes title, subtitle, notes"):
        deck.add_slide("title", title="t", caption="c")
    assert len(deck) == 0


def test_templates_are_numbered():
    deck = Deck()
    assert deck.slide_templates == {1: "title", 2: "image", 3: "two_images", 4: "image_text", 5: "text", 6: "table"}
    by_number = deck.add_slide(5, title="t", text=["a"])
    by_name = deck.add_slide("text", title="t", text=["a"])
    assert _texts(by_number) == _texts(by_name)
    assert deck.add_slide(3, left_image=_figure()).slots == 2
    with pytest.raises(ValueError, match="No slide template 7"):
        deck.add_slide(7)
    with pytest.raises(ValueError, match="No slide template 0"):
        deck.add_slide(0, title="t")


def _three_up():
    return SlideTemplate("three_up", [
        ImageSlot("a", 0, 0, 1 / 3, 0.8),
        ImageSlot("b", 1 / 3, 0, 1 / 3, 0.8),
        ImageSlot("c", 2 / 3, 0, 1 / 3, 0.8),
        TextBox("note", 0, 0.8, 1, 0.2, style="caption"),
    ])


def test_custom_templates_get_the_next_numbers():
    other = SlideTemplate("plot_notes", [ImageSlot("plot", 0, 0, 0.6, 1), TextBox("text", 0.6, 0, 0.4, 1)])
    deck = Deck(slide_templates=[_three_up()])
    assert deck.add_slide_template(other) == 8
    assert deck.slide_templates[7] == "three_up" and deck.slide_templates[8] == "plot_notes"
    with pytest.raises(ValueError, match="already has"):
        deck.add_slide_template(_three_up())

    slide = deck.add_slide(7, a=_figure(), c=_figure(), title="Three", note="All engines", notes="n")
    assert slide.slots == 3 and slide.pictures["b"] is None
    assert {"Three", "All engines"} <= set(_texts(slide))
    assert slide.notes_slide.notes_text_frame.text == "n"
    a, b, c = slide._boxes
    assert a.width == b.width == c.width  # equal fractions, equal slots
    assert a.left == Inches(0.5) and c.right == deck.prs.slide_width - Inches(0.5)
    assert a.right < b.left and b.right < c.left

    slide.set_image(b=_figure())
    assert len(_pictures(slide)) == 3
    notes = deck.add_slide("plot_notes", plot=_figure(), text=["x", ["y"]])
    assert "x\ny" in _texts(notes)
    assert _texts(deck.add_slide("plot_notes")) == []  # text left out: no box


def test_slides_know_their_template():
    deck = Deck(slide_templates=[_three_up()])
    assert deck.add_slide(5, text="Hi").slide_template == "text"
    slide = deck.add_slide("three_up")
    assert slide.slide_template == "three_up"
    assert repr(slide) == "<unideck.Slide 'three_up': 0 of 3 image slots filled>"


def test_custom_template_can_be_passed_directly_and_checks_options():
    deck = Deck()
    template = _three_up()
    slide = deck.add_slide(template, a=_figure())
    assert slide.slots == 3 and 7 not in deck.slide_templates
    with pytest.raises(TypeError, match="it takes title, a, b, c, note, notes"):
        deck.add_slide(template, d=_figure())


@pytest.mark.parametrize("gap", [0, 0.1, 0.3, 1])
def test_custom_template_gap(gap):
    regions = [ImageSlot(n, i / 3, 0, 1 / 3, 1) for i, n in enumerate("abc")]
    slide = Deck().add_slide(SlideTemplate("k", regions, gap=gap))
    a, b, c = slide._boxes
    assert b.left - a.right == c.left - b.right == pytest.approx(Inches(gap), abs=2)
    assert a.width == b.width == c.width
    assert a.left == Inches(0.5) and c.right == slide._deck.prs.slide_width - Inches(0.5)


def test_custom_template_gap_default_and_validation():
    assert SlideTemplate("k", [ImageSlot("a")]).gap == 0.3
    assert "gap=0.1" in repr(SlideTemplate("k", [ImageSlot("a")], gap=0.1))
    for bad in (-0.1, float("nan"), "0.1", True):
        with pytest.raises(ValueError, match="gap must be"):
            SlideTemplate("k", [ImageSlot("a")], gap=bad)
    # A gap wider than a region leaves it no room.
    crowded = SlideTemplate("k", [ImageSlot(f"s{i}", i / 20, 0, 1 / 20, 1) for i in range(20)], gap=1)
    deck = Deck()
    deck.add_slide("text", title="before", text="x")
    with pytest.raises(ValueError, match="no room left with gap=1"):
        deck.add_slide(crowded)
    assert len(deck) == 1 and len(deck.slides) == 1  # no half-made slide left behind


@pytest.mark.parametrize(
    "regions, error",
    [
        ([], "no regions"),
        ([ImageSlot("a"), TextBox("a")], "two regions named 'a'"),
        ([ImageSlot("title")], "can't be a region name"),
        ([ImageSlot("not valid")], "can't be a region name"),
        ([ImageSlot("a", 0.5, 0, 0.6, 1)], "left/width"),
        ([TextBox("a", 0, 0, 1, 0)], "top/height"),
        ([TextBox("a", style="")], "style"),
        ([TextBox("a", anchor="center")], "anchor"),
    ],
)
def test_slide_template_validation(regions, error):
    with pytest.raises(ValueError, match=error):
        SlideTemplate("k", regions)


def test_custom_slide_template_on_a_pptx_template(tmp_path):
    deck = Deck(template=_template(tmp_path), slide_templates=[_three_up()])
    slide = deck.add_slide("three_up", a=_figure(), b=_figure(), c=_figure(), title="t")
    body = slide.slide_layout.placeholders[1]
    for pic in _pictures(slide):
        assert body.left <= pic.left and pic.left + pic.width <= body.left + body.width
        assert body.top <= pic.top and pic.top + pic.height <= body.top + body.height


def test_save_without_path_raises():
    with pytest.raises(ValueError):
        Deck().save()


def test_save_remembers_path(tmp_path):
    deck = Deck()
    deck.add_slide("title", title="One")
    out = tmp_path / "d.pptx"
    assert deck.save(out) == out
    assert deck.path == out
    deck.add_slide("title", title="Two")
    assert deck.save() == out
    assert len(Presentation(out).slides) == 2


def test_context_manager_without_path_raises_on_enter():
    ran = False
    with pytest.raises(ValueError, match="needs a path"):
        with Deck():
            ran = True
    assert not ran


def _png_bytes():
    buf = io.BytesIO()
    Image.new("RGBA", (64, 32), (0, 128, 255, 255)).save(buf, format="PNG")
    return buf.getvalue()


def _png_file(tmp_path):
    path = tmp_path / "img.png"
    path.write_bytes(_png_bytes())
    return path


def test_two_images_takeaway_is_a_filled_outlined_box_across_the_content():
    deck = Deck()
    slide = deck.add_slide("two_images", left_image=_figure(), right_image=_figure(), title="Pair", takeaway="B is cooler")
    left, right = slide.pictures.values()
    box = slide.text_boxes["takeaway"]
    shape = box.shape
    assert shape.left == slide._boxes[0].left
    assert shape.left + shape.width == slide._boxes[1].left + slide._boxes[1].width  # the whole content width
    assert shape.top >= max(left.top + left.height, right.top + right.height)  # below both images
    assert box.fill_color == deck.theme.takeaway_fill
    assert (box.border_color, box.border_width, box.border_linestyle) == (deck.theme.accent_color, 0.75, "solid")
    assert box.align == "center" and box.anchor == "middle"

    box.fill_color, box.border_color = "FEF3C7", "D97706"  # kept through new text, like any box's look
    slide.set_text(takeaway="Newer")
    assert (box.fill_color, box.border_color, box.border_width) == ("FEF3C7", "D97706", 0.75)


@pytest.mark.parametrize("template, options", [
    ("image", {"image": True}),
    ("two_images", {"left_image": True, "right_image": True}),
    ("image_text", {"image": True, "text": "words"}),
    ("text", {"text": ["a", "b"]}),
    ("table", {"table": {"a": [1, 2]}}),
])
def test_every_content_template_takes_a_takeaway_below_the_rest(template, options):
    deck = Deck()
    options = {k: _figure() if v is True else v for k, v in options.items()}
    bare = deck.add_slide(template, title="T", **options)
    slide = deck.add_slide(template, title="T", takeaway="So what", **options)
    box = slide.text_boxes["takeaway"]
    assert list(slide.text_boxes)[-1] == "takeaway"  # last in reading order
    assert (box.fill_color, box.border_color, box.border_width) == ("EFF6FF", deck.theme.accent_color, 0.75)
    assert box.height == pytest.approx(0.55)
    others = [s for s in slide.shapes if s.shape_id != box.shape.shape_id and s.top > Inches(1.3)]  # below the title
    assert others and all(s.top + s.height <= box.shape.top for s in others)
    slide.set_text(takeaway=None)  # the rest takes its room back
    assert sorted((s.left, s.top, s.width, s.height) for s in slide.shapes) == \
        sorted((s.left, s.top, s.width, s.height) for s in bare.shapes)


def test_an_empty_takeaway_placeholder_has_no_fill_or_border():
    slide = Deck(placeholders=True).add_slide("text")
    (ph,) = [p for p in slide.placeholders if p.top > Inches(5)]
    assert ph._element.spPr.find(qn("a:solidFill")) is None and ph._element.spPr.find(qn("a:ln")) is None
    slide.set_text(takeaway="Now filled")
    assert slide.text_boxes["takeaway"].fill_color == "EFF6FF"
