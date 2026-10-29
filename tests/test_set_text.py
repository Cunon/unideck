import warnings

import pytest
from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt

from unideck import Deck, ImageSlot, Rich, SlideTemplate, Span, TextBox, TextOverflowWarning, md

LONG = [f"Point {i}: " + "words that go on " * 8 for i in range(10)]


def _texts(slide):
    return [s.text_frame.text for s in slide.shapes if s.has_text_frame and s.text_frame.text]


def _picture():
    return Image.new("RGB", (60, 40))


def test_set_text_replaces_text_in_place():
    deck = Deck()
    slide = deck.add_slide("image", image=_picture(), title="Old", caption="old caption")
    order = [s.shape_id for s in slide.shapes]
    slide.set_text(title=Rich("New ", Span("title", italic=True)), caption=md("**new**"), notes="hi")
    assert _texts(slide) == ["New title", "new"]
    title = slide.shapes[0]
    assert title.text_frame.paragraphs[0].runs[1].font.italic and title.text_frame.paragraphs[0].runs[0].font.bold
    assert len(slide.shapes) == len(order)  # replaced, not added
    assert slide.notes_slide.notes_text_frame.text == "hi"
    assert slide._options["title"] == Rich("New ", Span("title", italic=True))


def test_set_text_none_removes_and_room_allows_adding_back():
    deck = Deck()
    slide = deck.add_slide("text", title="T", text=["a"])
    slide.set_text(text=None)
    assert _texts(slide) == ["T"] and "text" not in slide._options
    slide.set_text(text=["b", ["c"]])
    assert _texts(slide) == ["T", "b\nc"]

    title = deck.add_slide("title", title="Big")
    title.set_text(subtitle="added")
    assert _texts(title) == ["Big", "added"]

    pair = deck.add_slide("two_images", captions=["L", None])
    pair.set_text(captions=["L2", "R2"])
    assert _texts(pair) == ["L2", "R2"]


def test_set_text_explains_what_it_cannot_do():
    deck = Deck()
    slide = deck.add_slide("image", image=_picture())
    with pytest.raises(ValueError, match="made without a title"):
        slide.set_text(title="x")
    with pytest.raises(ValueError, match="made without a caption"):
        slide.set_text(caption="x")
    with pytest.raises(ValueError, match="set_image"):
        slide.set_text(image="x")
    with pytest.raises(TypeError, match="unknown option 'body'"):
        slide.set_text(body="x")
    assert _texts(slide) == []


def test_set_text_on_custom_slide_templates_and_pptx_templates(tmp_path):
    template = SlideTemplate("k", [ImageSlot("a", 0, 0, 1, 0.7), TextBox("note", 0, 0.7, 1, 0.3, style="caption")])
    slide = Deck().add_slide(template)
    slide.set_text(note="later")
    assert _texts(slide) == ["later"]

    path = tmp_path / "t.pptx"
    prs = Presentation()
    example = prs.slides.add_slide(prs.slide_layouts[0])
    example.shapes.title.text = "Example"
    example.shapes.title.text_frame.paragraphs[0].runs[0].font.size = Pt(60)
    prs.save(path)
    deck = Deck(template=path, template_text=True)
    cover = deck.add_slide("title", title=Span("Old", bold=True))
    cover.set_text(title="New")
    run = cover.shapes.title.text_frame.paragraphs[0].runs[0]
    assert run.font.size == Pt(60) and run.font.bold is None  # the template's look, not the old span's
    body = deck.add_slide("text", title="T", text=["a"])
    body.set_text(text=["b"])
    assert [s.is_placeholder for s in body.shapes] == [True, True] and _texts(body) == ["T", "b"]


def test_overflow_warns_by_default_and_points_at_the_caller():
    deck = Deck()
    with pytest.warns(TextOverflowWarning, match=r"slide 1 is \d+% too tall.*overflow='shrink'") as record:
        deck.add_slide("text", title="Long", text=LONG)
    assert record[0].filename == __file__
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        deck.add_slide("text", title="Short", text=["fits"])
        Deck(overflow="ignore").add_slide("text", text=LONG)


def _autofit(shape):
    return shape.text_frame._txBody.bodyPr.find(qn("a:normAutofit"))


def test_overflow_shrink_scales_text_to_fit_and_back():
    deck = Deck(overflow="shrink")
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        slide = deck.add_slide("text", title="Long", text=LONG)
    body = slide.shapes[2]
    fit = _autofit(body)
    assert fit is not None and 50000 <= int(fit.get("fontScale")) < 100000
    assert _autofit(slide.shapes[0]) is None  # the title fits as it is

    slide.set_text(text=["short"])
    assert _autofit(slide.shapes[2]) is None

    with pytest.warns(TextOverflowWarning, match="even at 50% size"):
        slide.set_text(text=LONG * 4)
    assert _autofit(slide.shapes[2]).get("fontScale") == "50000"


def test_overflow_setting_is_checked():
    with pytest.raises(ValueError, match="overflow"):
        Deck(overflow="clip")
    deck = Deck()
    deck.overflow = "nope"
    with pytest.raises(ValueError, match="overflow"):
        deck.add_slide("text", text="x")
