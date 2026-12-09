import warnings

import pytest
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt

from unideck import Deck, Rich, Span, TextBoxShape, TextOverflowWarning, Theme
from unideck.deck import Slide

LONG = [f"Point {i}: " + "words that go on " * 8 for i in range(10)]


def _texts(slide):
    return [s.text_frame.text for s in slide.shapes if s.has_text_frame and s.text_frame.text]


def _picture():
    return Image.new("RGB", (60, 40))


def test_add_text_box_puts_text_where_asked_formatted_as_asked():
    deck = Deck()
    slide = deck.add_slide("image", image=_picture(), title="T")
    view = slide.add_text_box("note", 9, 6.4, 3.8, 0.6, "**Preliminary**", font="Georgia", font_size=12,
                              font_color="DC2626", italic=True, align="right", anchor="bottom", margin=0.15,
                              fill_color="FEF3C7", fill_transparency=0.25, border_color="D97706",
                              border_width=1.5, border_linestyle="dash")
    assert isinstance(view, TextBoxShape) and view.name == "note"
    shape = view.shape
    assert (shape.left, shape.top, shape.width, shape.height) == (Inches(9), Inches(6.4), Inches(3.8), Inches(0.6))
    assert shape.shape_id == slide.shapes[-1].shape_id and _texts(slide)[-1] == "Preliminary"
    assert view.formatting == {**{key: None for key in view.formatting},
                               "font": "Georgia", "font_size": 12, "font_color": "DC2626", "bold": True,
                               "italic": True, "align": "right", "anchor": "bottom", "margin": 0.15,
                               "margin_left": 0.15, "margin_top": 0.15, "margin_right": 0.15, "margin_bottom": 0.15,
                               "fill_color": "FEF3C7", "fill_transparency": 0.25, "border_color": "D97706",
                               "border_width": 1.5, "border_linestyle": "dash"}
    assert list(slide.text_boxes)[-1] == "note" and slide.text_boxes["note"].text == "Preliminary"
    assert slide._options["note"] == "**Preliminary**"

    before = view.formatting
    slide.set_text(note="Final")  # the formatting carries over to new text ("Final" isn't **bold**)
    assert slide.text_boxes["note"].formatting == {**before, "bold": False}


def test_add_text_box_starts_in_the_theme_body_look():
    deck = Deck(theme=Theme(body_size=20, text_color="1E3A8A"))
    view = deck.add_slide("text").add_text_box("note", 1, 1, 4, 1, "plain")
    assert (view.font_size, view.font_color, view.anchor, view.fill_color, view.border_color) == (
        20, "1E3A8A", "top", None, None)


def test_add_text_box_takes_every_text_box_format_but_the_position():
    import inspect

    from unideck.shapes import _Format

    formats = [n for klass in TextBoxShape.__mro__ for n, v in vars(klass).items()
               if isinstance(v, _Format) and n not in ("left", "top", "width", "height")]
    params = list(inspect.signature(Slide.add_text_box).parameters)
    assert sorted(params[params.index("text") + 1:]) == sorted(formats)


def test_formatting_given_to_an_empty_box_waits_for_its_text():
    slide = Deck().add_slide("text")
    view = slide.add_text_box("note", 1, 1, 4, 1, fill_transparency=0.5, fill_color="FEF3C7", bold=True)
    assert view.shape is None and view.fill_color is None
    slide.set_text(note="now")
    assert (view.fill_color, view.fill_transparency, view.bold) == ("FEF3C7", 0.5, True)


def test_added_box_is_a_text_option_for_set_text_and_text_boxes():
    deck = Deck()
    slide = deck.add_slide("text", title="T", text="body")
    slide.add_text_box("note", 1, 5.5, 4, 1.5)  # empty, for later
    assert slide.text_boxes["note"].shape is None and _texts(slide) == ["T", "body"]

    note = slide.text_boxes["note"]
    note.fill_color = "FEF3C7"  # set while empty: taken when text comes
    note.left = 2
    slide.set_text(note=["a", Rich("b ", Span("c", italic=True))])
    assert _texts(slide)[-1] == "a\nb c"
    assert note.fill_color == "FEF3C7" and note.left == 2

    slide.set_text(note="again")  # rewritten in the same look and place
    assert note.fill_color == "FEF3C7" and note.left == 2 and _texts(slide)[-1] == "again"
    slide.set_text(note=None)
    assert "again" not in _texts(slide) and "note" not in slide._options and note.shape is None
    slide.set_text(note="back")
    assert _texts(slide)[-1] == "back"


def test_added_box_stays_put_when_the_layout_changes():
    deck = Deck()
    slide = deck.add_slide("image", image=_picture())
    note = slide.add_text_box("note", 0.5, 0.2, 3, 0.4, "tag")
    picture_top = slide.images["image"].top
    slide.set_text(title="Late title", takeaway="Late takeaway")
    assert slide.images["image"].top != picture_top  # the slot moved for the title...
    assert (note.left, note.top, note.width, note.height) == (0.5, 0.2, 3, 0.4)  # ...but not the added box


def test_add_text_box_checks_before_adding_anything():
    deck = Deck()
    slide = deck.add_slide("image_text", image=_picture(), text="x")
    before = len(slide.shapes)
    bad = [
        (dict(name="text"), ValueError, "already has an option 'text'.*set_text"),
        (dict(name="image"), ValueError, "already has an option 'image'"),
        (dict(name="notes"), ValueError, "already has an option 'notes'"),
        (dict(name="text_side"), ValueError, "already has an option 'text_side'"),
        (dict(name="two words"), ValueError, "identifier"),
        (dict(left="1"), TypeError, "left must be a number"),
        (dict(height=0), ValueError, "more than 0"),
        (dict(align="middle"), ValueError, "align"),
        (dict(anchor="center"), ValueError, "anchor"),
        (dict(font_size=-3), ValueError, "font_size"),
        (dict(fill_color="red"), ValueError, "fill_color"),
        (dict(border_linestyle="dashed"), ValueError, "border_linestyle"),
        (dict(border_width=0), ValueError, "border_width"),
        (dict(fill_transparency=0.5), ValueError, "needs a fill"),
        (dict(style="body"), TypeError, "style"),
    ]
    for change, error, message in bad:
        args = dict(name="note", left=1, top=1, width=2, height=1, text="x", **{})
        args.update(change)
        with pytest.raises(error, match=message):
            slide.add_text_box(**args)
    assert len(slide.shapes) == before and slide._added == []

    slide.add_text_box("note", 1, 1, 2, 1)
    with pytest.raises(ValueError, match="already has an option 'note'"):
        slide.add_text_box("note", 3, 3, 2, 1)


def test_added_box_text_is_checked_for_overflow():
    deck = Deck()
    slide = deck.add_slide("text", title="T")
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always", TextOverflowWarning)
        slide.add_text_box("note", 1, 6, 4, 0.5, LONG)
    assert any(issubclass(w.category, TextOverflowWarning) for w in caught)

    deck.overflow = "shrink"
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", TextOverflowWarning)  # too long even shrunk to half
        shrunk = deck.add_slide("text", title="T").add_text_box("note", 1, 6, 4, 0.5, LONG)
    assert shrunk.shape.text_frame._txBody.bodyPr.find(
        "{http://schemas.openxmlformats.org/drawingml/2006/main}normAutofit") is not None


def test_added_box_on_a_slide_kept_by_from_presentation():
    prs = Presentation()
    kept = prs.slides.add_slide(prs.slide_layouts[5])  # title only
    kept.shapes.title.text = "Kept"
    box = kept.shapes.add_textbox(Inches(1), Inches(5), Inches(4), Inches(1))
    box.text_frame.text = "old note"
    deck = Deck.from_presentation(prs)
    slide = deck.slides[0]
    assert list(slide.text_boxes) == ["title", "text"]

    slide.add_text_box("stamp", 0.2, 0.1, 3, 0.4, "DRAFT")  # above the others in reading order
    assert list(slide.text_boxes) == ["title", "text", "stamp"]  # the found names don't shift
    assert slide.text_boxes["text"].text == "old note" and slide.text_boxes["stamp"].text == "DRAFT"
    slide.set_text(stamp="FINAL", notes="n")
    assert slide.text_boxes["stamp"].text == "FINAL"
    with pytest.raises(ValueError, match="already has an option 'text'"):
        slide.add_text_box("text", 1, 1, 1, 1)
    with pytest.raises(TypeError, match="add_text_box"):
        slide.set_text(title="x")


def test_added_box_gets_a_placeholder_while_empty():
    deck = Deck(placeholders=True)
    slide = deck.add_slide("text", title="T", text="x")
    slide.add_text_box("note", 1, 6.5, 4, 0.5)
    prompt = slide._spots["note"].prompt
    assert prompt is not None and prompt.is_placeholder
    slide.set_text(note="filled")
    assert slide._spots["note"].prompt is None and _texts(slide)[-1] == "filled"


def test_slide_help_lists_added_boxes(capsys):
    deck = Deck()
    slide = deck.add_slide("image", image=_picture())
    slide.add_text_box("note", 1, 6.5, 4, 0.5, "hello")
    slide.add_text_box("later", 1, 6, 4, 0.5)
    slide.help()
    out = capsys.readouterr().out
    assert "note = 'hello'" in out and "later = None" in out and "(add_text_box)" in out
    deck.help("Slide.add_text_box")
    assert "add_text_box(name, left, top, width, height" in capsys.readouterr().out
    deck.help()
    assert "add_text_box" in capsys.readouterr().out


def test_added_box_is_saved(tmp_path):
    deck = Deck(tmp_path / "out.pptx")
    deck.add_slide("text", title="T").add_text_box("note", 1, 6.5, 4, 0.5, "kept")
    reopened = Presentation(deck.save())
    assert "kept" in _texts(reopened.slides[0])
    assert Pt(1) < reopened.slides[0].shapes[-1].width
