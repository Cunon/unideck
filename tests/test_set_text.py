import warnings
from pathlib import Path

import pytest
from PIL import Image, ImageChops
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Pt

from unideck import Deck, ImageSlot, Rich, SlideTemplate, Span, TableSlot, TextBox, TextOverflowWarning, md
from unideck.render import find_soffice

LONG = [f"Point {i}: " + "words that go on " * 8 for i in range(10)]


def _texts(slide):
    return [s.text_frame.text for s in slide.shapes if s.has_text_frame and s.text_frame.text]


def _picture():
    return Image.new("RGB", (60, 40))


def test_set_text_replaces_text_in_place():
    deck = Deck()
    slide = deck.add_slide("image", image=_picture(), title="Old", takeaway="old takeaway")
    order = [s.shape_id for s in slide.shapes]
    slide.set_text(title=Rich("New ", Span("title", italic=True)), takeaway=md("**new**"), notes="hi")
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

    pair = deck.add_slide("two_images", left_image=_picture(), takeaway="K")
    full = pair.images["left_image"].height
    pair.set_text(takeaway=None)
    assert _texts(pair) == [] and pair.images["left_image"].height > full  # the images take its room
    pair.set_text(takeaway="K2")
    assert _texts(pair) == ["K2"] and pair.images["left_image"].height == full


def test_slides_can_start_empty_and_be_filled_later():
    deck = Deck()
    title = deck.add_slide("title")
    assert _texts(title) == []
    title.set_text(title="Big")
    assert _texts(title) == ["Big"]

    text = deck.add_slide("text")
    assert _texts(text) == []
    text.set_text(text="body")
    assert _texts(text) == ["body"]

    beside = deck.add_slide("image_text")
    beside.set_text(text="body")
    assert _texts(beside) == ["body"]

    table = deck.add_slide("table")
    assert not any(s.has_table for s in table.shapes)
    table.set_table(table={"a": [1]})
    assert sum(s.has_table for s in table.shapes) == 1


def test_a_template_slide_started_empty_keeps_its_placeholders(tmp_path):
    path = tmp_path / "t.pptx"
    Presentation().save(path)
    deck = Deck(template=path, template_text=True)

    title = deck.add_slide("title")
    assert list(title.placeholders) == []
    title.set_text(title="Big")
    assert [p.text_frame.text for p in title.placeholders] == ["Big"]
    title.set_text(title=None)
    assert list(title.placeholders) == []
    title.set_text(title="Again")
    assert [p.text_frame.text for p in title.placeholders] == ["Again"]

    text = deck.add_slide("text")
    assert list(text.placeholders) == []
    text.set_text(text=["body"])
    assert [p.text_frame.text for p in text.placeholders] == ["body"]

    beside = deck.add_slide("image_text")
    beside.set_text(text=["body"])
    assert [p.text_frame.text for p in beside.placeholders] == ["body"]

    # What comes out on reopening is what was set.
    saved = tmp_path / "out.pptx"
    deck.save(saved)
    assert [_texts(s) for s in Presentation(saved).slides] == [["Again"], ["body"], ["body"]]


def _geometry(slide):
    """Each shape's place on the slide, without regard to their order."""
    return sorted((s.left, s.top, s.width, s.height) for s in slide.shapes)


LATE_FILLS = [
    ("image", {"image": True}, {"title": "T", "takeaway": "C"}),
    ("two_images", {"left_image": True, "right_image": True}, {"title": "T", "takeaway": "K"}),
    ("image_text", {"image": True}, {"title": "T", "text": "B"}),
    ("text", {}, {"title": "T", "text": "B"}),
    ("table", {}, {"title": "T"}),
    ("title", {}, {"title": "T", "subtitle": "S"}),
]


@pytest.mark.parametrize("template, images, text", LATE_FILLS)
def test_filling_a_slide_later_matches_making_it_whole(template, images, text):
    pictures = {name: _picture() for name in images}
    table = {"table": {"a": [1]}} if template == "table" else {}
    deck = Deck()
    whole = deck.add_slide(template, **pictures, **table, **text)
    late = deck.add_slide(template, **pictures)
    late.set_text(**text)
    if table:
        late.set_table(**table)
    assert _geometry(late) == _geometry(whole)
    assert _texts(late) and sorted(_texts(late)) == sorted(_texts(whole))


def test_removing_a_title_or_takeaway_gives_the_room_back():
    deck = Deck()
    plain = deck.add_slide("image", image=_picture())
    slide = deck.add_slide("image", image=_picture(), title="T", takeaway="C")
    slide.set_text(title=None, takeaway=None)
    assert _geometry(slide) == _geometry(plain)  # the title's accent rule went with it
    slide.set_text(title="T", takeaway="C")
    assert _texts(slide) == ["T", "C"]


def test_late_title_leaves_what_was_moved_by_hand():
    deck = Deck()
    slide = deck.add_slide("image_text", image=_picture(), text="b")
    slide.text_boxes["text"].top = 1.0
    slide.images["image"].top = 2.0
    slide.set_text(title="T")
    assert slide.text_boxes["text"].top == 1.0 and slide.images["image"].top == 2.0


def test_late_title_moves_tables_and_your_own_regions():
    template = SlideTemplate("k", [ImageSlot("a", 0, 0, 1, 0.5), TextBox("note", 0, 0.5, 1, 0.5)])
    deck = Deck()
    whole = deck.add_slide(template, title="T", a=_picture(), note="n")
    late = deck.add_slide(template)
    late.set_image(a=_picture())
    late.set_text(note="n")
    late.set_text(title="T")
    assert _geometry(late) == _geometry(whole)

    table = deck.add_slide("table", table={"a": [1]})
    top = next(s for s in table.shapes if s.has_table).top
    table.set_text(title="T")
    assert next(s for s in table.shapes if s.has_table).top > top


def test_no_room_for_a_late_title_changes_nothing():
    # Stacked, the regions share what the gap leaves: enough only without a title.
    template = SlideTemplate("tight", [TextBox("note", 0, 0, 1, 0.5), TextBox("other", 0, 0.5, 1, 0.5)], gap=6)
    deck = Deck(overflow="ignore")
    slide = deck.add_slide(template, note="n")
    with pytest.raises(ValueError, match="no room left"):
        slide.set_text(title="T", note="changed")
    assert _texts(slide) == ["n"]


def test_a_template_deck_takes_any_text_later_and_back_again(tmp_path):
    path = tmp_path / "t.pptx"
    Presentation().save(path)
    deck = Deck(template=path)

    title = deck.add_slide("title")
    title.set_text(title="T", subtitle="S")
    assert sorted(p.text_frame.text for p in title.placeholders) == ["S", "T"]
    title.set_text(subtitle=None)
    title.set_text(subtitle="Back")
    assert sorted(p.text_frame.text for p in title.placeholders) == ["Back", "T"]

    for blank in (" ", "\u00a0"):  # a blank is left off the slide, but not lost
        slide = deck.add_slide("text", title=blank)
        slide.set_text(title="T")
        assert [p.text_frame.text for p in slide.placeholders] == ["T"]
        slide = deck.add_slide("text", title=blank)
        slide.set_text(title=None)

    slide = deck.add_slide("image", image=_picture())
    before = slide.images["image"].height
    slide.set_text(title="T", takeaway="C")
    assert _texts(slide) == ["T", "C"] and slide.images["image"].height < before

    # A title put back must not share an id with what was added meanwhile.
    for slide in deck.slides:
        ids = [s.shape_id for s in slide.shapes]
        assert len(ids) == len(set(ids))


def test_set_text_explains_what_it_cannot_do(tmp_path):
    deck = Deck()
    slide = deck.add_slide("image", image=_picture())
    with pytest.raises(ValueError, match="set_image"):
        slide.set_text(image="x")
    with pytest.raises(TypeError, match="unknown option 'body'"):
        slide.set_text(body="x")
    assert _texts(slide) == []

    prs = Presentation()
    subtitle = prs.slide_layouts[0].placeholders[1]
    subtitle._element.getparent().remove(subtitle._element)
    path = tmp_path / "no_subtitle.pptx"
    prs.save(path)
    templated = Deck(template=path)
    with pytest.raises(ValueError, match="no subtitle placeholder"):
        templated.add_slide("title", subtitle="x")
    with pytest.raises(ValueError, match="no subtitle placeholder"):
        templated.add_slide("title").set_text(subtitle="x")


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


def _kinds(slide):
    return sorted(p._element.ph.get("type", "obj") for p in slide.placeholders)


@pytest.mark.parametrize("template, kinds", [
    ("title", ["subTitle", "title"]),
    ("image", ["body", "pic", "title"]),
    ("two_images", ["body", "pic", "pic", "title"]),
    ("image_text", ["body", "body", "pic", "title"]),
    ("text", ["body", "body", "title"]),
    ("table", ["body", "obj", "title"]),
])
def test_placeholders_go_in_what_is_empty_and_fill_in(template, kinds, tmp_path):
    deck = Deck(placeholders=True)
    slide = deck.add_slide(template)
    assert _kinds(slide) == kinds
    assert _texts(slide) == []

    text = {"title": "T"}
    if template in ("image_text", "text"):
        text["text"] = "B"
    slide.set_text(**text)
    images = {"image": ["image"], "two_images": ["left_image", "right_image"], "image_text": ["image"]}.get(template, [])
    slide.set_image(**{name: _picture() for name in images})
    if template == "table":
        slide.set_table(table={"a": [1]})
    assert sorted(_texts(slide))[0] in ("B", "T") and "T" in _texts(slide)
    assert not {"pic", "obj"} & set(_kinds(slide))

    # Taking something out brings its placeholder back.
    slide.set_text(title=None)
    assert "title" in _kinds(slide) and "T" not in _texts(slide)

    path = tmp_path / "deck.pptx"
    deck.save(path)
    saved = Presentation(path).slides[0]
    ids = [s.shape_id for s in saved.shapes]
    idxs = [p.placeholder_format.idx for p in saved.placeholders]
    assert len(ids) == len(set(ids)) and len(idxs) == len(set(idxs))
    assert all(p.left is not None for p in saved.placeholders)  # each has its own place, whatever the layout


def test_placeholders_keep_the_room_and_look_of_what_they_stand_for():
    deck = Deck(placeholders=True)
    empty = deck.add_slide("image")
    whole = deck.add_slide("image", image=_picture(), title="T", takeaway="C", placeholders=False)
    by_kind = {p._element.ph.get("type"): p for p in empty.placeholders}
    assert by_kind["title"].top == whole.text_boxes["title"].shape.top
    assert by_kind["body"].top == whole.text_boxes["takeaway"].shape.top
    look = by_kind["title"]._element.txBody.find(qn("a:lstStyle")).find(qn("a:lvl1pPr")).find(qn("a:defRPr"))
    assert look.get("sz") == "3200" and look.get("b") == "1" and look.getparent().get("algn") == "l"

    empty.set_text(title="T", takeaway="C")
    empty.set_image(image=_picture())
    assert _geometry(empty) == _geometry(whole)


def test_add_slide_overrides_the_decks_placeholders_setting():
    assert list(Deck(placeholders=True).add_slide("text", placeholders=False).placeholders) == []
    assert _kinds(Deck().add_slide("text", placeholders=True)) == ["body", "body", "title"]
    assert list(Deck().add_slide("text").placeholders) == []


def test_placeholders_on_your_own_templates(tmp_path):
    template = SlideTemplate("k", [ImageSlot("a", 0, 0, 0.5, 1), TextBox("b", 0.5, 0, 0.5, 0.5), TextBox("c", 0.5, 0.5, 0.5, 0.5)])
    assert _kinds(Deck(placeholders=True).add_slide(template)) == ["body", "body", "pic", "title"]
    with pytest.raises(ValueError, match="can't be a region name"):
        SlideTemplate("bad", [TextBox("placeholders", 0, 0, 1, 1)])

    path = tmp_path / "t.pptx"
    Presentation().save(path)
    deck = Deck(template=path, template_text=True, placeholders=True)
    slide = deck.add_slide(template)  # two text options don't share the layout's one content placeholder
    bodies = [p for p in slide.placeholders if p._element.ph.get("type") != "title" and p._element.ph.get("type") != "pic"]
    assert len({id(p._element) for p in bodies}) == 2
    slide.set_text(b="B", c="C")
    assert sorted(_texts(slide)) == ["B", "C"]


def test_placeholders_on_a_template_deck_are_the_layouts_own(tmp_path):
    path = tmp_path / "t.pptx"
    Presentation().save(path)
    deck = Deck(template=path, placeholders=True)
    title = deck.add_slide("title")
    assert [p.placeholder_format.idx for p in title.placeholders] == [0, 1]
    title.set_text(title="T", subtitle="S")
    assert sorted(p.text_frame.text for p in title.placeholders) == ["S", "T"]
    title.set_text(subtitle=None)
    assert sorted(p.text_frame.text for p in title.placeholders) == ["", "T"]


@pytest.mark.parametrize("engine", ["builtin", "libreoffice"])
def test_empty_placeholders_do_not_show_when_rendered(engine):
    if engine == "libreoffice" and not find_soffice():
        pytest.skip("needs LibreOffice")
    template = SlideTemplate("k", [TableSlot("m", 0, 0, 1, 0.4), ImageSlot("a", 0, 0.4, 0.5, 0.6), TextBox("b", 0.5, 0.4, 0.5, 0.6)])
    deck = Deck(placeholders=True, render_engine=engine)
    for slide, plain in ((deck.add_slide(template), deck.add_slide(template, placeholders=False)),
                         (deck.add_slide("table"), deck.add_slide("table", placeholders=False))):
        plain.set_text(title="T")
        slide.set_text(title="T")
        assert ImageChops.difference(slide.render(width=320).convert("RGB"), plain.render(width=320).convert("RGB")).getbbox() is None


FOOTED = SlideTemplate("footed", [
    ImageSlot("chart", 0, 0, 1, 0.85),
    TextBox("caption", 0, 0.88, 1, 0.12, style="caption"),
    TextBox("footer", 0.05, 0.93, 0.6, 0.06, style="caption", area="slide"),
    ImageSlot("logo", 0.92, 0.91, 0.06, 0.08, area="slide"),
    TableSlot("legend", 0.7, 0.02, 0.28, 0.1, area="slide"),
])


def test_slide_area_regions_are_fractions_of_the_whole_slide():
    deck = Deck()
    slide = deck.add_slide(FOOTED, title="T", chart=_picture(), footer="Confidential", logo=_picture(),
                           legend=[["A", "B"]])
    width, height = 13.333, 7.5
    foot, logo = slide.text_boxes["footer"], slide.images["logo"]
    assert (foot.left, foot.top, foot.width, foot.height) == pytest.approx(
        (0.05 * width, 0.93 * height, 0.6 * width, 0.06 * height), abs=1e-3)  # exactly there: no gap
    assert (logo.left, logo.top) == pytest.approx((0.92 * width, 0.91 * height), abs=1e-3)
    chart = slide.images["chart"]
    assert foot.top > chart.top + chart.height and foot.top + foot.height > 7.0  # below the content area
    assert slide.tables["legend"].shape.top < slide.text_boxes["title"].shape.top + slide.text_boxes["title"].shape.height


def test_slide_area_regions_stay_put_when_the_layout_changes():
    deck = Deck()
    slide = deck.add_slide(FOOTED, chart=_picture(), footer="F", logo=_picture())
    where = (slide.text_boxes["footer"].top, slide.images["logo"].top)
    chart_top = slide.images["chart"].top
    slide.set_text(title="Now with a title", caption=None)
    assert slide.images["chart"].top > chart_top  # the content area moved down for the title
    assert (slide.text_boxes["footer"].top, slide.images["logo"].top) == where


def test_slide_area_text_on_a_template_is_a_text_box_of_its_own(tmp_path):
    template = Path(__file__).parent.parent / "examples" / "template_presentation_251229.pptx"
    deck = Deck(template=template, template_text=True)
    slide = deck.add_slide(FOOTED, title="T", chart=_picture(), footer="Confidential")
    foot = slide.text_boxes["footer"]
    assert not foot.shape.is_placeholder  # not moved out of the layout's content placeholder
    assert foot.top == pytest.approx(0.93 * 7.5, abs=1e-3)
    assert foot.top > slide.images["chart"].top + slide.images["chart"].height


def test_region_area_is_checked():
    with pytest.raises(ValueError, match="area must be one of"):
        SlideTemplate("bad", [TextBox("x", area="page")])
    with pytest.raises(ValueError, match='as fractions of the content area below the title; .*area="slide"'):
        SlideTemplate("low", [TextBox("foot", 0, 0.9, 1, 0.2)])
    with pytest.raises(ValueError, match="as fractions of the whole slide$"):
        SlideTemplate("low", [TextBox("foot", 0, 0.9, 1, 0.2, area="slide")])


def test_help_says_which_regions_are_placed_on_the_whole_slide(capsys):
    Deck().help(FOOTED)
    out = capsys.readouterr().out
    assert "at (0.05, 0.93, 0.6, 0.06) of the whole slide" in out
    assert "at (0, 0, 1, 0.85)." in out
