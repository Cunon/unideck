import io
import warnings

import pytest
from PIL import Image
from pptx import Presentation

import unideck.deck
from unideck import Deck, ImageSlot, SlideTemplate, TableSlot, TextBox
from unideck.demo import sample_image

MIXED = SlideTemplate("mixed", [ImageSlot("my_plot", 0, 0, 0.5, 1), TextBox("long_side_note", 0.5, 0, 0.5, 0.4),
                                TableSlot("peak_table", 0.5, 0.4, 0.5, 0.6)])


@pytest.fixture
def demo(monkeypatch):
    """Capture each demo slide as it's rendered, before it's taken out again."""
    seen = []

    def render_slides(prs, indices, *, width, engine):
        for i in indices:
            shapes = prs.slides[i].shapes
            seen.append({"text": [s.text_frame.text for s in shapes if s.has_text_frame and s.text_frame.text],
                         "alts": [s._element.nvPicPr.cNvPr.get("descr") for s in shapes if s.shape_type == 13],
                         "pictures": [(s.left, s.top, s.width, s.height) for s in shapes if s.shape_type == 13],
                         "tables": [s.table.cell(0, 0).text for s in shapes if s.has_table]})
        return [Image.new("RGB", (width, 9)) for _ in indices]

    monkeypatch.setattr(unideck.deck, "render_slides", render_slides)
    return seen


@pytest.mark.parametrize("template, text, pictures, tables", [
    ("title", ["title (title template)", "subtitle"], [], []),
    ("image", ["title (image template)", "takeaway"], ["image"], []),
    ("two_images", ["title (two_images template)", "takeaway"], ["left_image", "right_image"], []),
    ("image_text", ["title (image_text template)", "text", "takeaway"], ["image"], []),
    ("text", ["title (text template)", "text", "takeaway"], [], []),
    ("table", ["title (table template)", "takeaway"], [], ["table"]),
])
def test_built_in_templates_show_all_their_objects(demo, template, text, pictures, tables):
    Deck().render_template(template)
    assert sorted(demo[0]["text"]) == sorted(text)
    assert demo[0]["alts"] == [f"Sample image: {name}" for name in pictures]
    assert demo[0]["tables"] == tables


def test_custom_template_regions_are_labeled_with_their_names(demo):
    Deck().render_template(MIXED)
    assert demo[0]["text"] == ["title (mixed template)", "long_side_note"]
    assert demo[0]["alts"] == ["Sample image: my_plot"]
    assert demo[0]["tables"] == ["peak_table"]


def test_copied_template_shows_its_options(demo):
    source = Deck()
    source.add_slide("image_text", title="T", text="Words", image=Image.new("RGB", (40, 30)))
    template = SlideTemplate.from_slide(source)
    Deck().render_template(template)
    assert demo[0]["text"] == ["text", "text_2"]  # the source's title was a plain text box
    assert demo[0]["alts"] == ["Sample image: image"]


def test_sample_images_fill_their_slots(demo):
    Deck().render_template("image")
    # The slot of a slide with a title and a takeaway, as the demo has.
    slot = Deck().add_slide("image", title="T", takeaway="C")._boxes[0]
    width, height = demo[0]["pictures"][0][2:]
    assert width == pytest.approx(slot.width, rel=0.002)  # to the sample's pixels
    assert height == pytest.approx(slot.height, rel=0.002)


def test_no_argument_means_every_template_of_the_deck(demo):
    deck = Deck(slide_templates=[MIXED])
    assert len(deck.render_template()) == 7
    assert demo[-1]["text"][0] == "title (mixed template)"


def test_templates_can_be_given_by_number_name_or_object_in_a_list(demo):
    images = Deck(slide_templates=[MIXED]).render_template([1, "text", MIXED], width=120)
    assert [im.width for im in images] == [120] * 3
    assert [d["text"][0] for d in demo] == ["title (title template)", "title (text template)", "title (mixed template)"]


def test_unknown_template_fails_before_making_anything():
    deck = Deck()
    with pytest.raises(ValueError, match="Unknown slide template"):
        deck.render_template(["text", "nope"])
    assert len(deck.prs.slides) == 0


def _saved(deck):
    buf = io.BytesIO()
    deck.prs.save(buf)
    buf.seek(0)
    return Presentation(buf)


def test_deck_is_left_as_it_was(demo):
    deck = Deck(slide_templates=[MIXED])
    kept = deck.add_slide("text", title="Kept", text="Body")
    deck.render_template()
    assert deck.slides == [kept]
    assert len(deck.prs.slides) == 1
    saved = _saved(deck)
    assert len(saved.slides) == 1
    assert any(s.has_text_frame and s.text_frame.text == "Kept" for s in saved.slides[0].shapes)
    # No sample image is carried along in the file.
    assert not any(part.partname.startswith("/ppt/media") for part in saved.part.package.iter_parts())
    # Later slides are as if the demo never happened.
    assert deck.add_slide("text", title="Next").slide_template == "text"
    assert len(_saved(deck).slides) == 2


def test_deck_is_left_as_it_was_when_rendering_fails(monkeypatch):
    def fail(*args, **kwargs):
        raise RuntimeError("no renderer")

    monkeypatch.setattr(unideck.deck, "render_slides", fail)
    deck = Deck()
    with pytest.raises(RuntimeError):
        deck.render_template("image")
    assert deck.slides == [] and len(deck.prs.slides) == 0


def test_layout_without_a_placeholder_leaves_that_object_out(demo, tmp_path):
    # A PowerPoint template whose title layout has no subtitle placeholder.
    prs = Presentation()
    layout = prs.slide_layouts[0]
    for ph in list(layout.placeholders):
        if ph.placeholder_format.idx == 1:
            ph._element.getparent().remove(ph._element)
    path = tmp_path / "brand.pptx"
    prs.save(path)
    Deck(template=path, title_layout=0).render_template("title")
    assert demo[0]["text"] == ["title (title template)"]


def test_placeholders_setting_is_kept_for_real_slides(demo):
    deck = Deck(placeholders=True)
    deck.render_template("image")
    assert deck.placeholders is True
    assert deck.add_slide("image")._prompts is not None


def test_no_overflow_warning_for_a_label_in_a_tiny_region(demo):
    tiny = SlideTemplate("tiny", [TextBox("a_rather_long_option_name", 0, 0, 0.02, 0.02, size=40)], gap=0)
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        Deck().render_template(tiny)


def test_sample_image_takes_the_shape_of_its_slot():
    assert sample_image("x", (4, 2)).size == (800, 400)
    assert sample_image("x", (1, 2)).size == (400, 800)
    assert sample_image("a_very_long_name_in_a_very_narrow_slot", (1, 40)).size == (20, 800)


def test_show_template_tiles_many_and_shows_one_alone(demo, monkeypatch):
    shown = []
    monkeypatch.setattr(unideck.deck, "show_image", shown.append)
    deck = Deck()
    deck.show_template("text")
    assert shown[-1].width == 960
    deck.show_template(columns=2)
    assert shown[-1].width == 2 * 480 + 3 * 12
    with pytest.raises(ValueError, match="No slide templates"):
        deck.show_template([])


def test_both_engines_render_real_pictures():
    from unideck.render import find_soffice

    engines = ["builtin"] + (["libreoffice"] if find_soffice() else [])
    for engine in engines:
        image = Deck(slide_templates=[MIXED]).render_template("mixed", width=320, engine=engine)[0]
        assert image.size == (320, 180)
        assert len(image.convert("L").getcolors()) > 2  # more than a blank slide


def test_help_lists_the_methods(capsys):
    Deck().help()
    out = capsys.readouterr().out
    assert "render_template" in out and "show_template" in out
    Deck().help("show_template")
    assert "labeled" in capsys.readouterr().out
