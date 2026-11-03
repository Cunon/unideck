import io
from pathlib import Path

import pytest
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Inches

from unideck import Deck, ImageSlot, SlideTemplate, TextBox

EXAMPLES = Path(__file__).resolve().parent.parent / "examples"
TEMPLATE = EXAMPLES / "template_presentation_251229.pptx"


def _png(color="green", size=(300, 200)):
    buf = io.BytesIO()
    Image.new("RGB", size, color).save(buf, "PNG")
    buf.seek(0)
    return buf


@pytest.fixture
def source(tmp_path):
    """A 4:3 deck in python-pptx's default theme: a title and content slide
    with a styled shape, a picture with a rounded frame, a linked text box,
    a group and a chart, and a second slide with only shapes."""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])  # Title and Content
    slide.shapes.title.text = "Original title"
    slide.placeholders[1].text_frame.text = "Body"
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(7), Inches(10), Inches(0.5))
    band.name = "Band"
    label = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6), Inches(5.5), Inches(3), Inches(1))
    label.text, label.name = "Label", "Label"
    photo = slide.shapes.add_picture(_png(), Inches(0.5), Inches(4.5), Inches(3), Inches(2))
    photo.name = "Photo"
    photo._element.spPr.prstGeom.set("prst", "roundRect")
    box = slide.shapes.add_textbox(Inches(4), Inches(6.5), Inches(2), Inches(0.4))
    run = box.text_frame.paragraphs[0].add_run()
    run.text, box.name = "link", "Link"
    run.hyperlink.address = "https://example.org"
    group = slide.shapes.add_group_shape()
    group.shapes.add_shape(MSO_SHAPE.OVAL, Inches(4), Inches(5), Inches(0.5), Inches(0.5))
    frame = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.4), Inches(4.4), Inches(3.2), Inches(0.2))
    frame.name = "Over the photo"
    data = CategoryChartData()
    data.categories = ["a", "b"]
    data.add_series("s", (1, 2))
    slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6.5), Inches(1.5), Inches(3), Inches(2), data).name = "Chart"

    shapes_only = prs.slides.add_slide(prs.slide_layouts[6])  # Blank
    shapes_only.shapes.add_shape(MSO_SHAPE.OVAL, 0, 0, Inches(1), Inches(1)).name = "Dot"
    path = tmp_path / "source.pptx"
    prs.save(path)
    return path


def _template(source, **options):
    with pytest.warns(UserWarning, match="'Chart'"):
        return SlideTemplate.from_slide(source, 0, **options)


def _shape(slide, name):
    return next(s for s in slide.shapes if s.name == name)


def test_options_come_from_the_slides_pictures_and_text(source):
    template = _template(source)
    assert template.name == "source_0"
    assert [(r.name, type(r)) for r in template.regions] == [
        ("text", TextBox), ("image", ImageSlot), ("text_2", TextBox), ("text_3", TextBox)]
    image = template.regions[1]
    assert (image.left, image.top, image.width, image.height) == pytest.approx((0.05, 0.6, 0.3, 4 / 15))
    assert template._copy.title
    assert "from_slide('" in repr(template) and "name='source_0'" in repr(template)


def test_copied_slide_looks_like_the_original(source):
    template = _template(source)
    deck = Deck(slide_templates=[template])
    slide = deck.add_slide(template.name, title="New", text="Words", image=_png("red"), text_2="Tag")
    sld = slide.pptx._element
    assert sld.get("showMasterSp") == "0"
    assert sld.find(".//{*}bg") is not None
    xml = slide.pptx.part.blob.decode()
    assert "schemeClr" not in xml and "+mn-lt" not in xml and "+mj-lt" not in xml
    assert "<p:style>" not in xml  # theme style references written out
    names = [s.name for s in slide.shapes]
    assert {"Band", "Label", "Over the photo", "Group 7"} <= set(names)
    assert "Chart" not in names and "Link" not in names  # skipped, and an unfilled text option
    assert slide.shapes.title.text == "New"
    assert _shape(slide, "Label").text_frame.text == "Tag"
    assert len({s.shape_id for s in slide.shapes}) == len(names)


def test_picture_keeps_the_originals_frame_and_stacking(source):
    template = _template(source)
    deck = Deck(slide_templates=[template], widescreen=False)  # the source's 4:3, so nothing is scaled
    slide = deck.add_slide(template.name)
    assert slide.pictures == {"image": None}
    slide.set_image(image=_png("red", (100, 100)))
    picture = slide.pictures["image"]
    assert picture._element.spPr.prstGeom.get("prst") == "roundRect"
    shapes = list(slide.shapes)
    assert shapes.index(picture) < [s.name for s in shapes].index("Over the photo")
    # Square in the 3 x 2 in slot: fitted and centered.
    assert (picture.width, picture.height) == (Inches(2), Inches(2))
    assert picture.left == Inches(1)


def test_scaled_to_the_decks_slide_size(source):
    template = _template(source)
    deck = Deck(slide_templates=[template])  # 16:9, 13.33 x 7.5 in, from 10 x 7.5 in
    slide = deck.add_slide(template.name)
    band = _shape(slide, "Band")
    assert band.width == deck.prs.slide_width and band.top == Inches(7)


def test_text_is_styled_as_on_the_original_and_can_change(source):
    template = _template(source)
    deck = Deck(slide_templates=[template])
    slide = deck.add_slide(template.name, text=["One", ["two"]], text_2="Tag")
    body = slide.pptx.shapes[[s.name for s in slide.shapes].index("Content Placeholder 2")]
    assert not body.is_placeholder
    assert body.text_frame._txBody.find(".//{*}lstStyle/{*}lvl1pPr/{*}buChar") is not None
    assert [p.level for p in body.text_frame.paragraphs] == [0, 1]
    slide.set_text(text_2="Changed", text=None)
    assert _shape(slide, "Label").text_frame.text == "Changed"
    assert "Content Placeholder 2" not in [s.name for s in slide.shapes]
    slide.set_text(text="Back")
    names = [s.name for s in slide.shapes]
    assert names.index("Content Placeholder 2") < names.index("Band")  # where it was


def test_names_rename_keep_and_add_options(source):
    template = _template(source, name="mine", names={"Label": "tag", "Link": None, "Band": "footer", "Photo": None})
    assert template.name == "mine"
    assert [r.name for r in template.regions] == ["text", "tag", "footer"]
    deck = Deck(slide_templates=[template])
    slide = deck.add_slide("mine", footer="Page 1")
    assert _shape(slide, "Band").text_frame.text == "Page 1"
    assert _shape(slide, "Link").text_frame.text == "link"
    assert _shape(slide, "Photo").shape_type == MSO_SHAPE_TYPE.PICTURE
    links = [r for r in slide.pptx.part.rels.values() if r.is_external]
    assert [r.target_ref for r in links] == ["https://example.org"]


@pytest.mark.parametrize("names, error", [
    ({"Nope": "x"}, "No shape named 'Nope'"),
    ({"Label": "notes"}, "can't be an option name"),
    ({"Label": "a", "Link": "a"}, "Two shapes would both be option 'a'"),
    ({"Group 7": "x"}, "neither a picture nor text"),
    ({"Photo": "title"}, "can't be the title"),
])
def test_names_are_checked(source, names, error):
    with pytest.raises(ValueError, match=error):
        SlideTemplate.from_slide(source, 0, names=names)


def test_slide_choice_and_sources(source):
    with pytest.raises(IndexError, match="has 2 slide"):
        SlideTemplate.from_slide(source, 2)
    with pytest.raises(TypeError):
        SlideTemplate.from_slide(source, "0")
    with pytest.raises(ValueError, match="no pictures or text"):
        SlideTemplate.from_slide(source, -1)
    with pytest.warns(UserWarning):
        template = SlideTemplate.from_slide(Presentation(source), 0)
    assert template.name == "slide_0" and "<presentation>" in repr(template)
    with open(source, "rb") as f, pytest.warns(UserWarning):
        assert len(SlideTemplate.from_slide(f, 0).regions) == 4


def test_template_without_a_title_takes_no_title(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_textbox(0, 0, Inches(2), Inches(1)).text_frame.text = "Note"
    prs.save(tmp_path / "plain.pptx")
    template = SlideTemplate.from_slide(tmp_path / "plain.pptx")
    deck = Deck(slide_templates=[template])
    with pytest.raises(TypeError, match="title"):
        deck.add_slide(template.name, title="No room")
    assert deck.add_slide(template.name, text="Fine").shapes[0].text_frame.text == "Fine"


def test_copies_a_template_slide_with_its_master(tmp_path):
    template = SlideTemplate.from_slide(EXAMPLES / "engine_review.pptx", 2)
    assert [r.name for r in template.regions] == ["image", "text"]
    deck = Deck(slide_templates=[template])  # no template: the master's look comes with the copy
    first = deck.add_slide(template.name, title="One", image=_png(), text=["a", "b"])
    second = deck.add_slide(template.name, title="Two", image=_png("blue"))

    def logo_parts(slide):
        return [slide.pptx.part.related_part(s._element.blipFill.blip.rEmbed) for s in slide.shapes
                if s.shape_type == MSO_SHAPE_TYPE.PICTURE and s not in slide.pictures.values()]

    assert logo_parts(first) and logo_parts(first) == logo_parts(second)  # the master's logo, stored once
    deck.save(tmp_path / "out.pptx")
    assert len(Presentation(tmp_path / "out.pptx").slides) == 2
    assert first.slide_template == template.name


def test_copy_from_a_deck_onto_a_template(tmp_path):
    deck = Deck()
    deck.add_slide("image_text", title="Made here", image=_png(), text=["x"])
    template = SlideTemplate.from_slide(deck, 0, name="again")
    # unideck's own title is a text box, not a placeholder, so it's an option like any text.
    assert [r.name for r in template.regions] == ["text", "image", "text_2"] and not template._copy.title
    other = Deck(template=TEMPLATE, slide_templates=[template])
    slide = other.add_slide("again", text="Heading", image=_png("red"), text_2="y")
    assert slide.pictures["image"] is not None
    other.save(tmp_path / "again.pptx")


def test_help_describes_a_copied_template(source, capsys):
    template = _template(source)
    deck = Deck(slide_templates=[template])
    deck.help(template.name)
    out = capsys.readouterr().out
    assert "Copied from slide 0" in out and "Image slot 0" in out and "styled as on the original" in out
