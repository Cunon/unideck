import warnings

import pytest
from PIL import Image
from pptx.oxml.ns import qn

from unideck import Deck, ImageShape, ImageSlot, SlideTemplate, TextBox, TextBoxShape, TextOverflowWarning
from unideck.draw import _dashed


def _picture(color="steelblue"):
    return Image.new("RGB", (60, 40), color)


def _ln(shape):
    return shape._element.spPr.find(qn("a:ln"))


def test_text_boxes_and_images_list_the_slides_options():
    deck = Deck()
    slide = deck.add_slide("image_text", image=_picture(), title="EGT", text="Stable")
    assert list(slide.text_boxes) == ["title", "text", "takeaway"]
    assert all(isinstance(tb, TextBoxShape) for tb in slide.text_boxes.values())
    assert list(slide.images) == ["image"] and isinstance(slide.images["image"], ImageShape)
    assert slide.images["image"].name == "image" and slide.images["image"].slot == 0
    assert slide.text_boxes["text"].text == "Stable"
    assert slide.images["image"].shape is slide.pictures["image"]

    pair = deck.add_slide("two_images", left_image=_picture())
    takeaway = pair.text_boxes["takeaway"]
    assert takeaway.name == "takeaway" and takeaway.shape is None and takeaway.font is None
    assert repr(takeaway) == "TextBoxShape('takeaway', empty)"
    assert list(pair.images) == ["left_image", "right_image"] and pair.images["right_image"].slot == 1
    assert pair.images["right_image"].shape is None and repr(pair.images["right_image"]) == "ImageShape('right_image', empty)"


def test_text_box_attributes_read_and_change_the_shape():
    deck = Deck()
    slide = deck.add_slide("text", title="T", text="- Peak **718 °C**\n  - engine C")
    tb = slide.text_boxes["text"]
    assert tb.font == "Calibri" and tb.font_color == "374151" and tb.anchor == "top"
    assert tb.font_size is None and tb.bold is None  # sub-bullets are smaller, and only part is bold

    tb.font, tb.font_size, tb.font_color = "Arial", 20, "#dc2626"
    tb.bold, tb.italic, tb.underline = True, True, True
    tb.align, tb.anchor, tb.fill_color = "center", "middle", "FEF3C7"
    runs = [r for p in tb.shape.text_frame.paragraphs for r in p.runs]
    assert {(r.font.name, r.font.size.pt, str(r.font.color.rgb), r.font.bold) for r in runs} == {
        ("Arial", 20, "DC2626", True)}
    assert tb.formatting == {
        "font": "Arial", "font_size": 20, "font_color": "DC2626", "bold": True, "italic": True,
        "underline": True, "align": "center", "anchor": "middle", "line_spacing": None, "space_before": None,
        "space_after": None, "margin": None, "margin_left": None, "margin_top": None, "margin_right": None,
        "margin_bottom": None, "fill_color": "FEF3C7", "fill_transparency": 0, "border_color": None,
        "border_width": None,
        "border_linestyle": None,
    }
    tb.fill_color = tb.font_color = tb.bold = None
    assert tb.fill_color is None and tb.font_color is None and tb.bold is None
    assert tb.shape.fill.type is not None  # no fill, rather than inherited


def test_borders_on_text_boxes_and_pictures():
    deck = Deck()
    slide = deck.add_slide("image_text", image=_picture(), text="Stable")
    tb, img = slide.text_boxes["text"], slide.images["image"]
    assert tb.border_linestyle is None and img.border_linestyle is None

    tb.border_linestyle = "dash"  # a style alone: 1 pt, in the theme's text color
    assert (tb.border_linestyle, tb.border_width, tb.border_color) == ("dash", 1, "374151")
    assert _ln(tb.shape).find(qn("a:prstDash")).get("val") == "dash"
    tb.border_color, tb.border_width = "DC2626", 2.5
    assert (tb.border_linestyle, tb.border_width, tb.border_color) == ("dash", 2.5, "DC2626")

    img.border_width = 3  # a width alone: solid
    assert (img.border_linestyle, img.border_width, img.border_color) == ("solid", 3, "374151")
    img.border_linestyle = "long_dash_dot_dot"
    assert img.border_linestyle == "long_dash_dot_dot"

    tb.border_linestyle = None
    assert tb.border_linestyle is tb.border_color is tb.border_width is None
    assert _ln(tb.shape).find(qn("a:noFill")) is not None


def test_reading_changes_nothing():
    from lxml import etree

    deck = Deck()
    slide = deck.add_slide("image_text", image=_picture(), title="T", text=["a", ["b"]])
    before = etree.tostring(slide.pptx._element)
    for view in [*slide.text_boxes.values(), *slide.images.values()]:
        repr(view), view.formatting, view.left, view.top, view.width, view.height
    assert etree.tostring(slide.pptx._element) == before


def test_margins_and_spacing():
    deck = Deck()
    slide = deck.add_slide("text", text=["one", "two", ["three"]])
    tb = slide.text_boxes["text"]
    body = tb.shape.text_frame._txBody.bodyPr
    assert tb.margin is None and tb.line_spacing is None and tb.space_after is None

    tb.margin = 0.25
    assert {body.get(k) for k in ("lIns", "tIns", "rIns", "bIns")} == {"228600"}
    assert "margin=0.25" in repr(tb) and "margin_left" not in repr(tb)  # the sides are implied
    tb.margin_left = 0.5
    assert "margin_left=0.5" in repr(tb) and "margin_top=0.25" in repr(tb)
    assert (tb.margin, tb.margin_left, tb.margin_top) == (None, 0.5, 0.25)  # sides differ now
    tb.margin = None
    assert "lIns" not in body.attrib and tb.margin_left is None

    tb.line_spacing, tb.space_before, tb.space_after = 1.5, 3, 6.5
    assert (tb.line_spacing, tb.space_before, tb.space_after) == (1.5, 3, 6.5)
    paragraphs = tb.shape.text_frame.paragraphs
    assert {(p.line_spacing, p.space_after.pt) for p in paragraphs} == {(1.5, 6.5)}
    tb.line_spacing = 2  # a whole number is a multiple too
    assert tb.line_spacing == 2.0 and tb.shape.text_frame.paragraphs[0].line_spacing == 2.0
    tb.space_after = None
    assert tb.space_after is None and paragraphs[0]._p.pPr.find(qn("a:spcAft")) is None

    slide.set_text(text="new")  # kept for new text, as all formatting is
    assert (tb.line_spacing, tb.space_before) == (2.0, 3)

    with pytest.raises(ValueError, match="margin must be a number of inches, 0 or more"):
        tb.margin = -1
    with pytest.raises(ValueError, match="positive multiple of single spacing"):
        tb.line_spacing = 0


def test_more_spacing_is_checked_for_overflow_again():
    deck = Deck()
    tb = deck.add_slide("image_text", text=[f"Point {i}" for i in range(6)]).text_boxes["text"]
    with pytest.warns(TextOverflowWarning):
        tb.space_after = 60


def test_fit_contain_cover_and_stretch():
    deck = Deck()
    slide = deck.add_slide("image", image=Image.new("RGB", (400, 100)))  # wider than the slot
    img = slide.images["image"]
    box = slide._boxes[0]
    assert img.fit == "contain" and img.formatting["fit"] == "contain" and "fit" not in repr(img)
    pic = img.shape
    assert pic.width == box.width and pic.height < box.height and pic.crop_left == 0

    img.fit = "cover"
    assert (pic.left, pic.top, pic.width, pic.height) == (box.left, box.top, box.width, box.height)
    assert pic.crop_top == pic.crop_bottom == 0
    assert pic.crop_left == pytest.approx(pic.crop_right) and pic.crop_left > 0.1
    assert "fit='cover'" in repr(img)

    img.fit = "stretch"
    assert (pic.width, pic.height) == (box.width, box.height)
    assert pic._element.blipFill.find(qn("a:srcRect")) is None  # the crop is gone

    slide.set_image(image=Image.new("RGB", (100, 400)))  # the slot keeps its fit
    assert img.fit == "stretch" and (img.shape.width, img.shape.height) == (box.width, box.height)
    img.fit = None
    assert img.fit == "contain" and img.shape.height == box.height and img.shape.width < box.width

    pair = deck.add_slide("two_images")
    pair.images["right_image"].fit = "cover"  # set on an empty slot, for the picture that fills it
    pair.set_image(right_image=Image.new("RGB", (400, 100)))
    assert pair.images["right_image"].shape.crop_left > 0.1

    with pytest.raises(ValueError, match="fit must be one of"):
        img.fit = "fill"


def test_alt_text_belongs_to_the_picture():
    deck = Deck()
    slide = deck.add_slide("two_images", left_image=_picture())
    left, right = slide.images.values()
    assert left.alt_text is None
    left.alt_text = "EGT of engine A"
    assert left.alt_text == "EGT of engine A" and left.shape._element.nvPicPr.cNvPr.get("descr") == "EGT of engine A"
    assert "alt_text" not in left.formatting

    slide.set_image(left_image=_picture("seagreen"))  # a new picture: not described as the old one was
    assert left.alt_text is None
    slide.set_image(left_image=_picture(), alt_text="EGT of engine B")
    assert left.alt_text == "EGT of engine B"
    left.alt_text = None
    assert "descr" not in left.shape._element.nvPicPr.cNvPr.attrib
    slide.set_image(left_image=_picture(), right_image=_picture(), alt_text={"right_image": "EGT of engine C"})
    assert left.alt_text is None and right.alt_text == "EGT of engine C"
    slide.set_image(right_image=None)

    with pytest.raises(ValueError, match="empty"):
        right.alt_text = "nothing here"
    with pytest.raises(TypeError, match="alt_text must be a string"):
        slide.set_image(right_image=_picture(), alt_text=3)
    with pytest.raises(TypeError, match="one string, but 2 images"):
        slide.set_image(left_image=_picture(), right_image=_picture(), alt_text="both")
    with pytest.raises(ValueError, match="no image was given for it"):
        slide.set_image(left_image=_picture(), alt_text={"right_image": "nothing here"})


def test_text_boxes_move_and_resize():
    from pptx.util import Inches

    deck = Deck()
    slide = deck.add_slide("image_text", image=_picture(), title="EGT", text="Stable")
    tb = slide.text_boxes["text"]
    assert tb.left > 6 and tb.width > 3 and "left" not in tb.formatting and "left" not in repr(tb)

    tb.left, tb.top, tb.width, tb.height = 1, 5.5, 11.333, 1.25
    shape = tb.shape
    assert (shape.left, shape.top, shape.width, shape.height) == (
        Inches(1), Inches(5.5), int(Inches(11.333)), Inches(1.25))
    assert (tb.left, tb.top, tb.width, tb.height) == (1, 5.5, 11.333, 1.25)

    slide.set_text(text="Rewritten")  # the new box goes where the old one was moved to
    assert tb.shape is not shape and (tb.left, tb.top, tb.width, tb.height) == (1, 5.5, 11.333, 1.25)

    with pytest.raises(ValueError, match="width must be a positive number of inches"):
        tb.width = 0
    with pytest.raises(ValueError, match="left must be a number of inches"):
        tb.left = None


def test_narrower_text_is_checked_for_overflow_again():
    deck = Deck()
    tb = deck.add_slide("text", text=[f"Point {i}: some words" for i in range(5)]).text_boxes["text"]
    with pytest.warns(TextOverflowWarning):
        tb.width = 1


def test_image_slots_move_and_resize():
    from pptx.util import Inches

    deck = Deck()
    slide = deck.add_slide("two_images", left_image=Image.new("RGB", (400, 200)))
    img, empty = slide.images.values()
    assert img.width == pytest.approx(slide._boxes[0].width / 914400, abs=1e-3) and img.shape.height < Inches(img.height)

    img.width, img.height, img.left, img.top = 4, 4, 1, 2  # a square slot: the picture fits inside it
    pic = img.shape
    assert (pic.width, pic.left) == (Inches(4), Inches(1)) and pic.height == Inches(2)
    assert pic.top == Inches(3)  # centered top to bottom
    img.fit = "stretch"
    assert (pic.width, pic.height) == (Inches(4), Inches(4))

    empty.left, empty.width = 7, 2  # moved while empty: for the picture that fills it
    slide.set_image(right_image=Image.new("RGB", (100, 100)))
    assert (empty.shape.left, empty.shape.width) == (Inches(7), Inches(2))
    assert "width" not in empty.formatting


def test_crop_is_cut_before_fitting():
    from pptx.util import Inches

    deck = Deck()
    slide = deck.add_slide("image", image=Image.new("RGB", (400, 100)))
    img = slide.images["image"]
    img.width, img.height = 8, 4
    assert img.crop_left == 0 and "crop" not in repr(img)

    img.crop_left = 0.5  # 200 x 100 left: a 2:1 picture filling the slot's width
    pic = img.shape
    assert (pic.width, pic.height) == (Inches(8), Inches(4)) and pic.crop_left == 0.5 and pic.crop_right == 0
    assert img.formatting["crop_left"] == 0.5 and "crop_left=0.5" in repr(img)

    img.fit = "cover"  # 2:1 already: nothing more to cut
    assert pic.crop_left == pytest.approx(0.5) and pic.crop_top == pytest.approx(0)
    img.crop_left = 0
    assert pic.crop_left == pytest.approx(0.25) and pic.crop_right == pytest.approx(0.25)  # 4:1 into 2:1
    img.crop_top, img.crop_bottom = 0.1, 0.2
    assert (img.crop_top, img.crop_bottom) == (0.1, 0.2)

    slide.set_image(image=Image.new("RGB", (400, 100)))  # the slot keeps its crop
    assert img.shape.crop_top == pytest.approx(0.1, abs=0.02) and img.crop_bottom == 0.2

    img.crop_top = img.crop_bottom = None
    assert (img.crop_top, img.crop_bottom) == (0, 0)
    img.crop_right = 0.6
    with pytest.raises(ValueError, match="would leave nothing"):
        img.crop_left = 0.4
    with pytest.raises(ValueError, match="fraction of the image"):
        img.crop_top = 1


def test_fill_transparency():
    deck = Deck()
    slide = deck.add_slide("text", text="Stable")
    tb = slide.text_boxes["text"]
    assert tb.fill_transparency is None  # no fill to see through
    with pytest.raises(ValueError, match="set fill_color first"):
        tb.fill_transparency = 0.5
    assert "fill_transparency" not in tb._formats  # refused, so not kept for new text either

    tb.fill_color = "1E3A8A"
    assert tb.fill_transparency == 0 and "fill_transparency" not in repr(tb)
    tb.fill_transparency = 0.75
    alpha = tb.shape._element.spPr.find(f"{qn('a:solidFill')}/{qn('a:srgbClr')}/{qn('a:alpha')}")
    assert alpha.get("val") == "25000" and tb.fill_transparency == 0.75 and "fill_transparency=0.75" in repr(tb)

    tb.fill_color = "DC2626"  # a new color keeps the transparency
    assert (tb.fill_color, tb.fill_transparency) == ("DC2626", 0.75)
    slide.set_text(text="New")  # and so does new text, whatever order they were set in
    assert (tb.fill_color, tb.fill_transparency) == ("DC2626", 0.75)
    tb.fill_transparency = None
    assert tb.fill_transparency == 0

    tb.fill_transparency = 0.5
    tb.fill_color = None  # no fill: its transparency goes too
    assert tb.fill_transparency is None and "fill_transparency" not in tb._formats
    slide.set_text(text="Newer")
    assert tb.fill_color is None

    # Set before there's text: waits for the text, and applies if there's a fill by then.
    pair = deck.add_slide("text")
    caption = pair.text_boxes["text"]
    caption.fill_transparency = 0.5
    caption.fill_color = "FEF3C7"
    pair.set_text(text="C")
    assert (caption.fill_color, caption.fill_transparency) == ("FEF3C7", 0.5)

    with pytest.raises(ValueError, match="fraction from 0"):
        tb.fill_transparency = 1.5


def test_picture_transparency():
    deck = Deck()
    slide = deck.add_slide("two_images", left_image=_picture())
    img, empty = slide.images.values()
    assert img.transparency == 0 and empty.transparency is None and "transparency" not in repr(img)
    img.transparency = 0.6
    amount = img.shape._element.blipFill.blip.find(qn("a:alphaModFix"))
    assert amount.get("amt") == "40000" and img.transparency == 0.6 and img.formatting["transparency"] == 0.6

    slide.set_image(left_image=_picture("seagreen"))  # the slot keeps it, like the border
    assert img.transparency == 0.6
    empty.transparency = 0.25  # set on an empty slot, for the picture that fills it
    slide.set_image(right_image=_picture())
    assert empty.transparency == 0.25
    img.transparency = 0
    assert img.shape._element.blipFill.blip.find(qn("a:alphaModFix")) is None


def test_builtin_renderer_draws_see_through_fills_and_pictures():
    deck = Deck()
    slide = deck.add_slide("image_text", image=Image.new("RGB", (60, 40), "black"), text="x")
    tb, img = slide.text_boxes["text"], slide.images["image"]
    tb.fill_color = "000000"

    def middle(shape):
        image = slide.render(engine="builtin")
        scale = image.width / deck.prs.slide_width
        return image.convert("L").getpixel((int((shape.left + shape.width / 2) * scale),
                                            int((shape.top + shape.height / 4) * scale)))

    assert middle(tb.shape) < 10 and middle(img.shape) < 10
    tb.fill_transparency = img.transparency = 0.75  # mostly the white slide shows through
    assert 170 < middle(tb.shape) < 210 and 170 < middle(img.shape) < 210


def test_bad_values_are_refused():
    deck = Deck()
    tb = deck.add_slide("text", text="x").text_boxes["text"]
    with pytest.raises(ValueError, match="TextBoxShape font_color must be a hex string"):
        tb.font_color = "red"
    with pytest.raises(ValueError, match="border_linestyle must be one of .*'long_dash'"):
        tb.border_linestyle = "dashed"
    with pytest.raises(ValueError, match="border_width must be a positive number"):
        tb.border_width = 0
    with pytest.raises(ValueError, match="font_size"):
        tb.font_size = -3
    with pytest.raises(ValueError, match="align must be one of"):
        tb.align = "justify"
    assert tb.border_linestyle is None and "border_linestyle" not in tb._formats


def test_formatting_carries_over_to_new_text_and_pictures():
    deck = Deck()
    slide = deck.add_slide("image_text", image=_picture(), title="EGT", text="Stable")
    tb, img = slide.text_boxes["text"], slide.images["image"]
    tb.font_size, tb.border_linestyle = 24, "dot"
    img.border_color = "DC2626"

    slide.set_text(text=["new", ["bullets"]])
    assert tb.text == "new\nbullets" and tb.font_size == 24 and tb.border_linestyle == "dot"
    slide.set_image(image=_picture("seagreen"))
    assert img.shape is slide.pictures["image"] and img.border_color == "DC2626"

    # Set on an option with no text yet: applied when text arrives.
    pair = deck.add_slide("two_images", title="T")
    pair.text_boxes["takeaway"].italic = True
    pair.images["right_image"].border_width = 2
    pair.set_text(takeaway="K")
    pair.set_image(right_image=_picture())
    assert pair.text_boxes["takeaway"].italic is True and pair.text_boxes["title"].italic is None
    assert pair.images["right_image"].border_width == 2 and pair.images["left_image"].border_width is None


def test_works_on_custom_and_copied_slides(tmp_path):
    template = SlideTemplate("two_up", [ImageSlot("a", 0, 0, 0.5, 1), TextBox("note", 0.5, 0, 0.5, 1)])
    deck = Deck()
    slide = deck.add_slide(template, a=_picture(), note="Same scale")
    assert list(slide.text_boxes) == ["title", "note"] and list(slide.images) == ["a"]
    assert slide.text_boxes["title"].text is None
    slide.text_boxes["note"].border_linestyle = "square_dot"
    slide.images["a"].border_linestyle = "dash_dot"
    path = tmp_path / "deck.pptx"
    deck.save(path)

    copied = SlideTemplate.from_slide(path, 0)
    other = Deck().add_slide(copied, image=_picture(), text="Copied")
    assert other.images["image"].border_linestyle == "dash_dot"  # the original picture's outline is kept
    other.images["image"].border_linestyle = "solid"
    other.set_image(image=_picture("seagreen"))
    assert other.images["image"].border_linestyle == "solid"


def test_bigger_text_is_checked_for_overflow_again():
    deck = Deck()
    tb = deck.add_slide("image_text", text="Words that fit at first, " * 6).text_boxes["text"]
    with pytest.warns(TextOverflowWarning):
        tb.font_size = 60
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        tb.font_color = "DC2626"  # doesn't change the size; not checked


def test_builtin_renderer_draws_dashed_borders():
    deck = Deck()
    slide = deck.add_slide("text", text="x")
    tb = slide.text_boxes["text"]
    tb.border_width, tb.border_color = 6, "DC2626"
    solid = slide.render(engine="builtin")
    tb.border_linestyle = "dash"
    dashed = slide.render(engine="builtin")

    def red(image):
        colors = image.convert("RGB").getcolors(1 << 24)
        return sum(n for n, (r, g, b) in colors if r > 180 and g < 90 and b < 90)

    assert 0.3 * red(solid) < red(dashed) < 0.8 * red(solid)


def test_dashes_follow_the_pattern_around_corners():
    assert _dashed([(0, 0), (10, 0)], [4, 3]) == [[(0, 0), (4.0, 0.0)], [(7.0, 0.0), (10, 0)]]
    corner = _dashed([(0, 0), (2, 0), (2, 5)], [4, 1])
    assert corner[0] == [(0, 0), (2, 0), (2.0, 2.0)]  # a dash bends round the corner


def test_slides_kept_by_from_presentation_have_their_shapes(tmp_path):
    from pptx import Presentation
    from pptx.util import Inches

    path = tmp_path / "picture.png"
    _picture().save(path)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[5])  # "Title Only"
    slide.shapes.title.text = "Review"
    slide.shapes.add_picture(str(path), Inches(7), Inches(2), Inches(4))   # right
    slide.shapes.add_picture(str(path), Inches(1), Inches(2), Inches(4))   # left, read first
    note = slide.shapes.add_textbox(Inches(1), Inches(6), Inches(10), Inches(1))
    note.text_frame.text = "Same scale"
    hidden = slide.shapes.add_textbox(Inches(1), Inches(4), Inches(1), Inches(1))
    hidden.text_frame.text = "hidden"
    hidden._element.nvSpPr.cNvPr.set("hidden", "1")
    slide.shapes.add_textbox(Inches(1), Inches(5), Inches(1), Inches(1))  # holds no text

    deck = Deck.from_presentation(prs)
    kept = deck.slides[0]
    assert list(kept.text_boxes) == ["title", "text"]  # named as from_slide names them
    assert kept.text_boxes["text"].shape is not None and kept.text_boxes["text"].text == "Same scale"
    assert list(kept.images) == ["image", "image_2"]  # named as from_slide names them, too
    left, right = kept.images.values()
    assert left.shape.left < right.shape.left and (left.slot, right.slot) == (0, 1)
    assert kept.slots == 0  # still no image slots for set_image

    kept.text_boxes["title"].font_color = "DC2626"
    kept.text_boxes["text"].border_linestyle = "dash"
    right.border_width = 2
    again = deck.slides[0]
    assert again.text_boxes["title"].font_color == "DC2626"
    assert again.text_boxes["text"].border_linestyle == "dash" and again.images["image_2"].border_width == 2
    assert repr(again.images["image"]) == "ImageShape('image')"
    again.images["image"].alt_text = "Left plot"
    pic = again.images["image"].shape
    width, left = pic.width, pic.left
    again.images["image"].crop_left = 0.25  # as PowerPoint's Crop tool: the edge moves in, same scale
    assert pic.left == left + width // 4 and pic.width == pytest.approx(width * 0.75, abs=2)
    assert again.images["image"].crop_left == 0.25
    again.images["image"].crop_left = None
    assert pic.left == pytest.approx(left, abs=2) and pic.width == pytest.approx(width, abs=2)
    again.images["image"].width = 2  # the picture's own width
    assert pic.width == Inches(2)
    assert again.images["image"].alt_text == "Left plot" and again.images["image"].fit is None
    with pytest.raises(ValueError, match="has none"):
        again.images["image"].fit = "cover"

    assert SlideTemplate.from_slide(prs, 0).regions[0].name == "image"  # from_slide names them alike
    made = deck.add_slide("text", text="new")
    assert list(made.text_boxes) == ["title", "text", "takeaway"]  # add_slide's slides keep their template's options
