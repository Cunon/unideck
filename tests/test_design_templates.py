"""Deck(template="x.design.json"): designed layouts as slide templates, named by layout and placeholder."""

import copy
import io
import json
import warnings

import pytest
from PIL import Image
from pptx import Presentation

from unideck import Deck, ImageSlot, SlideTemplate, TableSlot, TextBox
from unideck.designer import design as td
from unideck.shapes import ImageShape, TextBoxShape
from unideck.tables import TableShape


def _png(color="green", size=(300, 200)):
    buf = io.BytesIO()
    Image.new("RGB", size, color).save(buf, "PNG")
    buf.seek(0)
    return buf


def _ph(ph_type, name, x=0.5, y=1.5, w=5.5, h=4.5):
    return {"kind": "placeholder", "ph.type": ph_type, "name": name, "x": x, "y": y, "w": w, "h": h}


TITLE = _ph("title", "Title 1", y=0.3, w=12, h=1)


@pytest.fixture
def design():
    d = td.new_design("Test")
    d["layouts"] += [
        td.new_layout("Two Images", [TITLE, _ph("pic", "Left Image"), _ph("pic", "Right Image", x=7)]),
        td.new_layout("Chart and Table", [TITLE, _ph("chart", "Main Chart"), _ph("tbl", "Data Table", x=7),
                                          _ph("body", "Foot Note", y=6.2, w=12, h=0.8)]),
        td.new_layout("Tag only", [{"kind": "textbox", "name": "Tag", "text": "x", "x": 1, "y": 1, "w": 2, "h": 1}]),
    ]
    return d


def test_design_layouts_become_templates_named_by_layout_and_placeholder(design, tmp_path):
    path = td.save_design(design, tmp_path / "t.design.json")
    before = copy.deepcopy(design)
    with pytest.warns(UserWarning, match="'Tag only' has nothing to fill in"):
        deck = Deck(template=path)
    assert design == before
    # the design's layouts replace the built-ins, numbered in the design's order
    assert deck.slide_templates == {1: "Two Images", 2: "Chart and Table"}
    chart = deck._find_template("Chart and Table")
    kinds = {r.name: type(r) for r in chart.regions}
    assert kinds == {"main_chart": ImageSlot, "data_table": TableSlot, "foot_note": TextBox}
    assert chart._copy.title

    slide = deck.add_slide("chart_and_table", title="EGT", main_chart=_png(), data_table={"a": [1, 2]},
                           foot_note="Batch 7")
    assert slide.slide_template == "Chart and Table"
    assert isinstance(slide.main_chart, ImageShape)
    assert isinstance(slide.data_table, TableShape)
    assert isinstance(slide.foot_note, TextBoxShape) and slide.foot_note is not None
    assert slide.shapes is slide.pptx.shapes  # the python-pptx slide's attributes still come first
    with pytest.raises(AttributeError, match="its options are .*'foot_note'"):
        slide.footnote
    slide.set_text(foot_note="Batch 8")
    texts = [sh.text_frame.text for sh in slide.pptx.shapes if sh.has_text_frame]
    assert "Batch 8" in texts and "EGT" in texts

    pair = deck.add_slide(1, title="Pair", left_image=_png(), right_image=_png("red"))
    assert pair.slide_template == "Two Images" and pair.slots == 2
    assert deck.add_slide("two_images").slide_template == "Two Images"
    deck.save(tmp_path / "deck.pptx")
    assert len(Presentation(tmp_path / "deck.pptx").slides) == 3


def test_a_design_replaces_the_built_ins(design):
    deck = Deck(template=design)  # a dict works as well as a file
    with pytest.raises(ValueError, match="Unknown slide template 'title'; this deck has 1 'Two Images'"):
        deck.add_slide("title", title="Gone")


def test_built_ins_can_stay_beside_a_design(design):
    deck = Deck(template=design, builtin_templates=True)
    # "Two Images" replaces the built-in "two_images" under its number; the rest are added
    assert deck.slide_templates == {1: "title", 2: "image", 3: "Two Images", 4: "image_text", 5: "text",
                                    6: "table", 7: "Chart and Table"}
    assert deck.add_slide("title", title="Still the built-in").slide_template == "title"
    assert deck.add_slide(3, left_image=_png(), right_image=_png()).slide_template == "Two Images"


def test_a_plain_deck_can_go_without_built_ins():
    deck = Deck(builtin_templates=False, slide_templates=[SlideTemplate("Mine", [ImageSlot("photo")])])
    assert deck.slide_templates == {1: "Mine"}


def test_a_design_with_nothing_to_fill_in_keeps_the_built_ins(design):
    design["layouts"] = design["layouts"][2:]  # only "Tag only"
    with pytest.warns(UserWarning, match="nothing to fill in"):
        deck = Deck(template=design, title_layout=0, content_layout=0)  # -- it has no title layout to pick
    assert deck.slide_templates[1] == "title"


def test_add_image_pairs_uses_the_replacement_or_the_built_in(design):
    deck = Deck(template=design)
    pairs = deck.add_image_pairs([_png(), _png(), _png()], titles=["a", "b"])
    assert [s.slide_template for s in pairs] == ["Two Images", "Two Images"]
    # the designed layout has no takeaway, so with takeaways the built-in makes the slides
    assert [s.slide_template for s in deck.add_image_pairs([_png(), _png()], takeaways=["t"])] == ["two_images"]


def test_add_slide_template_matches_names_loosely_and_replace_keeps_the_number():
    deck = Deck()
    mine = SlideTemplate("Image Text", [ImageSlot("photo")])
    with pytest.raises(ValueError, match="already has a slide template named 'image_text'.*replace=True"):
        deck.add_slide_template(mine)
    assert deck.add_slide_template(mine, replace=True) == 4
    assert deck.slide_templates[4] == "Image Text"
    assert deck.add_slide_template(SlideTemplate("Extra", [ImageSlot("photo")])) == 7
    assert deck.add_slide("image_text", photo=_png()).slide_template == "Image Text"


def test_option_names_from_awkward_placeholder_names(design):
    design["layouts"] = [td.new_layout("Odd", [
        TITLE,
        _ph("body", "Caption", y=1.5, h=1), _ph("body", "caption", y=2.6, h=1),
        _ph("body", "Notes", y=3.7, h=1), _ph("body", "2nd box", y=4.8, h=1),
        _ph("body", "class", x=7, y=1.5, h=1), _ph("body", "Title", x=7, y=2.6, h=1),
        _ph("body", "Légende", x=7, y=3.7, h=1),
    ])]
    deck = Deck(template=design)
    names = [r.name for r in deck._find_template("Odd").regions]
    assert sorted(names) == sorted(["caption", "caption_2", "notes_text", "text_2nd_box", "class_text",
                                    "title_text", "légende"])


def test_option_that_a_slide_attribute_shadows_warns(design):
    design["layouts"] = [td.new_layout("Shadowed", [TITLE, _ph("body", "Shapes")])]
    with pytest.warns(UserWarning, match=r"slide\.shapes is taken by the slide itself"):
        deck = Deck(template=design)
    slide = deck.add_slide("Shadowed", shapes="hello")
    assert slide.text_boxes["shapes"].shape.text_frame.text == "hello"


def test_two_layouts_with_one_name(design):
    design["layouts"] = [td.new_layout("Same", [TITLE, _ph("body", "A")]),
                         td.new_layout("Same", [TITLE, _ph("body", "B")])]
    with pytest.warns(UserWarning, match="second one's template is 'Same \\(2\\)'"):
        deck = Deck(template=design)
    assert [r.name for r in deck._find_template("Same").regions] == ["a"]
    assert [r.name for r in deck._find_template("Same (2)").regions] == ["b"]


def test_a_base_file_with_slides_uses_the_designed_sample(tmp_path):
    # the base already has a slide on "Title and Content", with PowerPoint's own shape names
    base = Presentation()
    old = base.slides.add_slide(base.slide_layouts[1])
    old.shapes.title.text = "Old slide"
    old.placeholders[1].text_frame.text = "Old body"
    buf = io.BytesIO()
    base.save(buf)
    design = td.design_from_file(buf.getvalue(), "base.pptx", layouts=["Title and Content"])
    body = next(e for e in design["layouts"][0]["elements"] if e.get("ph.type") in ("body", "obj", None)
                and e["kind"] == "placeholder" and "itle" not in e["name"])
    body["name"] = "Key Points"
    deck = Deck(template=design)
    template = deck._find_template("Title and Content")
    assert [r.name for r in template.regions] == ["key_points"]
    slide = deck.add_slide("Title and Content", title="New", key_points=["one", "two"])
    assert len(deck.slides) == 1 and slide.key_points is not None


def test_from_layouts_on_an_exported_file(design, tmp_path):
    data, _ = td.build_design(dict(design, output={"samples": True, "format": "pptx"}))
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        templates = SlideTemplate.from_layouts(io.BytesIO(data))
    assert [t.name for t in templates] == ["Two Images", "Chart and Table"]
    with pytest.raises(ValueError, match="No slide uses a layout named 'Nope'"):
        SlideTemplate.from_layouts(io.BytesIO(data), layouts=["Nope"])
    deck = Deck()
    for t in templates:
        deck.add_slide_template(t, replace=True)
    assert deck.slide_templates[3] == "Two Images"


def test_empty_table_and_chart_slots_fill_later(design):
    deck = Deck(template=design)
    for placeholders in (False, True):
        slide = deck.add_slide("Chart and Table", title="Later", placeholders=placeholders)
        slide.set_table(data_table={"a": [1, 2]})
        slide.set_image(main_chart=_png("red"))
        assert isinstance(slide.data_table, TableShape) and slide.pictures["main_chart"] is not None


def test_a_placeholder_named_like_add_slides_parameter(design):
    design["layouts"] = [td.new_layout("Odd", [TITLE, _ph("body", "Template")])]
    deck = Deck(template=design)
    assert [r.name for r in deck._find_template("Odd").regions] == ["template_text"]
    assert deck.add_slide("Odd", template_text="x").template_text is not None


def test_help_finds_a_replaced_built_in(design, capsys):
    deck = Deck(template=design, builtin_templates=True)
    for key in (3, "two_images", "Two Images"):
        deck.help(key)
        assert "Slide template 3 or 'Two Images'" in capsys.readouterr().out
    pair = deck.add_image_pairs([_png(), _png()], takeaways=["t"])[0]  # made by the built-in
    pair.help()
    assert "Slide template 'two_images'" in capsys.readouterr().out


# ------------------------------------------------- notes about the base file's slides

def _base_with_slides():
    """A base file with a slide on every layout, its text placeholders filled in."""
    base = Presentation()
    for layout in base.slide_layouts:
        slide = base.slides.add_slide(layout)
        for ph in slide.placeholders:
            if ph.has_text_frame:
                ph.text_frame.text = "Old text"
    buf = io.BytesIO()
    base.save(buf)
    return buf.getvalue()


def _without(layout, *ph_types):
    layout["elements"] = [e for e in layout["elements"] if e.get("ph.type") not in ph_types]


def test_a_deck_template_has_no_notes_about_the_base_files_slides():
    design = td.design_from_file(_base_with_slides(), "base.pptx")
    for layout in design["layouts"]:
        _without(layout, "dt", "ftr", "sldNum", "obj")  # the base slides fill in the content ones
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        deck = Deck(template=design)
    assert not [w for w in caught if "base file" in str(w.message)]
    assert "Two Content" in deck.slide_templates.values()


def test_export_notes_removed_placeholders_once_per_layout_and_only_when_slides_fill_them():
    design = td.design_from_file(_base_with_slides(), "base.pptx", layouts=["Title Slide", "Two Content"])
    for layout in design["layouts"]:
        _without(layout, "dt", "ftr", "sldNum")  # no base slide has these: nothing to say
    two = next(lay for lay in design["layouts"] if lay["name"] == "Two Content")
    copy_of_two = copy.deepcopy(two)
    copy_of_two["name"] = "Two Content copy"
    _without(two, "obj")
    _without(copy_of_two, "obj")  # a copy of the layout has no slides of its own
    design["layouts"].append(copy_of_two)
    _, notes = td.build_design(design)
    removed = [n for n in notes if n.startswith("Removed")]
    assert len(removed) == 1
    assert "“Two Content”" in removed[0] and "Content Placeholder 2" in removed[0] \
        and "Content Placeholder 3" in removed[0] and "1 slide(s)" in removed[0]


# ------------------------------------------------------------- autofit and overflow

LONG = ["a moderately long line of text"] * 5


@pytest.mark.parametrize("autofit, warns", [("shrink", False), ("resize", False), ("none", True)])
def test_a_designed_placeholders_autofit_outranks_the_overflow_warning(autofit, warns):
    from unideck import TextOverflowWarning

    design = td.new_design("Fit")
    design["layouts"] = [td.new_layout("Fit", [TITLE, dict(_ph("body", "Body", y=2, w=6, h=1.5),
                                                           **{"frame.autofit": autofit})])]
    deck = Deck(template=design)
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        slide = deck.add_slide("Fit", title="X", body=LONG[:4])
        slide.set_text(body=LONG)  # checked again when the text changes
    assert any(issubclass(w.category, TextOverflowWarning) for w in caught) is warns
    body_pr = slide.pptx.shapes[1].text_frame._txBody.bodyPr
    if autofit == "shrink":  # shrunk now, rather than when someone edits it in PowerPoint
        assert int(body_pr.find("{*}normAutofit").get("fontScale")) < 100000


def test_a_shrinking_placeholder_still_warns_when_half_size_is_too_big():
    from unideck import TextOverflowWarning

    design = td.new_design("Fit")
    design["layouts"] = [td.new_layout("Fit", [TITLE, dict(_ph("body", "Body", y=2, w=6, h=0.6),
                                                           **{"frame.autofit": "shrink"})])]
    deck = Deck(template=design)
    with pytest.warns(TextOverflowWarning, match="even at 50% size"):
        deck.add_slide("Fit", title="X", body=LONG * 4)


def test_text_that_fits_keeps_the_templates_shrink_setting():
    design = td.new_design("Fit")
    design["layouts"] = [td.new_layout("Fit", [TITLE, dict(_ph("body", "Body", y=2, w=6, h=1.5),
                                                           **{"frame.autofit": "shrink"})])]
    for overflow in ("warn", "shrink"):
        slide = Deck(template=design, overflow=overflow).add_slide("Fit", title="X", body="Short")
        assert slide.pptx.shapes[1].text_frame._txBody.bodyPr.find("{*}normAutofit") is not None


def test_a_copied_text_box_is_still_checked_whatever_its_own_autofit():
    from pptx.util import Inches

    from unideck import TextOverflowWarning

    prs = Presentation()
    box = prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(0.5))
    box.name, box.text_frame.text, box.text_frame.word_wrap = "Note", "x", True  # python-pptx sets spAutoFit
    deck = Deck()
    deck.add_slide_template(SlideTemplate.from_slide(prs, 0, name="Copied", names={"Note": "note"}))
    with pytest.warns(TextOverflowWarning):
        deck.add_slide("Copied", note="lots of words " * 60)
