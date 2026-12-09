import io
import re
import zipfile

import pytest
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

from unideck import Deck, Section
from unideck.sections import P14, SECTIONS_URI


def _saved(deck):
    buf = io.BytesIO()
    deck.save(buf)
    buf.seek(0)
    return buf


def _sections_in(source):
    """[(name, [slide index, ...])] as written in the saved file."""
    prs = Presentation(source)
    position = {s.slide_id: i for i, s in enumerate(prs.slides)}
    lst = prs._element.find(f"{qn('p:extLst')}/{qn('p:ext')}[@uri='{SECTIONS_URI}']/{{{P14}}}sectionLst")
    if lst is None:
        return None
    return [(el.get("name"), [position[int(s.get("id"))] for s in el.iter(f"{{{P14}}}sldId")])
            for el in lst.iter(f"{{{P14}}}section")]


def _text_slides(deck, *titles):
    return [deck.add_slide("text", title=t, text="x") for t in titles]


def test_no_sections_writes_none():
    deck = Deck()
    _text_slides(deck, "a")
    assert deck.sections == []
    assert _sections_in(_saved(deck)) is None


def test_slides_join_the_last_section():
    deck = Deck()
    intro = deck.add_section("Intro")
    _text_slides(deck, "a")
    results = deck.add_section("Results")
    _text_slides(deck, "b", "c")
    appendix = deck.add_section("Appendix")
    assert isinstance(intro, Section)
    assert deck.sections == [intro, results, appendix]
    assert [s.pptx.slide_id for s in results.slides] == [s.pptx.slide_id for s in deck.slides[1:]]
    assert repr(results) == "Section('Results', 2 slides)"
    assert len(appendix) == 0
    assert _sections_in(_saved(deck)) == [("Intro", [0]), ("Results", [1, 2]), ("Appendix", [])]


def test_slides_ahead_of_the_first_section_get_a_default_section():
    deck = Deck()
    _text_slides(deck, "a", "b")
    deck.add_section("Results")
    _text_slides(deck, "c")
    assert _sections_in(_saved(deck)) == [("Default Section", [0, 1]), ("Results", [2])]


def test_start_splits_an_existing_section():
    deck = Deck()
    slides = _text_slides(deck, "a", "b", "c", "d")
    deck.add_section("Back half", start=slides[2])
    deck.add_section("Middle", start=1)
    _text_slides(deck, "e")  # joins the last section
    assert _sections_in(_saved(deck)) == [
        ("Default Section", [0]), ("Middle", [1]), ("Back half", [2, 3, 4])]


def test_start_at_the_first_slide_needs_no_default_section():
    deck = Deck()
    _text_slides(deck, "a", "b")
    deck.add_section("All", start=0)
    assert _sections_in(_saved(deck)) == [("All", [0, 1])]


def test_start_out_of_range():
    deck = Deck()
    _text_slides(deck, "a")
    with pytest.raises(IndexError):
        deck.add_section("x", start=5)


def test_bad_name_changes_nothing():
    deck = Deck()
    _text_slides(deck, "a")
    with pytest.raises(TypeError):
        deck.add_section(3)
    assert deck.sections == []
    assert _sections_in(_saved(deck)) is None


def test_start_at_a_section_start_leaves_it_empty():
    deck = Deck()
    deck.add_section("A")
    _text_slides(deck, "a")
    deck.add_section("B", start=0)
    assert _sections_in(_saved(deck)) == [("A", []), ("B", [0])]


def test_libreoffice_render_of_a_sectioned_deck():
    from unideck.render import find_soffice

    if not find_soffice():
        pytest.skip("LibreOffice isn't installed")
    deck = Deck()
    deck.add_section("A")
    _text_slides(deck, "a")
    deck.add_section("B")
    _text_slides(deck, "b")
    images = deck.render(engine="libreoffice")
    assert len(images) == 2 and all(im.width > 0 for im in images)


def test_rename():
    deck = Deck()
    deck.add_section("Old")
    _text_slides(deck, "a")
    deck.sections[0].name = "New"
    assert _sections_in(_saved(deck)) == [("New", [0])]
    with pytest.raises(TypeError):
        deck.sections[0].name = 3


def test_written_without_deck_save():
    # render() and from_presentation users save the Presentation directly.
    deck = Deck()
    deck.add_section("A")
    _text_slides(deck, "a")
    buf = io.BytesIO()
    deck.prs.save(buf)
    buf.seek(0)
    assert _sections_in(buf) == [("A", [0])]


def test_failed_slide_leaves_sections_alone():
    deck = Deck()
    deck.add_section("A")
    _text_slides(deck, "a")
    with pytest.raises(TypeError, match="into an image"):  # made the slide, then took it out
        deck.add_slide("image_text", title="bad", text="x", image=object())
    assert len(deck.prs.slides) == 1
    _text_slides(deck, "b")
    assert _sections_in(_saved(deck)) == [("A", [0, 1])]


def test_template_preview_slides_leave_no_trace():
    deck = Deck()
    deck.add_section("A")
    _text_slides(deck, "a")
    deck.render_template("image", engine="builtin")
    deck.add_section("B")
    _text_slides(deck, "b")  # may reuse the preview slide's id
    assert _sections_in(_saved(deck)) == [("A", [0]), ("B", [1])]


def test_slides_added_through_python_pptx_join_the_section_before_them():
    deck = Deck()
    deck.add_section("A")
    _text_slides(deck, "a")
    deck.prs.slides.add_slide(deck.prs.slide_layouts[6])
    assert _sections_in(_saved(deck)) == [("A", [0, 1])]


def _sectioned_file():
    deck = Deck()
    deck.add_section("Intro")
    _text_slides(deck, "a")
    deck.add_section("Body")
    _text_slides(deck, "b", "c")
    return _saved(deck)


def test_from_presentation_keeps_and_extends_sections():
    source = _sectioned_file()
    ids = re.findall(r'section name="[^"]+" id="(\{[0-9A-F-]+\})"',
                     zipfile.ZipFile(source).read("ppt/presentation.xml").decode())
    source.seek(0)
    deck = Deck.from_presentation(Presentation(source))
    assert [s.name for s in deck.sections] == ["Intro", "Body"]
    assert [s._id for s in deck.sections] == ids  # PowerPoint's ids are kept
    _text_slides(deck, "d")
    deck.add_section("New")
    _text_slides(deck, "e")
    assert _sections_in(_saved(deck)) == [("Intro", [0]), ("Body", [1, 2, 3]), ("New", [4])]


def test_template_sections_go_with_its_slides():
    deck = Deck(template=_sectioned_file())
    assert deck.sections == []
    _text_slides(deck, "a")
    assert _sections_in(_saved(deck)) is None
    dropped = Deck.from_presentation(Presentation(_sectioned_file()), keep_slides=False)
    assert dropped.sections == []


def test_other_extensions_are_kept():
    prs = Presentation()
    ext_lst = etree.SubElement(prs._element, qn("p:extLst"))
    etree.SubElement(ext_lst, qn("p:ext"), uri="{OTHER}")
    deck = Deck.from_presentation(prs)
    deck.add_section("A")
    _text_slides(deck, "a")
    saved = Presentation(_saved(deck))
    uris = [e.get("uri") for e in saved._element.find(qn("p:extLst"))]
    assert uris == [SECTIONS_URI, "{OTHER}"]
    assert saved._element[-1].tag == qn("p:extLst")


# ------------------------------------------------------------------ moving


def _title(pptx_slide):
    return next(s.text_frame.text for s in pptx_slide.shapes if s.has_text_frame and s.text_frame.text)


def _titles(deck):
    return [_title(s.pptx) for s in deck.slides]


def _file_titles(source):
    return [_title(s) for s in Presentation(source).slides]


def _abc_deck():
    """A: a1 a2 | B: b1 b2 | C: (empty)"""
    deck = Deck()
    deck.add_section("A")
    _text_slides(deck, "a1", "a2")
    deck.add_section("B")
    _text_slides(deck, "b1", "b2")
    deck.add_section("C")
    return deck


def test_move_slide_without_sections():
    deck = Deck()
    slides = _text_slides(deck, "a", "b", "c", "d")
    deck.move_slide(slides[3], 0)
    assert _titles(deck) == ["d", "a", "b", "c"]
    deck.move_slide(1)  # to the end
    assert _titles(deck) == ["d", "b", "c", "a"]
    deck.move_slide(0, -2)
    assert _titles(deck) == ["b", "c", "d", "a"]
    buf = _saved(deck)
    assert _file_titles(buf) == ["b", "c", "d", "a"]
    assert _sections_in(buf) is None
    assert slides[3]._index == 2  # deck.slides follows the move


def test_move_slide_joins_the_section_it_lands_in():
    deck = _abc_deck()
    deck.move_slide(0, 2)  # a1 lands before b2: joins B
    assert _titles(deck) == ["a2", "b1", "a1", "b2"]
    assert _sections_in(_saved(deck)) == [("A", [0]), ("B", [1, 2, 3]), ("C", [])]
    deck.move_slide(3, 0)  # b2 to the front: joins A
    assert _sections_in(_saved(deck)) == [("A", [0, 1]), ("B", [2, 3]), ("C", [])]


def test_move_slide_to_the_end_joins_the_last_slides_section():
    deck = _abc_deck()
    deck.move_slide(0)
    assert _titles(deck) == ["a2", "b1", "b2", "a1"]
    assert _sections_in(_saved(deck)) == [("A", [0]), ("B", [1, 2, 3]), ("C", [])]


def test_move_slide_into_a_section():
    deck = _abc_deck()
    deck.move_slide(2, section="C")  # b1 into the empty section
    assert _titles(deck) == ["a1", "a2", "b2", "b1"]
    assert _sections_in(_saved(deck)) == [("A", [0, 1]), ("B", [2]), ("C", [3])]
    deck.move_slide(2, section=deck.sections[0])  # b2 to the end of A, at the boundary
    assert _sections_in(_saved(deck)) == [("A", [0, 1, 2]), ("B", []), ("C", [3])]
    deck.move_slide(3, 0, section="A")  # b1 opens A
    assert _titles(deck) == ["b1", "a1", "a2", "b2"]
    assert _sections_in(_saved(deck)) == [("A", [0, 1, 2, 3]), ("B", []), ("C", [])]


def test_move_section():
    deck = _abc_deck()
    deck.move_section("B", 0)
    assert _titles(deck) == ["b1", "b2", "a1", "a2"]
    assert [s.name for s in deck.sections] == ["B", "A", "C"]
    deck.move_section(deck.sections[2], 0)  # an empty one moves too
    deck.move_section("A", -1)
    buf = _saved(deck)
    assert _sections_in(buf) == [("C", []), ("B", [0, 1]), ("A", [2, 3])]
    assert _file_titles(buf) == ["b1", "b2", "a1", "a2"]


def test_new_slides_still_join_the_last_section_after_moves():
    deck = _abc_deck()
    deck.move_section("C", 0)
    _text_slides(deck, "new")
    assert _sections_in(_saved(deck))[-1] == ("B", [2, 3, 4])


def test_bad_moves():
    deck = _abc_deck()
    with pytest.raises(IndexError):
        deck.move_slide(0, 4)
    with pytest.raises(IndexError):
        deck.move_slide(9, 0)
    with pytest.raises(IndexError):
        deck.move_slide(0, 3, section="B")  # B has 2 slides once a1 leaves A: 0 to 2
    with pytest.raises(IndexError):
        deck.move_section("A", 3)
    with pytest.raises(ValueError, match="No section named 'Z'"):
        deck.move_section("Z", 0)
    with pytest.raises(ValueError):
        deck.move_section(Deck().add_section("other deck"), 0)
    with pytest.raises(TypeError):
        deck.move_slide(0, 1.5)
    assert _titles(deck) == ["a1", "a2", "b1", "b2"]  # nothing moved


def test_slides_reordered_through_python_pptx_keep_sections_contiguous():
    deck = _abc_deck()
    id_list = deck.prs.slides._sldIdLst
    first = id_list[0]
    id_list.remove(first)
    id_list.append(first)  # a1 to the end, inside B's run
    assert _titles(deck) == ["a2", "b1", "b2", "a1"]  # deck.slides catches up
    assert _sections_in(_saved(deck)) == [("A", [0]), ("B", [1, 2, 3]), ("C", [])]
