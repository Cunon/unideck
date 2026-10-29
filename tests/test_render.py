import matplotlib

matplotlib.use("Agg")

from pathlib import Path

import matplotlib.pyplot as plt
import pytest
from PIL import Image
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Inches

from unideck import Deck, RenderError
from unideck.render import find_soffice, grid

needs_libreoffice = pytest.mark.skipif(find_soffice() is None, reason="LibreOffice not installed")


@pytest.fixture(autouse=True)
def _close_all():
    yield
    plt.close("all")


def _deck():
    deck = Deck()
    deck.add_slide("title", title="Title", subtitle="sub")
    deck.add_slide("image", image=Image.new("RGB", (300, 200), (255, 0, 0)), title="Red")
    deck.add_slide("text", title="Text", text=["a", ["b"]])
    return deck


def test_slide_indices_accept_ints_slides_and_lists():
    deck = _deck()
    assert deck._slide_indices(None) == [0, 1, 2]
    assert deck._slide_indices(-1) == [2]
    assert deck._slide_indices(deck.slides[1]) == [1]
    assert deck._slide_indices([2, deck.slides[0]]) == [2, 0]
    with pytest.raises(IndexError):
        deck._slide_indices(3)
    with pytest.raises(ValueError):
        deck._slide_indices(_deck().slides[0])


def test_grid_tiles_images_in_rows():
    images = [Image.new("RGB", (40, 20), c) for c in ("red", "green", "blue", "white")]
    sheet = grid(images, columns=3, gap=2)
    assert sheet.size == (3 * 40 + 4 * 2, 2 * 20 + 3 * 2)
    assert sheet.getpixel((2 + 41 + 5, 2 + 5)) == (0, 128, 0)
    assert sheet.getpixel((2 + 5, 2 + 21 + 5)) == (255, 255, 255)


def test_without_libreoffice_auto_falls_back_to_builtin(monkeypatch):
    monkeypatch.setattr("unideck.render.find_soffice", lambda: None)
    deck = _deck()
    with pytest.raises(RenderError, match="LibreOffice"):
        deck.render(engine="libreoffice")
    assert deck.slides[0]._repr_png_().startswith(b"\x89PNG")
    (image,) = deck.render(1, width=320)
    assert image.getpixel((160, 110)) == (255, 0, 0)


def test_engine_is_validated():
    with pytest.raises(ValueError):
        _deck().render(engine="powerpoint")
    with pytest.raises(ValueError):
        Deck(render_engine="powerpoint")


def test_builtin_draws_pictures_text_and_rules():
    deck = _deck()
    title, picture, text = deck.render(width=320, engine="builtin")
    assert title.size == (320, 180)
    assert picture.getpixel((160, 110)) == (255, 0, 0)
    assert title.getpixel((160, 110)) == (255, 255, 255)
    # Dark title text across the middle of the title slide, the blue accent rule below it.
    assert min(sum(title.getpixel((x, 75))) for x in range(100, 220)) < 200
    assert any(title.getpixel((x, 89))[2] > 200 > title.getpixel((x, 89))[0] for x in range(140, 180))
    # The text slide's title, then its bullets, start near the left margin.
    assert min(sum(text.getpixel((x, 19))) for x in range(10, 40)) < 300
    assert min(sum(text.getpixel((x, y))) for x in range(10, 40) for y in range(35, 50)) < 400


def test_deck_render_engine_is_the_default(capsys):
    deck = Deck(render_engine="builtin")
    deck.add_slide("text", title="Hi", text="there")
    deck.add_slide("text", title="Bye", text="there")
    assert deck.render_engine == "builtin"
    image = deck.render(width=640)[0]
    # One "approximate preview" note for the whole call, and none on the image.
    assert capsys.readouterr().out.count("approximate preview") == 1
    assert all(image.getpixel((x, y)) == (255, 255, 255) for x in range(560, 635) for y in range(340, 356))


def test_builtin_draws_template_background_and_master_pictures():
    template = Path(__file__).parent.parent / "examples" / "template_presentation_251229.pptx"
    deck = Deck(template=template)
    deck.add_slide("title", title="Title", subtitle="sub")
    deck.add_slide("text", title="Text", text=["a", ["b"]])
    title, text = deck.render(width=320, engine="builtin")
    # The title master's background fades from light blue at the top to darker blue at the bottom.
    top, bottom = title.getpixel((300, 2)), title.getpixel((300, 177))
    assert top[2] > 240 and bottom[0] < top[0] - 60
    assert text.getpixel((300, 2)) == (255, 255, 255)
    # The logo picture on the title master is dark navy.
    assert min(sum(title.getpixel((x, 60))) for x in range(10, 100)) < 150


def test_builtin_handles_other_shapes():
    deck = Deck()
    slide = deck.add_slide("text", title="Shapes", text="")
    shapes = slide.shapes
    oval = shapes.add_shape(MSO_SHAPE.OVAL, Inches(1), Inches(2), Inches(2), Inches(2))
    oval.text = "x"
    shapes.add_shape(MSO_SHAPE.CLOUD, Inches(4), Inches(2), Inches(2), Inches(2))
    shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(7), Inches(2), Inches(9), Inches(4))
    group = shapes.add_group_shape()
    group.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(10), Inches(2), Inches(1), Inches(1))
    shapes.add_table(2, 2, Inches(1), Inches(5), Inches(3), Inches(1))
    chart_data = CategoryChartData()
    chart_data.categories = ["a", "b"]
    chart_data.add_series("s", (1, 2))
    shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(5), Inches(5), Inches(3), Inches(2), chart_data)
    (image,) = deck.render(width=1333, engine="builtin")  # 100 px per inch
    assert image.getpixel((200, 300))[2] > image.getpixel((200, 300))[0]  # theme-blue oval
    assert image.getpixel((200, 300)) != image.getpixel((150, 210))  # white "x" on it vs. corner
    assert image.getpixel((1050, 250)) != (255, 255, 255)  # grouped rectangle


def test_color_modifiers_and_geometry_formulas():
    from lxml import etree

    from unideck.draw import _formula, _modify

    gray = etree.fromstring('<c xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                            '<a:tint val="75000"/></c>')
    assert abs(_modify((0, 0, 0), gray)[0] - 137) <= 2  # tints mix in linear light
    assert _formula("*/ 5 10 2", {}) == 25
    assert _formula("pin 0 w 10", {"w": 15}) == 10


@needs_libreoffice
def test_render_draws_requested_slides_without_changing_deck(tmp_path):
    deck = _deck()
    images = deck.render([1, 0], width=320, engine="libreoffice")
    assert [im.size for im in images] == [(320, 180), (320, 180)]
    # The red picture fills the middle of slide 1; the title slide is white there.
    assert images[0].getpixel((160, 110)) == (255, 0, 0)
    assert images[1].getpixel((160, 110)) == (255, 255, 255)
    assert len(deck) == 3
    deck.save(tmp_path / "out.pptx")


@needs_libreoffice
def test_slide_repr_png_is_a_png_of_the_slide():
    deck = _deck()
    deck.render_engine = "libreoffice"
    png = deck.slides[1]._repr_png_()
    assert png.startswith(b"\x89PNG")


def test_builtin_renderer_draws_bullets_the_text_font_lacks():
    from unideck.draw import _SYMBOL_FONTS, _font, _font_index, _font_path, _has_glyph, _with_glyphs

    path = _font_path("calibri", False, False)
    if path is None or _has_glyph(path, "▸"):
        pytest.skip("needs a text font without ▸")
    if not any(f in _font_index() for f in _SYMBOL_FONTS):
        pytest.skip("no symbol font installed")
    font = _font(path, 30)
    swapped = _with_glyphs(font, "▸")
    assert swapped.path != path and _has_glyph(swapped.path, "▸") and swapped.size == 30
    assert _with_glyphs(font, "•") is font  # kept when it has the glyph
