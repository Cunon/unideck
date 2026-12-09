import warnings

import numpy as np
import pandas as pd
import pytest
from PIL import Image
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from unideck import Deck, ImageSlot, SlideTemplate, Span, Table, TableShape, TableSlot, TextOverflowWarning, Theme
from unideck.tables import BAND, GRID, NO_STYLE

ROWS = [["Engine", "Peak (°C)", "Note"], ["A", 684, "Stable"], ["B", 695.25, "**Watch**"], ["C", 718, "Hottest"]]


def _texts(table):
    return [[cell.text_frame.text for cell in row.cells] for row in table.rows]


def _fill(cell):
    color = cell._tc.tcPr.find(f"{qn('a:solidFill')}/{qn('a:srgbClr')}") if cell._tc.tcPr is not None else None
    return color.get("val") if color is not None else None


def _line(cell, side):
    ln = cell._tc.tcPr.find(qn(f"a:{side}"))
    color = ln.find(f"{qn('a:solidFill')}/{qn('a:srgbClr')}") if ln is not None else None
    return color.get("val") if color is not None else None


# ------------------------------------------------------------------- data


def test_table_takes_rows_dicts_records_and_arrays():
    rows = Table(ROWS)
    assert (rows.rows, rows.columns, rows.has_header) == (4, 3, True)
    assert rows.cells[0] == ["Engine", "Peak (°C)", "Note"] and rows.cells[2][1] == Span("695.25")
    assert rows.numeric == [False, True, False]

    columns = Table({"Engine": ["A", "B"], "Peak": [684, 695]})
    assert columns.cells == [["Engine", "Peak"], ["A", Span("684")], ["B", Span("695")]]
    records = Table([{"a": 1, "b": None}, {"a": float("nan"), "c": "x"}])
    assert records.cells == [["a", "b", "c"], [Span("1"), "", ""], ["", "", "x"]]
    assert records.numeric == [True, False, False]  # blanks don't stop a column being numbers

    array = Table(np.arange(6).reshape(2, 3))
    assert not array.has_header and array.cells[1] == [Span("3"), Span("4"), Span("5")]
    assert Table(np.arange(6).reshape(2, 3), header=True).cells[0] == ["0", "1", "2"]
    assert not Table(ROWS, header=False).has_header and Table(ROWS, header=False).rows == 4


def test_table_takes_dataframes_and_series():
    df = pd.DataFrame({"Peak": [684.0, 718.4], "Runs": [12, 9]}, index=pd.Index(["A", "C"], name="Engine"))
    assert Table(df).cells == [["Engine", "Peak", "Runs"], ["A", Span("684"), Span("12")],
                               ["C", Span("718.4"), Span("9")]]
    plain = df.reset_index(drop=True)
    assert Table(plain).cells[0] == ["Peak", "Runs"]  # a 0, 1, 2 index says nothing: left out
    assert Table(plain, index=True).cells[0] == ["", "Peak", "Runs"]
    assert Table(df, index=False, header=False).cells == [[Span("684"), Span("12")], [Span("718.4"), Span("9")]]
    assert Table(df["Runs"]).cells[0] == ["Engine", "Runs"]
    with_na = pd.DataFrame({"x": pd.array([1, None], dtype="Int64")})
    assert Table(with_na).cells == [["x"], [Span("1")], [""]]


def test_number_formats():
    assert Table([["x"], [0.1234567], [1234567.25], [2.0], [True]]).cells == [
        ["x"], [Span("0.123457")], [Span("1234567")], [Span("2")], [Span("True")]]
    data = {"Peak": [684.25], "Margin": [0.05]}
    assert Table(data, number_format=".1f").cells[1] == [Span("684.2"), Span("0.1")]
    assert Table(data, number_format={"Margin": ".0%", 0: lambda v: f"{v:.0f} °C"}).cells[1] == [
        Span("684 °C"), Span("5%")]
    with pytest.raises(ValueError, match="can't write"):
        Table(data, number_format="d")


def test_bad_table_data_is_refused():
    with pytest.raises(ValueError, match="same number of cells"):
        Table([["a", "b"], ["c"]])
    with pytest.raises(ValueError, match="same length"):
        Table({"a": [1], "b": [1, 2]})
    with pytest.raises(TypeError, match="not str"):
        Table("abc")
    with pytest.raises(ValueError, match="no rows"):
        Table([])
    with pytest.raises(TypeError, match="index= is for pandas"):
        Table(ROWS, index=True)
    with pytest.raises(ValueError, match="2-D array"):
        Table(np.arange(3))


# ------------------------------------------------------------------ slides


def test_table_slide_is_template_6_and_has_the_default_look():
    deck = Deck()
    assert deck.slide_templates[6] == "table"
    slide = deck.add_slide(6, title="Peak EGT", table=ROWS)
    t = slide.tables["table"]
    table = t.table
    assert _texts(table) == [["Engine", "Peak (°C)", "Note"], ["A", "684", "Stable"],
                             ["B", "695.25", "Watch"], ["C", "718", "Hottest"]]
    assert table._tbl.tblPr.findtext(qn("a:tableStyleId")) == NO_STYLE and t.has_header
    assert _fill(table.cell(0, 0)) == deck.theme.accent_color.upper()
    assert table.cell(0, 0).text_frame.paragraphs[0].runs[0].font.bold
    assert [_fill(table.cell(r, 0)) for r in range(1, 4)] == [None, BAND, None]
    assert _line(table.cell(1, 1), "lnB") == GRID and _line(table.cell(1, 1), "lnL") is None
    assert table.cell(1, 1).text_frame.paragraphs[0].alignment == PP_ALIGN.RIGHT  # a column of numbers
    assert table.cell(0, 1).text_frame.paragraphs[0].alignment == PP_ALIGN.RIGHT
    assert table.cell(2, 2).text_frame.paragraphs[0].runs[0].font.bold  # **Watch** is Markdown
    assert t.shape.width == slide._tables["table"].box.width
    assert t.shape.height == sum(row.height for row in table.rows)
    assert slide._options["table"] is ROWS and slide.slide_template == "table"


def test_rows_grow_to_fit_their_text():
    deck = Deck()
    t = deck.add_slide("table", table=[["a", "b"], ["one line", "x"], ["two\nlines", "y"]]).tables["table"]
    one, two = t.table.rows[1].height, t.table.rows[2].height
    assert two > one * 1.6


def test_font_size_option_and_theme_table_size():
    deck = Deck(theme=Theme(table_size=11))
    small = deck.add_slide("table", table=ROWS).tables["table"]
    assert small.font_size == 11
    assert deck.add_slide("table", table=ROWS, font_size=20).tables["table"].font_size == 20
    with pytest.raises(ValueError, match="font_size"):
        deck.add_slide("table", table=ROWS, font_size=0)
    assert len(deck.slides) == 2  # the bad slide wasn't left behind


def test_table_slots_in_your_own_templates():
    template = SlideTemplate("plot_and_table", [ImageSlot("plot", 0, 0, 0.6, 1), TableSlot("stats", 0.6, 0, 0.4, 1)])
    deck = Deck(slide_templates=[template])
    assert deck.slide_templates[7] == "plot_and_table"
    slide = deck.add_slide("plot_and_table", plot=Image.new("RGB", (40, 30)), stats=ROWS)
    t = slide.tables["stats"]
    box = slide._tables["stats"].box
    assert (t.shape.left, t.shape.top, t.shape.width) == (box.left, box.top, box.width)

    empty = deck.add_slide("plot_and_table")  # left out: no table, until set_table adds one
    assert empty.tables["stats"].shape is None and repr(empty.tables["stats"]) == "TableShape('stats', empty)"
    empty.tables["stats"].header_fill = "1E3A8A"  # waits for the table
    empty.set_table(stats={"a": [1, 2]})
    assert empty.tables["stats"].header_fill == "1E3A8A"
    with pytest.raises(TypeError, match="regions must be ImageSlot, TextBox or TableSlot"):
        SlideTemplate("bad", ["nope"])


# ------------------------------------------------------------- formatting


def test_table_wide_formatting():
    deck = Deck()
    t = deck.add_slide("table", table=[["a", "b"]] + [[str(i), i] for i in range(4)]).tables["table"]
    assert t.formatting["grid"] == "horizontal" and t.band_color == BAND and t.header_fill == "2563EB"

    t.header_fill, t.header_font_color = "1E3A8A", "FDE68A"
    assert (t.header_fill, t.header_font_color) == ("1E3A8A", "FDE68A")
    t.band_color = "EFF6FF"
    assert [_fill(t.table.cell(r, 0)) for r in range(1, 5)] == [None, "EFF6FF", None, "EFF6FF"]
    t.body.fill_color = "FFFFFF"
    t.band_color = None  # the bands become like the rows between
    assert {_fill(t.table.cell(r, 0)) for r in range(1, 5)} == {"FFFFFF"}

    t.grid = "all"
    assert _line(t.table.cell(2, 1), "lnL") == GRID
    t.grid_color, t.grid_width = "93C5FD", 2
    cell = t.table.cell(2, 1)
    assert _line(cell, "lnR") == "93C5FD" and cell._tc.tcPr.find(qn("a:lnR")).get("w") == str(Pt(2))
    t.grid = "outer"
    assert _line(t.table.cell(2, 0), "lnL") == "93C5FD" and _line(t.table.cell(2, 0), "lnR") is None
    t.grid = None
    assert t.grid == "none" and t.grid_color is None and _line(t.table.cell(0, 0), "lnT") is None

    t.font, t.font_size = "Georgia", 16
    assert (t.font, t.font_size) == ("Georgia", 16)
    t.column_widths = [3, 1.5]
    assert t.column_widths == [3, 1.5] and t.width == 4.5
    t.width = 9
    assert t.column_widths == [6, 3]
    t.left, t.top = 2, 3
    assert (t.shape.left, t.shape.top) == (Inches(2), Inches(3))
    assert "left" not in t.formatting and "TableShape('table', 5 x 2" in repr(t)

    with pytest.raises(ValueError, match="needs 2 width"):
        t.column_widths = [1, 2, 3]
    with pytest.raises(ValueError, match="grid must be one of"):
        t.grid = "dotted"


def test_cells_rows_and_columns():
    deck = Deck()
    t = deck.add_slide("table", table=ROWS).tables["table"]
    t.column(-1).align = "center"
    assert t.column(2).align == "center" and t.column(0).align == "left"
    t.row(2).fill_color = "FEF3C7"
    assert t.row(2).fill_color == "FEF3C7" and t.row(1).fill_color is None
    t.cell(3, 1).font_color, t.cell(3, 1).bold = "DC2626", True
    assert t.cell(3, 1).text == "718" and t.cell(3, 1).font_color == "DC2626" and t.cell(3, 1).bold
    assert t.column(1).font_color is None  # the column's cells differ now
    assert t.header.text == [["Engine", "Peak (°C)", "Note"]] and t.body.text[0] == ["A", "684", "Stable"]
    t.body.margin = 0.2
    assert t.body.margin == 0.2 and t.header.margin is None
    t.cells.anchor = "top"
    assert t.cells.anchor == "top"
    assert t.values == _texts(t.table)

    with pytest.raises(IndexError, match="has 4 row"):
        t.row(4).bold = True
    with pytest.raises(IndexError, match="no column 3"):
        t.cell(0, 3).bold = True
    with pytest.raises(ValueError, match="font_color must be a hex string"):
        t.row(1).font_color = "red"


def test_header_attributes_need_a_header():
    deck = Deck()
    t = deck.add_slide("table", table=Table(ROWS, header=False)).tables["table"]
    assert not t.has_header and t.header is None and t.header_fill is None
    with pytest.raises(ValueError, match="has none"):
        t.header_fill = "000000"
    assert t.body.text == _texts(t.table)  # every row is the body


def test_set_table_keeps_the_formatting():
    deck = Deck()
    slide = deck.add_slide("table", table=ROWS)
    t = slide.tables["table"]
    t.header_fill, t.grid = "1E3A8A", "all"
    t.cell(3, 1).font_color = "DC2626"
    t.column(-1).bold = True
    t.left = 2

    slide.set_table(table=ROWS[:3])  # fewer rows: row 3's change has nowhere to go
    assert t.rows == 3 and t.header_fill == "1E3A8A" and t.grid == "all"
    assert t.column(-1).bold and t.shape.left == Inches(2)
    slide.set_table(table=ROWS)
    assert t.cell(3, 1).font_color == "DC2626"
    assert slide._options["table"] is ROWS

    slide.set_table(table=None)
    assert t.shape is None and t.rows == 0 and "table" not in slide._options
    slide.set_table(table={"x": [1]})
    assert t.header_fill == "1E3A8A" and t.values == [["x"], ["1"]]
    with pytest.raises(TypeError, match="tables are 'table'"):
        slide.set_table(other=ROWS)


def test_reading_changes_nothing():
    from lxml import etree

    deck = Deck()
    slide = deck.add_slide("table", table=ROWS)
    before = etree.tostring(slide.pptx._element)
    t = slide.tables["table"]
    for view in (t, t.header, t.body, t.row(1), t.column(-1), t.cell(1, 1)):
        repr(view), view.text if view is not t else t.values
    for name in ("font", "font_size", "font_color", "bold", "italic", "underline", "align", "anchor",
                 "fill_color", "margin"):
        getattr(t.body, name)
    t.formatting, t.height, t.left
    assert etree.tostring(slide.pptx._element) == before


# ---------------------------------------------------------------- overflow


def test_a_table_too_tall_for_its_space():
    big = {"x": list(range(40)), "y": list(range(40))}
    with pytest.warns(TextOverflowWarning, match="table on slide 1 is .* too tall"):
        Deck().add_slide("table", table=big)

    deck = Deck(overflow="shrink")
    with warnings.catch_warnings():
        warnings.simplefilter("error")
        t = deck.add_slide("table", table={"x": list(range(22))}).tables["table"]
    assert t.font_size < 14 and Inches(t.height) <= deck.slides[0]._tables["table"].box.height * 1.01

    with warnings.catch_warnings():
        warnings.simplefilter("error")
        Deck(overflow="ignore").add_slide("table", table=big)


def test_a_bigger_font_is_checked_again():
    deck = Deck()
    t = deck.add_slide("table", table={"x": list(range(12))}).tables["table"]
    with pytest.warns(TextOverflowWarning):
        t.font_size = 40


# ------------------------------------------------- other presentations


def _presentation_with_tables():
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    right = slide.shapes.add_table(2, 2, Inches(7), Inches(1), Inches(5), Inches(1)).table
    left = slide.shapes.add_table(3, 2, Inches(1), Inches(1), Inches(5), Inches(1.5)).table
    for table, word in ((left, "left"), (right, "right")):
        for r, row in enumerate(table.rows):
            for c, cell in enumerate(row.cells):
                cell.text = f"{word} {r}{c}"
    left.cell(1, 0).merge(left.cell(2, 0))
    return prs


def test_tables_of_other_presentations():
    deck = Deck.from_presentation(_presentation_with_tables())
    slide = deck.slides[0]
    tables = slide.tables
    assert list(tables) == ["table", "table_2"] and tables["table"].values[0] == ["left 00", "left 01"]
    t = tables["table"]
    assert t.grid is None and t.header_fill is None and t.has_header  # python-pptx's tables have a header

    t.font_size = 20  # merged-over cells have no say in what the cells share
    assert t.font_size == 20
    heights = [row.height for row in t.table.rows]
    t.header_fill = "DC2626"
    t.grid_color = "000000"  # starts the lines between rows
    assert t.grid == "horizontal" and _line(t.table.cell(1, 1), "lnB") == "000000"
    assert [row.height for row in t.table.rows] >= heights  # rows only grow
    with pytest.raises(TypeError, match="can be formatted through slide.tables but not replaced"):
        slide.set_table(table=ROWS)


# ---------------------------------------------------------------- renderer


def test_builtin_renderer_draws_tables():
    deck = Deck()
    slide = deck.add_slide("table", table=ROWS)
    t = slide.tables["table"]
    t.header_fill = "DC2626"
    image = slide.render(engine="builtin").convert("RGB")
    scale = image.width / deck.prs.slide_width
    header_y = int((t.shape.top + t.table.rows[0].height // 2) * scale)
    x = int((t.shape.left + Inches(0.05)) * scale)
    assert image.getpixel((x, header_y)) == (220, 38, 38)
    band_y = int((t.shape.top + sum(r.height for r in list(t.table.rows)[:2]) + t.table.rows[2].height // 2) * scale)
    assert image.getpixel((x, band_y)) == (243, 244, 246)


def test_builtin_renderer_spans_merged_cells_and_draws_the_default_style():
    from unideck.draw import _Drawer

    prs = _presentation_with_tables()
    slide = prs.slides[0]
    drawer = _Drawer(prs, slide, 1000, 1)
    frame = next(s for s in slide.shapes if s.has_table and s.left == Inches(1))
    tbl = frame._element.find(f".//{qn('a:tbl')}")
    xs, ys, cells = drawer._table_layout(tbl, (0, 0, 500, 100))
    spans = {(r, c): (sc, sr) for r, c, _, sc, sr in cells}
    assert spans[(1, 0)] == (1, 2) and (2, 0) not in spans  # merged down: one cell, two rows tall

    image = Deck.from_presentation(prs).render(0, engine="builtin")[0].convert("RGB")
    scale = image.width / prs.slide_width
    header = image.getpixel((int(Inches(3) * scale), int((Inches(1) + Inches(0.1)) * scale)))
    assert header[2] > 150 and header[0] < 120  # the accent blue of python-pptx's default table style
