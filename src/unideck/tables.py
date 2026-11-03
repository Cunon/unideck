"""Tables: :class:`Table` holds a table's data, and :class:`TableShape` is a
table on a slide, whose attributes read and change its formatting."""

from __future__ import annotations

import inspect
import math
import numbers
from collections.abc import Mapping, Sequence
from typing import Any, List, Optional, Union

from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

from .shapes import (_ALIGNS, _ANCHORS, _NothingToChange, _check_choice, _check_color, _check_length,
                     _check_position, _check_size, _check_style, _check_width, _inches, _points, _read_align,
                     _read_flag, _same, _srgb, _write_align, _write_run_color)
from .text import Numbered, Rich, Span, TextLike

NO_STYLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # PowerPoint's "No Style, No Grid" table style
HEADER_TEXT = "FFFFFF"  # the header's text, on the theme's accent color
BAND = "F3F4F6"  # every second body row
GRID = "D1D5DB"  # the lines between rows
GRID_WIDTH = 0.75  # points
GRIDS = ("horizontal", "all", "outer", "none")
_SIDES = ("lnL", "lnR", "lnT", "lnB")
# What follows each border side in a cell's a:tcPr, for putting it in its place.
_AFTER = {
    "lnL": ("a:lnR", "a:lnT", "a:lnB"), "lnR": ("a:lnT", "a:lnB"), "lnT": ("a:lnB",), "lnB": (),
}
_TCPR_TAIL = ("a:lnTlToBr", "a:lnBlToTr", "a:cell3D", "a:noFill", "a:solidFill", "a:gradFill", "a:blipFill",
              "a:pattFill", "a:grpFill", "a:headers", "a:extLst")


class Table:
    """A table's data, for the "table" slide template, a :class:`TableSlot`
    or :meth:`Slide.set_table`.

    Parameters
    ----------
    data:
        The table, as any of:

        - a pandas ``DataFrame`` (its column names are the header) or ``Series``
        - a dict of columns: ``{"Engine": ["A", "B"], "Peak (°C)": [684, 695]}``
        - a list of rows: ``[["Engine", "Peak (°C)"], ["A", 684], ["B", 695]]``,
          the first being the header unless ``header=False``
        - a list of dicts, one per row, their keys the header
        - a 2-D numpy array (no header unless ``header=True``)
    header:
        Whether the table has a header row. None (the default) takes it
        from the data: the column names of a DataFrame, dict or list of
        dicts, the first of a list of rows, and none for a numpy array.
        False leaves the column names out; True makes a numpy array's
        first row the header.
    index:
        For a DataFrame: whether its index is the first column. None (the
        default) includes it unless it's the plain 0, 1, 2, ... index.
    number_format:
        How numbers are written: a format spec such as ``".1f"`` or
        ``",d"``, a function taking the number and returning text, or a
        dict of either by column name or number. By default whole numbers
        are written in full and others to 6 significant figures.

    Notes
    -----
    Cells take text as anywhere else: plain strings are read as Markdown
    (unless the deck was made with ``markdown=False``), and a :class:`Span`
    or :class:`Rich` formats part of a cell. Numbers are written as
    ``number_format`` says and taken as is, and a column of numbers is
    right-aligned. None and missing values (NaN, ``pd.NA``) leave the cell
    empty.

    Examples
    --------
    ``Table(df, number_format=".1f")``
    ``Table([["Engine", "Peak (°C)"], ["A", 684], ["C", 718]])``
    ``Table({"Engine": ["A", "C"], "Margin": [0.05, 0.003]}, number_format={"Margin": ".1%"})``
    """

    def __init__(self, data, *, header: Optional[bool] = None, index: Optional[bool] = None,
                 number_format=None) -> None:
        if isinstance(data, Table):
            raise TypeError("Table takes data, not another Table")
        if header not in (None, True, False):
            raise ValueError(f"Table header must be True, False or None, not {header!r}")
        names, body = _rows(data, header, index)
        if names is None and not body:
            raise ValueError("Table data has no rows")
        width = len(names) if names is not None else len(body[0])
        lengths = sorted({len(row) for row in body} | ({len(names)} if names is not None else set()))
        if len(lengths) > 1 or width == 0:
            raise ValueError(f"Table rows must all have the same number of cells, 1 or more; these have {lengths}")
        self.data = data
        self.has_header = names is not None
        formats = [_column_format(number_format, i, names) for i in range(width)]
        cells = [[_cell(value, formats[c]) for c, value in enumerate(row)] for row in body]
        # A column of numbers (with nothing but blanks besides) is right-aligned.
        self.numeric = [any(cell[1] for cell in column) and all(cell[1] is not False for cell in column)
                        for column in zip(*cells)] if cells else [False] * width
        self.cells: List[List[TextLike]] = [[cell[0] for cell in row] for row in cells]
        if names is not None:
            self.cells.insert(0, [name if _is_text(name) else str(name) for name in names])

    @classmethod
    def of(cls, data) -> "Table":
        """``data`` as a Table, if it isn't one already."""
        return data if isinstance(data, Table) else cls(data)

    @property
    def rows(self) -> int:
        """How many rows the table has, the header included."""
        return len(self.cells)

    @property
    def columns(self) -> int:
        """How many columns the table has."""
        return len(self.cells[0])

    def __repr__(self) -> str:
        header = "with a header" if self.has_header else "no header"
        return f"<unideck.Table: {self.rows} x {self.columns}, {header}>"


TableLike = Union[Table, Any]  # a Table, or data a Table takes


def _rows(data, header, index):
    """``(column names or None, rows of values)`` for ``data``."""
    if index is not None and not hasattr(data, "itertuples"):
        raise TypeError("Table index= is for pandas DataFrames, whose index can be a column")
    if hasattr(data, "to_frame") and not hasattr(data, "columns"):  # a pandas Series
        data = data.to_frame()
    if hasattr(data, "columns") and hasattr(data, "itertuples"):  # a pandas DataFrame
        names = [" / ".join(map(str, c)) if isinstance(c, tuple) else c for c in data.columns]
        body = [list(row) for row in data.itertuples(index=False, name=None)]
        if index is None:
            index = not _plain_index(data.index)
        if index:
            label = data.index.name
            names = ["" if label is None else label] + names
            body = [[i] + row for i, row in zip(data.index, body)]
        return (None if header is False else names), body
    if isinstance(data, Mapping):
        columns = [list(values) for values in data.values()]
        lengths = sorted({len(column) for column in columns})
        if len(lengths) > 1:
            raise ValueError(f"Table columns must all be the same length; these have {lengths} values")
        return (None if header is False else list(data)), [list(row) for row in zip(*columns)]
    if hasattr(data, "ndim") and hasattr(data, "tolist"):  # a numpy array
        if data.ndim != 2:
            raise ValueError(f"A Table takes a 2-D array, not one with {data.ndim} dimension(s)")
        rows = data.tolist()
        return (rows[0], rows[1:]) if header else (None, rows)
    if isinstance(data, (str, bytes)) or not isinstance(data, Sequence):
        raise TypeError(f"Table takes a DataFrame, a dict of columns, a list of rows or a list of dicts, "
                        f"not {type(data).__name__}")
    rows = list(data)
    if rows and all(isinstance(row, Mapping) for row in rows):  # records
        names = list(dict.fromkeys(key for row in rows for key in row))
        body = [[row.get(name) for name in names] for row in rows]
        return (None if header is False else names), body
    for row in rows:
        if isinstance(row, (str, bytes)) or not isinstance(row, Sequence):
            raise TypeError(f"Each row of a Table must be a list of cells, not {type(row).__name__}: {row!r}")
    rows = [list(row) for row in rows]
    if header is False:
        return None, rows
    if not rows:
        raise ValueError("Table data has no rows")
    return rows[0], rows[1:]


def _plain_index(index) -> bool:
    """Whether a pandas index is the default 0, 1, 2, ..., which says nothing."""
    return (type(index).__name__ == "RangeIndex" and index.start == 0 and index.step == 1
            and index.name is None)


def _is_text(value) -> bool:
    from .markup import Markdown

    return isinstance(value, (str, Span, Rich, Markdown, Numbered)) or (
        isinstance(value, Sequence) and not isinstance(value, (bytes, bytearray)))


def _column_format(number_format, column: int, names):
    if not isinstance(number_format, Mapping):
        return number_format
    name = names[column] if names is not None else None
    if name in number_format:
        return number_format[name]
    return number_format.get(column)


def _cell(value, number_format):
    """``(text, is a number)`` for a cell's value; None for a blank."""
    if value is None or _missing(value):
        return "", None
    if _is_text(value):
        return value, False
    if isinstance(value, numbers.Number) and not isinstance(value, bool):
        if number_format is None:
            text = _number(value)
        elif callable(number_format):
            text = number_format(value)
        else:
            try:
                text = format(value, number_format)
            except (ValueError, TypeError) as exc:
                raise ValueError(f"Table number_format {number_format!r} can't write {value!r}: {exc}") from None
        return Span(str(text)), True  # a Span: taken as is, not as Markdown
    return Span(str(value)), False


def _missing(value) -> bool:
    if type(value).__name__ in ("NAType", "NaTType"):
        return True
    try:
        return isinstance(value, numbers.Number) and value != value  # NaN
    except (TypeError, ValueError):
        return False


def _number(value) -> str:
    """A number in full if it's whole, or to 6 significant figures."""
    if isinstance(value, numbers.Integral):
        return str(int(value))
    value = float(value)
    if math.isfinite(value) and value == int(value) and abs(value) < 1e15:
        return str(int(value))
    text = f"{value:.6g}"
    if "e" in text and math.isfinite(value) and 1e-4 <= abs(value) < 1e15:  # no exponent for everyday sizes
        decimals = max(0, 6 - len(str(int(abs(value)))))
        text = f"{value:.{decimals}f}".rstrip("0").rstrip(".")
    return text


def plain_text(value: TextLike) -> str:
    """Roughly what a cell shows, for sizing its column."""
    if isinstance(value, str):
        return value
    if isinstance(value, (Span, Rich)):
        return value.text
    if hasattr(value, "text"):
        return value.text
    if isinstance(value, Numbered):
        return " ".join(map(plain_text, value.items))
    if isinstance(value, Sequence):
        return " ".join(map(plain_text, value))
    return str(value)


# ------------------------------------------------------------------- cells


def _runs(cell):
    return [run for p in cell.text_frame.paragraphs for run in p.runs]


def _tcpr(cell):
    return cell._tc.get_or_add_tcPr()


def _read_cell_anchor(cell) -> Optional[str]:
    tcpr = cell._tc.tcPr
    names = {"t": "top", "ctr": "middle", "b": "bottom"}
    return names.get(tcpr.get("anchor")) if tcpr is not None else None


def _write_cell_anchor(cell, value) -> None:
    cell.vertical_anchor = _ANCHORS.get(value)


def _read_cell_fill(cell) -> Optional[str]:
    return _srgb(cell._tc.tcPr)


def _write_cell_fill(cell, value) -> None:
    if value is None:
        cell.fill.background()
    else:
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor.from_string(value)


def _read_cell_margin(cell) -> Optional[float]:
    tcpr = cell._tc.tcPr
    if tcpr is None:
        return None
    return _same(_inches(tcpr.get(side)) for side in ("marL", "marT", "marR", "marB"))


def _write_cell_margin(cell, value) -> None:
    tcpr = _tcpr(cell)
    for side in ("marL", "marT", "marR", "marB"):
        if value is None:
            tcpr.attrib.pop(side, None)
        else:
            tcpr.set(side, str(int(Inches(value))))


_NO_RUNS = object()  # what a cell without text reads as: no say in what the cells share


def _run_reader(read):
    def read_runs(cell):
        runs = _runs(cell)
        return _same(read(run) for run in runs) if runs else _NO_RUNS
    return read_runs


def read_cells(cells, name: str):
    """The value of cell attribute ``name`` that ``cells`` share, leaving
    out cells a merged cell covers and, for the font attributes, empty cells."""
    read = _CELL_ATTRIBUTES[name][0]
    values = [read(cell) for cell in cells if not cell.is_spanned]
    values = [v for v in values if v is not _NO_RUNS]
    return _same(values) if values else None


def _run_writer(write):
    def write_runs(cell, value):
        for run in _runs(cell):
            write(run, value)
    return write_runs


def _set_font(run, value):
    run.font.name = value


def _set_size(run, value):
    run.font.size = None if value is None else Pt(value)


def _setter(name):
    def write(run, value):
        setattr(run.font, name, value)
    return write


# name: (read a cell, write a cell, check, refit)
_CELL_ATTRIBUTES = {
    "font": (_run_reader(lambda run: run.font.name), _run_writer(_set_font), _check_style("font"), True),
    "font_size": (_run_reader(lambda run: _points(run.font.size)), _run_writer(_set_size), _check_style("size"), True),
    "font_color": (_run_reader(lambda run: _srgb(run._r.rPr)), _run_writer(_write_run_color), _check_color, False),
    "bold": (_run_reader(_read_flag("bold")), _run_writer(_setter("bold")), _check_style("bold"), True),
    "italic": (_run_reader(_read_flag("italic")), _run_writer(_setter("italic")), _check_style("italic"), True),
    "underline": (_run_reader(_read_flag("underline")), _run_writer(_setter("underline")),
                  _check_style("underline"), False),
    "align": (_read_align, lambda cell, value: _write_align(None, cell, value), _check_choice(_ALIGNS), False),
    "anchor": (_read_cell_anchor, _write_cell_anchor, _check_choice(_ANCHORS), False),
    "fill_color": (_read_cell_fill, _write_cell_fill, _check_color, False),
    "margin": (_read_cell_margin, _write_cell_margin, _check_length("inches"), True),
}


class _CellFormat:
    """A formatting attribute of some of a table's cells. Reading it gives
    the value they share (None where they differ or don't set it); setting
    it changes all of them, and is remembered for :meth:`Slide.set_table`."""

    def __init__(self, doc: str) -> None:
        self.__doc__ = inspect.cleandoc(doc)

    def __set_name__(self, owner, name: str) -> None:
        self.name = name

    def __get__(self, view, owner=None):
        if view is None:
            return self
        if view._table.shape is None:
            return None
        return read_cells(view._cells(), self.name)

    def __set__(self, view, value) -> None:
        check = _CELL_ATTRIBUTES[self.name][2]
        value = check(f"{type(view).__name__} {self.name}", value)
        view._table._change(view._selector, self.name, value)


def write_cells(cells, name: str, value) -> None:
    """Set cell attribute ``name`` to ``value`` on ``cells``."""
    write = _CELL_ATTRIBUTES[name][1]
    for cell in cells:
        write(cell, value)


def set_border(cell, side: str, color: Optional[str], width: float) -> None:
    """Give a cell's ``side`` ("lnL", "lnR", "lnT" or "lnB") a solid line, or
    with ``color`` None no line."""
    tcpr = _tcpr(cell)
    old = tcpr.find(qn(f"a:{side}"))
    if old is not None:
        tcpr.remove(old)
    ln = tcpr.makeelement(qn(f"a:{side}"), {"w": str(int(Pt(width)))} if color else {})
    if color:
        fill = ln.makeelement(qn("a:solidFill"), {})
        fill.append(fill.makeelement(qn("a:srgbClr"), {"val": color}))
        ln.append(fill)
    else:
        ln.append(ln.makeelement(qn("a:noFill"), {}))
    tcpr.insert_element_before(ln, *_AFTER[side], *_TCPR_TAIL)


def draw_grid(table, mode: str, color: str, width: float) -> None:
    """Give ``table`` (a python-pptx table) lines as ``mode`` says:
    "horizontal" between and around its rows, "all" around every cell,
    "outer" around the table, "none" none."""
    rows, columns = len(table.rows), len(table.columns)
    for r in range(rows):
        for c in range(columns):
            cell = table.cell(r, c)
            edges = {"lnL": c == 0, "lnR": c == columns - 1, "lnT": r == 0, "lnB": r == rows - 1}
            for side in _SIDES:
                if mode == "all":
                    shown = True
                elif mode == "horizontal":
                    shown = side in ("lnT", "lnB")
                elif mode == "outer":
                    shown = edges[side]
                else:
                    shown = False
                set_border(cell, side, color if shown else None, width)


class Cells:
    """Some of a table's cells: a row, a column, one cell, the header, the
    body or all of them, from :class:`TableShape`. Their attributes read and
    change those cells' formatting.

    Attributes
    ----------
    font : str or None
        The typeface, e.g. "Arial".
    font_size : float or None
        The text size in points.
    font_color : str or None
        The text color, a hex string like "DC2626".
    bold, italic, underline : bool or None
        Whether the text is bold, italic, underlined.
    align : str or None
        How the text lines up across each cell: "left", "center" or "right".
    anchor : str or None
        Where the text sits in each cell, top to bottom: "top", "middle" or
        "bottom".
    fill_color : str or None
        The cells' background, a hex string; None for none.
    margin : float or None
        The space between each cell's edges and its text, in inches.
    text : str or list
        One cell's text, or for several their text as a list of rows. Read
        only; change it with :meth:`Slide.set_table`.

    Notes
    -----
    Reading an attribute gives the value the cells share, and None where
    they differ or don't set it. Setting one changes every cell, and None
    clears it (for ``fill_color``, no fill). What's set is remembered by
    position, as "row 2" or "column -1" (the last), and set again on the
    new table when :meth:`Slide.set_table` replaces the data, as far as it
    has those rows and columns.

    Examples
    --------
    ``t.column(-1).align = "right"``
    ``t.row(2).fill_color = "FEF3C7"``
    ``t.cell(2, 1).bold = True``
    ``t.body.font_color = "374151"``
    """

    font = _CellFormat("The typeface of the cells' text, e.g. \"Arial\". None reads as inherited or mixed; "
                       "setting None clears it.")
    font_size = _CellFormat("The size of the cells' text in points. None reads as inherited or mixed; "
                            "setting None clears it.")
    font_color = _CellFormat("The color of the cells' text, as a hex string like \"DC2626\". None reads as "
                             "inherited or mixed; setting None clears it.")
    bold = _CellFormat("Whether the cells' text is bold. None reads as inherited or mixed.")
    italic = _CellFormat("Whether the cells' text is italic. None reads as inherited or mixed.")
    underline = _CellFormat("Whether the cells' text is underlined. None reads as inherited or mixed.")
    align = _CellFormat("How the text lines up across each cell: \"left\", \"center\" or \"right\". None "
                        "reads as inherited or mixed; setting None clears it.")
    anchor = _CellFormat("Where the text sits in each cell, top to bottom: \"top\", \"middle\" or "
                         "\"bottom\". None reads as unset (top) or mixed.")
    fill_color = _CellFormat("The cells' background color, as a hex string like \"FEF3C7\". None reads as "
                             "no fill or mixed; setting None takes the fill away.")
    margin = _CellFormat("The space between each cell's edges and its text, in inches. None reads as unset "
                         "(PowerPoint's 0.1 in at the sides, 0.05 in at the top and bottom) or mixed.")

    def __init__(self, table: "TableShape", selector) -> None:
        self._table = table
        self._selector = selector  # (rows, columns): "all", "body" or a tuple of numbers

    def _cells(self):
        return self._table._resolve(self._selector)

    @property
    def text(self):
        """One cell's text, or for several their text as a list of rows."""
        grid = self._table._grid(self._selector)
        if len(grid) == 1 and len(grid[0]) == 1:
            return grid[0][0].text_frame.text
        return [[cell.text_frame.text for cell in row] for row in grid]

    def __repr__(self) -> str:
        rows, columns = self._selector
        what = {("all", "all"): "all cells", ("body", "all"): "the body"}.get(self._selector)
        if what is None:
            parts = [f"row {rows[0]}" if rows not in ("all", "body") else "",
                     f"column {columns[0]}" if columns != "all" else ""]
            what = ", ".join(p for p in parts if p)
        return f"<unideck.Cells of {self._table.name!r}: {what}>"


# ------------------------------------------------------------------- table


def _check_grid(what, value):
    return "none" if value is None else _check_choice(GRIDS)(what, value)


def _check_widths(what, value):
    if isinstance(value, (str, bytes)) or not isinstance(value, Sequence) or not value:
        raise ValueError(f"{what} must be a list of widths in inches, one per column, not {value!r}")
    for width in value:
        _check_size(what, width)
    return [float(width) for width in value]


def _read_header(name):
    def read(view):
        header = view._header_cells()
        return read_cells(header, name) if header else None
    return read


def _write_header(name, attribute):
    def write(view, value):
        header = view._header_cells()
        if not header:
            raise _NothingToChange(f"TableShape {attribute} styles the header row, and table {view.name!r} "
                                   "has none")
        write_cells(header, name, value)
    return write


def _read_band(view):
    rows = view._band_rows()
    return _same(_read_cell_fill(cell) for row in rows for cell in row) if rows else None


def _write_band(view, value):
    """Fill every second body row; None fills them as the rows between."""
    rows = view._band_rows()
    body = view._grid(("body", "all"))
    for row in rows:
        for c, cell in enumerate(row):
            _write_cell_fill(cell, value if value is not None else _read_cell_fill(body[0][c]))


def _read_grid(field):
    def read(view):
        state = view._grid_state()
        if state["grid"] is None or (field != "grid" and state["grid"] == "none"):
            return None
        return state[field]
    return read


def _write_grid(field):
    def write(view, value):
        state = view._grid_state()
        state[field] = value
        if state["grid"] is None:  # a table from another presentation: lines between rows to start with
            state["grid"] = "horizontal"
        draw_grid(view.table, state["grid"], state["grid_color"], state["grid_width"])
    return write


def _read_column_widths(view):
    return [_inches(column.width) for column in view.table.columns]


def _write_column_widths(view, value):
    table = view.table
    if len(value) != len(table.columns):
        raise ValueError(f"TableShape column_widths needs {len(table.columns)} width(s), one per column, "
                         f"not {len(value)}")
    for column, width in zip(table.columns, value):
        column.width = int(Inches(width))
    view.shape.width = sum(column.width for column in table.columns)


def _read_position(side):
    return lambda view: _inches(getattr(view.shape, side))


def _write_position(side):
    def write(view, value):
        setattr(view.shape, side, int(Inches(value)))
    return write


def _write_width(view, value):
    """Resize the table, every column in proportion."""
    columns = view.table.columns
    total = int(Inches(value))
    old = sum(column.width for column in columns)
    widths = [int(column.width * total / old) for column in columns]
    widths[-1] += total - sum(widths)
    for column, width in zip(columns, widths):
        column.width = width
    view.shape.width = total


class _TableFormat:
    """A table-wide attribute of a :class:`TableShape`."""

    def __init__(self, read, write, check, *, refit: bool = False, listed: bool = True, doc: str = "") -> None:
        self.read, self.write, self.check, self.refit, self.listed = read, write, check, refit, listed
        self.__doc__ = inspect.cleandoc(doc)

    def __set_name__(self, owner, name: str) -> None:
        self.name = name

    def __get__(self, view, owner=None):
        if view is None:
            return self
        return None if view.shape is None else self.read(view)

    def __set__(self, view, value) -> None:
        value = self.check(f"TableShape {self.name}", value)
        view._change(("table",), self.name, value)


class TableShape:
    """A table on a slide, whose attributes read and change its formatting.

    Get one from :attr:`Slide.tables`, by the slide template's option name:
    ``slide.tables["table"]`` on a "table" slide. Reading an attribute reads
    the table on the slide; setting one changes it there at once.

    Attributes
    ----------
    font : str or None
        The typeface of every cell, e.g. "Arial".
    font_size : float or None
        The text size of every cell, in points.
    header_fill : str or None
        The header row's background, a hex string.
    header_font_color : str or None
        The header row's text color, a hex string.
    band_color : str or None
        The background of every second body row, a hex string; None makes
        them like the rows between.
    grid : str or None
        Which lines the table has: "horizontal" (between and around the
        rows, the default), "all" (around every cell), "outer" (around the
        table) or "none".
    grid_color : str or None
        The lines' color, a hex string.
    grid_width : float or None
        The lines' width in points.
    column_widths : list of float
        Each column's width, in inches.
    left, top : float
        Where the table is: its distance from the slide's left and top
        edges, in inches.
    width : float
        The table's width in inches; setting it resizes every column in
        proportion.
    height : float
        The table's height in inches, as its rows' text needs. Read only.
    rows, columns : int
        How many rows (the header included) and columns it has. Read only.
    has_header : bool
        Whether the first row is a header. Read only.
    name : str
        The table option, e.g. "table". Read only.
    shape : python-pptx GraphicFrame or None
        The shape holding the table, or None while there's no table. Read only.
    table : python-pptx Table or None
        The table itself, for anything the attributes don't cover. Read only.
    formatting : dict
        The attributes from ``font`` to ``column_widths`` and their values.
        Read only.

    Methods ``cell(row, column)``, ``row(row)`` and ``column(column)``, and
    properties ``header``, ``body`` and ``cells``, give :class:`Cells` whose
    attributes (``font_color``, ``bold``, ``align``, ``fill_color``, ...)
    format just those cells. Rows and columns count from 0, the header being
    row 0, and negative numbers count from the end.

    Notes
    -----
    A new table has a header row in the theme's accent color with white
    bold text, every second body row in light gray, lines between the rows,
    the theme's ``table_size`` text (or the slide's ``font_size``) and its
    columns sized to their contents. Columns of numbers are right-aligned.

    Rows grow to fit their text, as in PowerPoint, so the table is as tall
    as its text needs. If that's taller than the space the slide gives it,
    it's handled as ``Deck(overflow=...)`` says: a warning, or smaller text.
    It's checked again when the font, size, margins or widths change.

    What you set is kept. :meth:`Slide.set_table` puts new data in the same
    place with the same formatting: the table-wide attributes, and what was
    set on rows, columns and cells as far as the new table has them.

    On a slide unideck didn't make, one kept by
    :meth:`Deck.from_presentation`, the tables are named "table",
    "table_2", ... top to bottom, then left to right. Their look may come
    from a PowerPoint table style, which these attributes don't read, so
    many read None; setting them works on top of it. ``grid`` reads None
    until it's set.

    Examples
    --------
    ``t = slide.tables["table"]``
    ``t.header_fill, t.band_color = "1E3A8A", "EFF6FF"``
    ``t.grid = "all"``
    ``t.column_widths = [3, 1.5, 1.5]``
    ``t.column(-1).bold = True``
    ``t.cell(2, 1).font_color = "DC2626"``
    """

    font = _CellFormat("""
        The typeface of every cell, e.g. "Arial". None reads as inherited or
        mixed; setting None clears it.""")
    font_size = _CellFormat("""
        The text size of every cell, in points. None reads as inherited or
        mixed; setting None clears it. The rows are fitted to the text again.""")
    header_fill = _TableFormat(_read_header("fill_color"), _write_header("fill_color", "header_fill"), _check_color, doc="""
        The header row's background color, a hex string like "1E3A8A".
        None reads as no fill, mixed or no header; setting None takes the
        fill away. Setting it on a table with no header raises ValueError.""")
    header_font_color = _TableFormat(_read_header("font_color"), _write_header("font_color", "header_font_color"), _check_color, doc="""
        The header row's text color, a hex string like "FFFFFF". None reads
        as inherited, mixed or no header.""")
    band_color = _TableFormat(_read_band, _write_band, _check_color, doc="""
        The background of every second body row (the second, fourth, ...),
        a hex string like "F3F4F6". Setting None fills them as the rows
        between, so the body has no bands. None reads as mixed, no fill,
        or a body of fewer than two rows.""")
    grid = _TableFormat(_read_grid("grid"), _write_grid("grid"), _check_grid, doc="""
        Which lines the table has: "horizontal" (between and around the
        rows, the default), "all" (around every cell), "outer" (around the
        table only) or "none"; setting None means "none". Reads None for a
        table from another presentation until it's set.""")
    grid_color = _TableFormat(_read_grid("grid_color"), _write_grid("grid_color"), _check_color, doc="""
        The color of the table's lines, a hex string (default "D1D5DB").
        None reads as no lines.""")
    grid_width = _TableFormat(_read_grid("grid_width"), _write_grid("grid_width"), _check_width, doc="""
        The width of the table's lines in points (default 0.75). None reads
        as no lines.""")
    column_widths = _TableFormat(_read_column_widths, _write_column_widths, _check_widths, refit=True, doc="""
        Each column's width in inches, as a list with one per column. The
        table becomes as wide as they add up to, and its rows are fitted to
        the text again.""")
    left = _TableFormat(_read_position("left"), _write_position("left"), _check_position, listed=False, doc="""
        How far the table is from the slide's left edge, in inches.""")
    top = _TableFormat(_read_position("top"), _write_position("top"), _check_position, listed=False, doc="""
        How far the table is from the slide's top edge, in inches.""")
    width = _TableFormat(_read_position("width"), _write_width, _check_size, refit=True, listed=False, doc="""
        The table's width in inches. Setting it resizes every column in
        proportion, and fits the rows to the text again.""")

    def __init__(self, slide, name: str, shape=None) -> None:
        self._slide = slide
        self.name = name
        # The shape, on a slide unideck didn't make: nothing replaces it.
        self._fixed = shape
        self._fixed_formats: list = []
        self._fixed_grid = {"grid": None, "grid_color": GRID, "grid_width": GRID_WIDTH}

    _selector = ("all", "all")  # for font and font_size, which set every cell

    @property
    def _table(self) -> "TableShape":
        return self

    def _cells(self):
        return self._resolve(self._selector)

    @property
    def shape(self):
        """The python-pptx shape (a GraphicFrame) holding the table, or None
        while there's no table."""
        if self._fixed is not None:
            return self._fixed
        spot = self._slide._tables.get(self.name)
        return spot.shape if spot is not None else None

    @property
    def table(self):
        """The python-pptx table, or None while there's none."""
        shape = self.shape
        return shape.table if shape is not None else None

    @property
    def rows(self) -> int:
        """How many rows the table has, the header included (0 while there's none)."""
        return len(self.table.rows) if self.shape is not None else 0

    @property
    def columns(self) -> int:
        """How many columns the table has (0 while there's none)."""
        return len(self.table.columns) if self.shape is not None else 0

    @property
    def has_header(self) -> bool:
        """Whether the first row is a header."""
        if self.shape is None:
            return False
        return self.table._tbl.tblPr.get("firstRow") in ("1", "true")

    @property
    def height(self) -> Optional[float]:
        """The table's height in inches, as its rows' text needs."""
        return _inches(self.shape.height) if self.shape is not None else None

    @property
    def values(self) -> Optional[List[List[str]]]:
        """Every cell's text, as a list of rows; None while there's no table."""
        return self.cells.text if self.shape is not None else None

    def cell(self, row: int, column: int) -> Cells:
        """The cell in ``row`` and ``column`` (from 0; the header is row 0)."""
        return Cells(self, ((row,), (column,)))

    def row(self, row: int) -> Cells:
        """Row ``row``'s cells (from 0; the header is row 0; -1 is the last)."""
        return Cells(self, ((row,), "all"))

    def column(self, column: int) -> Cells:
        """Column ``column``'s cells, the header's included (from 0; -1 is the last)."""
        return Cells(self, ("all", (column,)))

    @property
    def header(self) -> Optional[Cells]:
        """The header row's cells, or None if the table has no header."""
        return Cells(self, ((0,), "all")) if self.has_header else None

    @property
    def body(self) -> Cells:
        """Every cell but the header's."""
        return Cells(self, ("body", "all"))

    @property
    def cells(self) -> Cells:
        """Every cell."""
        return Cells(self, ("all", "all"))

    @property
    def formatting(self) -> dict:
        """The table-wide formatting attributes and their values, as ``{name: value}``."""
        names = ["font", "font_size", *(n for n, v in vars(TableShape).items()
                                        if isinstance(v, _TableFormat) and v.listed)]
        return {name: getattr(self, name) for name in names}

    # ---------------------------------------------------------- internals

    def _grid(self, selector, strict: bool = True):
        """The cells ``selector`` picks, as a list of rows of python-pptx cells."""
        table = self.table
        if table is None:
            if strict:
                raise ValueError(f"Table {self.name!r} is empty: there are no cells to format; "
                                 "slide.set_table adds data")
            return []
        rows, columns = selector
        return [[table.cell(r, c) for c in self._pick(columns, len(table.columns), "column", strict)]
                for r in self._pick(rows, len(table.rows), "row", strict)]

    def _pick(self, spec, count: int, what: str, strict: bool):
        if spec == "all":
            return range(count)
        if spec == "body":
            return range(1 if self.has_header else 0, count)
        picked = []
        for i in spec:
            if not -count <= i < count:
                if strict:
                    raise IndexError(f"Table {self.name!r} has {count} {what}(s), no {what} {i}")
                continue
            picked.append(i % count)
        return picked

    def _resolve(self, selector, strict: bool = True):
        return [cell for row in self._grid(selector, strict) for cell in row]

    def _header_cells(self):
        return self._resolve(((0,), "all")) if self.has_header else []

    def _band_rows(self):
        body = self._grid(("body", "all"))
        return body[1::2]

    def _grid_state(self) -> dict:
        if self._fixed is not None:
            return self._fixed_grid
        return self._slide._table_grids.setdefault(self.name, default_grid())

    @property
    def _formats(self) -> list:
        if self._fixed is not None:
            return self._fixed_formats
        return self._slide._table_formats.setdefault(self.name, [])

    def _change(self, selector, name: str, value) -> None:
        """Set ``name`` to ``value`` on the cells ``selector`` picks (or the
        whole table), and remember it for a new table."""
        refit = (TableShape.__dict__[name].refit if selector == ("table",) else _CELL_ATTRIBUTES[name][3])
        if self.shape is not None:
            self._write(selector, name, value, strict=True)  # first: a value it can't take isn't kept
        self._formats.append((selector, name, value))
        if self.shape is not None and refit:
            self._refit()

    def _write(self, selector, name: str, value, strict: bool) -> None:
        if selector == ("table",):
            TableShape.__dict__[name].write(self, value)
        else:
            write_cells(self._resolve(selector, strict), name, value)

    def _reapply(self) -> None:
        """Set what was set on this table on its new table, in the same order;
        rows and columns it doesn't have are skipped."""
        if self.shape is None:
            return
        for selector, name, value in self._formats:
            try:
                self._write(selector, name, value, strict=False)
            except _NothingToChange:
                pass

    def _refit(self) -> None:
        if self._fixed is not None:
            self._slide._deck._fit_table(self._slide.pptx, self._fixed, None, self._slide._index, natural=False)
        else:
            spot = self._slide._tables[self.name]
            self._slide._deck._fit_table(self._slide.pptx, spot.shape, spot.box.height, self._slide._index)

    def __repr__(self) -> str:
        if self.shape is None:
            return f"TableShape({self.name!r}, empty)"
        values = [f"{n}={v!r}" for n, v in self.formatting.items() if v is not None and n != "column_widths"]
        return f"TableShape({', '.join([repr(self.name), f'{self.rows} x {self.columns}', *values])})"


def default_grid() -> dict:
    """The lines a new table has: between and around its rows."""
    return {"grid": "horizontal", "grid_color": GRID, "grid_width": GRID_WIDTH}


# ------------------------------------------------------------------- build


def build_table(pptx_slide, box, table: Table, theme, text_options: dict, *, size: Optional[float] = None):
    """A new table on ``pptx_slide`` with ``table``'s data, as wide as ``box``
    and at its top left, in the default look (see :class:`TableShape`).
    Its rows are as tall as one line; :meth:`Deck._fit_table` fits them."""
    from pptx.enum.text import MSO_ANCHOR

    from .text import fill_text_frame
    from .theme import TextStyle

    rows, columns = table.rows, table.columns
    line = Pt((size or theme.table_size) * 1.2) + Inches(0.1)
    frame = pptx_slide.shapes.add_table(rows, columns, box.left, box.top, box.width, line * rows)
    tbl = frame.table
    tbl_pr = tbl._tbl.tblPr
    # No PowerPoint table style: every cell's look is its own, so each
    # program shows the same table.
    for flag in ("firstRow", "bandRow"):
        tbl_pr.attrib.pop(flag, None)
    if table.has_header:
        tbl_pr.set("firstRow", "1")
    style = tbl_pr.find(qn("a:tableStyleId"))
    if style is None:
        style = tbl_pr.makeelement(qn("a:tableStyleId"), {})
        tbl_pr.append(style)
    style.text = NO_STYLE

    for column, width in zip(tbl.columns, column_widths(table, box.width)):
        column.width = width
    body = (TextStyle(font=theme.font, size=theme.table_size, color=theme.text_color)
            .merged(theme.style("table")).merged(TextStyle(size=size)))
    header = body.merged(theme.style("table_header")).merged(TextStyle(size=size))
    first = 1 if table.has_header else 0
    for r, row in enumerate(table.cells):
        is_header = table.has_header and r == 0
        look = header if is_header else body
        for c, value in enumerate(row):
            cell = tbl.cell(r, c)
            align = "right" if table.numeric[c] else (look.align or "left")
            fill_text_frame(cell.text_frame, value, style=look, align=_ALIGNS[align], **text_options)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if is_header:
                _write_cell_fill(cell, theme.accent_color)
            elif (r - first) % 2 == 1:
                _write_cell_fill(cell, BAND)
        tbl.rows[r].height = line
    draw_grid(tbl, "horizontal", GRID, GRID_WIDTH)
    return frame


def column_widths(table: Table, total: int) -> List[int]:
    """Column widths (EMU) adding up to ``total``, in proportion to each
    column's longest line of text, within reason."""
    weights = []
    for c in range(table.columns):
        longest = max(len(line) for row in table.cells for line in (plain_text(row[c]) or " ").split("\n"))
        weights.append(min(max(longest, 4), 40))
    widths = [int(total * w / sum(weights)) for w in weights]
    widths[-1] += total - sum(widths)
    return widths


def found_tables(slide) -> dict:
    """The tables on a slide unideck didn't make, as :class:`TableShape`
    views named "table", "table_2", ... in reading order."""
    from .slide_copy import _reading_order

    taken = [(shape, (shape.left or 0, shape.top or 0, shape.width or 0, shape.height or 0))
             for shape in slide.pptx.shapes if getattr(shape, "has_table", False) and shape.has_table]
    names = {}
    for i, (shape, _) in enumerate(_reading_order(taken), 1):
        name = "table" if i == 1 else f"table_{i}"
        names[name] = TableShape(slide, name, shape)
    return names
