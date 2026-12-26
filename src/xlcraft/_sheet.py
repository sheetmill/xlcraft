"""A sheet of a workbook being edited (private module)."""

from __future__ import annotations

import contextlib
import csv
import dataclasses
import datetime as dt
import functools
import io
import itertools
import math
import re
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable, Collection, Iterable, Mapping, Sequence
from collections.abc import Set as AbstractSet
from dataclasses import dataclass, field
from os import PathLike
from typing import TYPE_CHECKING, Any, Literal, cast

import xlformat
import xlio
import xlio.edit
import xlio.presets
import xlrecalc
from xlrecalc import pivot, structure

from xlcraft import (
    _chart_caches,
    _chart_change,
    _chart_extras,
    _chart_refs,
    _filter,
    _held,
    _lost,
    _pivot_blocked,
    _pivot_calculated,
    _pivot_change,
    _pivot_labels,
    _pivot_regroup,
    _pivot_share,
    _pivot_stale,
    _pivot_view,
    _pivots,
    _reading,
    _validate,
    dv,
    filters,
)
from xlcraft._chart_add import ChartSeries, DataLabels
from xlcraft._chart_extras import ErrorBars, Gradient, Trendline
from xlcraft._chart_view import ChartAxis, ChartView
from xlcraft._convert import change, file_value
from xlcraft._errors import Notice, RefusedError, UnsupportedError
from xlcraft._frames import frame_cells
from xlcraft._layout import (
    MAX_HEIGHT,
    MAX_WIDTH,
    Layout,
    _platform_name,
    column_span,
    font_spec,
    merged_estimates,
    note_box,
    picture_box,
    row_span,
    stored_height,
)
from xlcraft._measure import FALLBACK, NO_METRICS, Estimates
from xlcraft._page import HeaderFooter, Margins, header_footer_code
from xlcraft._pictures import fitted, natural_size, print_mark, read_image
from xlcraft._pivot_spec import (
    UNCHANGED,
    CalculatedItem,
    Item,
    PivotField,
    PivotFilter,
    PivotGroup,
    PivotSort,
    PivotValue,
    Unchanged,
)
from xlcraft._pivot_state import PivotState
from xlcraft._pivot_view import PivotTableView
from xlcraft._read import ResolvedFormat, resolved
from xlcraft._refs import (
    MAX_COLUMN,
    MAX_ROW,
    CellValue,
    Line,
    Rows,
    address,
    area,
    cell_position,
    column_number,
    rows_of,
    split_sheet,
)
from xlcraft._rules import conditional, validation
from xlcraft._sort import SortKey, icons, key_line
from xlcraft._sort import order as sort_order
from xlcraft._structure import Lines
from xlcraft._styles import (
    Alignment,
    Border,
    Color,
    Fill,
    Font,
    Protection,
    SheetState,
    Side,
    ThemeColor,
)
from xlcraft._viewer import Viewer

if TYPE_CHECKING:
    from xlcraft._workbook import Workbook

__all__ = ["CellView", "Sheet"]

# a pivot table's own formats, conditional or of its cells
_FORMAT = re.compile(rb"<(?:\w+:)?(?:format|conditionalFormat)\b")
builtins_range = range  # the methods' parameter ``range`` names a range of cells
Cells = set[tuple[int, int]]  # ``set`` is also a method of Sheet

ClearWhat = Literal["contents", "formats", "all", "notes", "hyperlinks"]
Dialect = Literal["excel-tab", "excel"]
Entry = Literal["typed", "pasted"]


def _value(value: object) -> CellValue:
    """The formula engine's value as this package gives it (numbers stay ``float``)."""
    return value  # type: ignore[return-value]


def _find_pattern(what: str, match_case: bool) -> re.Pattern[str]:
    """Find's ``what`` as a pattern (capture ``replace_more``).

    ``*`` is as few characters as it can be, ``?`` one, ``~`` before either (or itself) that
    character.
    """
    if what == "":
        raise ValueError("what to find is empty")
    parts = []
    i = 0
    while i < len(what):
        ch = what[i]
        if ch == "~" and i + 1 < len(what) and what[i + 1] in "*?~":
            parts.append(re.escape(what[i + 1]))
            i += 2
            continue
        parts.append(".*?" if ch == "*" else "." if ch == "?" else re.escape(ch))
        i += 1
    return re.compile("".join(parts), re.S | (0 if match_case else re.I))


def _bar_text(value: object, code: str, date1904: bool, viewer: Viewer) -> str:
    """A constant as the formula bar shows it, in the viewer's region.

    A number without its format, a date as ``m/d/yyyy`` (capture ``replace_more``), its year in
    four digits on the Mac too, ``TRUE``, an error's code, text itself. Under Germany's settings
    1.5 is ``1,5`` and a date ``01.02.2026`` (capture ``region_edits``).
    """
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, xlrecalc.ErrorValue):
        return value.text
    if isinstance(value, float):
        if xlformat.NumberFormat.parse(code).is_date and value >= 1:
            text = xlformat.format_value(
                value, viewer.bar_date, date1904=date1904, **viewer.options
            )
            if value != int(value):
                text += " " + xlformat.format_value(
                    value, str(viewer.regional_settings.time), date1904=date1904, **viewer.options
                )
            return text
        text = f"{value:.15g}".replace(".", str(viewer.regional_settings.decimal_separator))
        return text.replace("e+", "E+").replace("e-", "E-")
    return str(value)


def _text(value: object, code: str, date1904: bool, viewer: Viewer) -> str:
    """``value`` as Excel copies it under number format ``code``."""
    if value is None:
        return ""
    if isinstance(value, xlrecalc.ErrorValue):
        value = xlformat.ExcelError(value.text, value.error_type)
    return xlformat.format_cell(
        value,
        code,
        date1904=date1904,
        **viewer.options,
    ).full_text


_PivotChange = Callable[[xlio.PivotTable, "list[tuple[Any, ...]]"], xlio.PivotTable]
"""An edit of a pivot table: it, and its cache's records, to it as edited."""


def _is_size(value: object) -> bool:
    """A finite number."""
    return isinstance(value, int | float) and not isinstance(value, bool) and math.isfinite(value)


def _has_time(value: object) -> bool:
    return isinstance(value, dt.datetime) and value.time() != dt.time()


def _shown(cell: CellView) -> str:
    return cell.text


def _checked_text(text: object) -> str:
    if not isinstance(text, str):
        raise TypeError(f"a text is entered as a str: {type(text).__name__}")
    return text


def _is_text_format(code: int | str) -> bool:
    """Whether number format ``code`` is Text (``@``), which keeps anything typed as text."""
    return code == 49 or (isinstance(code, str) and code.split(";")[0].strip() == "@")


def text_fields(text: str) -> list[list[str]]:
    """Text as Excel's paste splits it: rows of fields, each as it stands (quotes kept).

    A tab ends a field and a line break (LF, CR LF or CR) a row; a last CR LF or CR adds no row,
    a last LF an empty one (capture ``trailing_breaks``, both platforms).
    A field that starts with a double quote runs to the quote that closes it (``""`` inside
    is a quote), tabs and line breaks included; the quotes stay for :func:`xlio.convert_text`
    to take off, as it does for a pasted field.
    """
    rows: list[list[str]] = []
    row: list[str] = []
    field: list[str] = []
    quoted = False
    i, n = 0, len(text)
    while i < n:
        ch = text[i]
        if quoted:
            if ch == '"' and text[i + 1 : i + 2] == '"':
                field.append('""')
                i += 2
                continue
            quoted = ch != '"'
            field.append(ch)
        elif ch == '"' and not field:
            quoted = True
            field.append(ch)
        elif ch == "\t":
            row.append("".join(field))
            field = []
        elif ch in "\r\n":
            row.append("".join(field))
            rows.append(row)
            row, field = [], []
            if ch == "\r" and text[i + 1 : i + 2] == "\n":
                i += 1
        else:
            field.append(ch)
        i += 1
    if field or row or (text.endswith("\n") and not text.endswith("\r\n")):
        row.append("".join(field))
        rows.append(row)
    return rows


def _measured(value: object) -> object:
    """A cell's value as xlformat takes it."""
    if isinstance(value, xlrecalc.ErrorValue):
        return xlformat.ExcelError(value.text, value.error_type)
    return value


def _autofit_text(view: CellView, workbook: Workbook, code: str | None = None) -> str:
    """The text Excel's autofit measures for the cell (xlformat's ``autofit_text``)."""
    value: object = view.value
    if value is None:
        return ""
    return xlformat.format_cell(
        _measured(value),
        code or view.format.number_format,
        date1904=workbook.date1904,
        **workbook._viewer.options,
    ).autofit_text


def _moved_span(first: int, last: int, lines: Lines) -> tuple[int, int] | None:
    """Lines ``first`` to ``last`` after an edit of whole lines; ``None``: all deleted."""
    if lines.count > 0:
        return first + (lines.count if first >= lines.at else 0), last + (
            lines.count if last >= lines.at else 0
        )
    at, gone = lines.at, -lines.count
    new_first = first if first < at else (first - gone if first >= at + gone else at)
    new_last = last if last < at else (last - gone if last >= at + gone else at - 1)
    return (new_first, new_last) if new_first <= new_last else None


# A table part's opening tag, for its range and its header and total row counts.
_TABLE_TAG = re.compile(rb"<(?:[\w.-]+:)?table\b[^>]*>")


def _data_rows(table_xml: bytes) -> tuple[int, int, int, int] | None:
    """A table's data rows and columns (r1, c1, r2, c2), or ``None`` when it has none."""
    tag = _TABLE_TAG.search(table_xml)
    if tag is None:
        return None
    attrs = dict(re.findall(rb'\s([\w:]+)="([^"]*)"', tag[0]))
    if b"ref" not in attrs:
        return None
    r1, c1, r2, c2 = area(attrs[b"ref"].decode())
    r1 += int(attrs.get(b"headerRowCount", b"1"))
    r2 -= int(attrs.get(b"totalsRowCount", b"0"))
    return (r1, c1, r2, c2) if r1 <= r2 else None


# Where a part holds formulas: cells' and charts' ``f``, rules' ``formula``, validation's
# ``formula1``/``formula2``, the extension's ``xm:f``, and defined names.
_FORMULA_TEXT = re.compile(
    r"<(?:\w+:)?(f|formula|formula1|formula2|definedName)\b[^>]*>(.*?)</(?:\w+:)?\1>", re.S
)
_LITERAL = re.compile(r'"(?:[^"]|"")*"')


# protect()'s keywords as the refusal codes name them -> SheetProtection's forbidding flags
_FORBIDS = {
    "format_cells": "format_cells", "format_columns": "format_columns",
    "format_rows": "format_rows", "insert_columns": "insert_columns",
    "insert_rows": "insert_rows", "insert_hyperlinks": "insert_hyperlinks",
    "delete_columns": "delete_columns", "delete_rows": "delete_rows", "edit_objects": "objects",
    "use_autofilter": "auto_filter",
}  # fmt: skip

_NO_CF: Any = object()  # no conditional format sets this color


def _row_runs(rows: Iterable[int]) -> list[tuple[int, int]]:
    """Consecutive rows as (first, last) runs."""
    out: list[tuple[int, int]] = []
    for r in sorted(rows):
        if out and out[-1][1] == r - 1:
            out[-1] = (out[-1][0], r)
        else:
            out.append((r, r))
    return out


def _wants_color(criterion: object) -> bool:
    return isinstance(criterion, (filters.CellColor, filters.FontColor))


def _frozen(freeze_panes: Any) -> tuple[int, int] | None:
    """``to_excel``'s ``freeze_panes``: the rows and columns to freeze, or ``None``."""
    if freeze_panes is None:
        return None
    if not (
        isinstance(freeze_panes, tuple)
        and len(freeze_panes) == 2
        and all(isinstance(n, int) and not isinstance(n, bool) for n in freeze_panes)
    ):
        raise ValueError(
            "freeze_panes must be of form (row, column) where row and column are integers"
        )  # pandas' message
    rows, columns = freeze_panes
    if rows < 0 or columns < 0:
        raise ValueError(f"freeze_panes counts from 0: {freeze_panes}")
    return None if rows == columns == 0 else (rows, columns)


# a cell reference in a formula's text, with its sheet's name if it has one
_CELL_REF = re.compile(
    r"(?:(?P<sheet>'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?(?<![\w.$])(?P<cell>\$?[A-Za-z]{1,3}\$?\d{1,7})(?![\w(])"
)
_NORMAL_MARGINS = {"left": 0.7, "right": 0.7, "top": 0.75, "bottom": 0.75, "header": 0.3,
                   "footer": 0.3}  # fmt: skip


def _box_text(box: Sequence[int]) -> str:
    """``B6:D6``, or ``D6`` for one cell."""
    r1, c1, r2, c2 = box
    one = address(r1, c1)
    return one if (r1, c1) == (r2, c2) else f"{one}:{address(r2, c2)}"


def _box_cells(boxes: Iterable[Sequence[int]]) -> set[tuple[int, int]]:
    """The cells of ``boxes``, each ``(first_row, first_column, last_row, last_column)``."""
    return {
        (r, c) for r1, c1, r2, c2 in boxes for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)
    }


def _quoted_sheet(name: str) -> str:
    """A sheet's name as a reference writes it, quoted where Excel quotes it."""
    if name.replace("_", "a").isalnum() and not name[0].isdigit():
        return name
    return "'" + name.replace("'", "''") + "'"


def _spans(lines: list[int]) -> list[tuple[int, int]]:
    """Sorted line numbers as runs of consecutive lines, each (first, last)."""
    out: list[tuple[int, int]] = []
    for n in lines:
        if out and out[-1][1] == n - 1:
            out[-1] = (out[-1][0], n)
        else:
            out.append((n, n))
    return out


def _runs(first: int, last: int, have: Mapping[int, object]) -> list[tuple[int, int, bool]]:
    """Columns ``first`` to ``last`` in runs alike in whether ``have`` holds them."""
    runs: list[tuple[int, int, bool]] = []
    own = sorted(c for c in have if first <= c <= last)
    at = first
    for c in own:
        if c > at:
            runs.append((at, c - 1, False))
        if runs and runs[-1][2] and runs[-1][1] == c - 1:
            runs[-1] = (runs[-1][0], c, True)
        else:
            runs.append((c, c, True))
        at = c + 1
    if at <= last:
        runs.append((at, last, False))
    return runs


@dataclass(frozen=True, slots=True)
class CellView:
    """A read-only view of one cell, as :meth:`Sheet.cells` gives it."""

    value: CellValue
    """The cell's value; a formula's result."""
    formula: str | None
    """The formula as the formula bar shows it (``"=SUM(B1:B2)"``), or ``None``."""
    text: str
    """The text Excel copies for the cell, the value as its number format displays it in full."""
    format: ResolvedFormat
    """The cell's format, every part resolved, in snake case."""
    _raw: xlio.CellFormat = field(repr=False, compare=False)
    """xlio's record of the format, in the file's spellings (for this package's measuring)."""


def _bold(fmt: xlio.CellFormat) -> xlio.CellFormat:
    """``fmt`` in bold."""
    if fmt.font is None:
        return fmt
    return dataclasses.replace(fmt, font=dataclasses.replace(fmt.font, bold=True))


def _general_number(view: CellView) -> bool:
    """Whether the cell shows a number under the plain General format."""
    fmt = view._raw
    return (
        _plain_number(view.value)
        and fmt.number_format_id == 0
        and fmt.number_format in (None, "General")
    )


def _plain_number(value: object) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


def _xml_attr(text: str) -> bytes:
    """``text`` as an attribute's value is written in a part."""
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    ).encode()


def _pivot_tables(
    held: Sequence[tuple[str, tuple[int, int, int, int]]],
) -> list[tuple[str, list[tuple[int, int, int, int]]]]:
    """Each pivot table's name and cells, in the order the sheet holds them."""
    out: dict[str, list[tuple[int, int, int, int]]] = {}
    for name, box in held:
        out.setdefault(name, []).append(box)
    return list(out.items())


MAX_COLUMN_NAME = 255
"""The most characters a table column's name has in Excel (capture ``overwrites_7``)."""


def _free_name(text: str, names: Sequence[str]) -> str:
    """A table column's name from its header's text, given the other columns' names."""
    used = {name.casefold() for name in names}
    if text and text.casefold() not in used:
        return text
    n = 2 if text else 1
    while f"{text or 'Column'}{n}".casefold() in used:
        n += 1
    return f"{text or 'Column'}{n}"


def _inside(ref: str, row: int, column: int) -> bool:
    r1, c1, r2, c2 = area(ref)
    return r1 <= row <= r2 and c1 <= column <= c2


@dataclass(frozen=True, slots=True)
class _ChartOptions:
    """:meth:`Sheet.add_chart`'s options, those of the chart's place and name aside."""

    series: Sequence[ChartSeries] | None = None
    series_in: Literal["rows", "columns"] | None = None
    grouping: str | None = None
    title: str | None = "auto"
    legend: str | None = "auto"
    category_axis: ChartAxis | None = None
    value_axis: ChartAxis | None = None
    secondary_axis: ChartAxis | None = None
    x_axis: ChartAxis | None = None
    y_axis: ChartAxis | None = None
    gap_width: int | None = None
    overlap: int | None = None
    vary_colors: bool | None = None
    markers: bool | None = None
    smooth: bool | None = None
    lines: bool | None = None
    data_labels: DataLabels | None = None
    hole_size: int | None = None


class Sheet:
    """A sheet of a :class:`~xlcraft.Workbook` being edited. Get one with ``workbook[name]``.

    Cells and ranges are named as Excel names them (``"B2"``, ``"B2:D10"``, ``"B:D"``, ``"3:5"``);
    rows and columns as numbers from 1 or as text (``8`` or ``"8"``, ``3`` or ``"C"``). An edit
    either is made in full or raises and changes nothing. Edits return ``None``, except those
    that create something.
    """

    def __init__(self, workbook: Workbook, name: str) -> None:
        self._workbook = workbook
        self._name = name
        self.edited: set[tuple[int, int]] = set()
        # cells to compute again that no edit wrote: those a structural edit moved or may reach
        self.marked: set[tuple[int, int]] = set()
        """The cells whose content this workbook's edits changed (for the recalculation)."""
        self._cells: dict[tuple[int, int], tuple[int, bool]] | None = None
        self._formulas: set[tuple[int, int]] | None = None
        self._styled: dict[tuple[int, int], int] = {}  # formats this workbook's edits gave cells
        # for the refits at the save: cells whose column may widen (typed numbers, numbers given
        # a number format), rows to refit (a typed line break, a font or alignment change)
        self.widen_cells: set[tuple[int, int]] = set()
        self.fit_rows: set[int] = set()
        # rows of fit_rows fitted by their fonts alone, their marks kept but not counted: on the
        # Mac, whole rows given a style whose only marking edge is medium (capture border_lines)
        # merges made here (xlio has no undo for them)
        self._merged: set[tuple[int, int, int, int]] = set()
        self._hidden_spans: set[tuple[int, int]] = set()  # columns hidden by this session
        self._held_in: tuple[object, _held.Held] | None = None  # by the package it was read from
        # the sheet's validation rules, by the package they were read from
        self._rules_in: tuple[object, list[xlio.DataValidation], dict[str, str]] | None = None
        self._headers: set[tuple[int, int]] = set()  # tables' header cells written, to be settled
        # protection: the sheet's as the edits leave it (read once), and the session's
        # user-interface-only setting, which a save does not keep (capture ui_only)
        self._protection_state: list[xlio.SheetProtection | None] | None = None
        self._ui_only = False
        self.entered: dict[tuple[int, int], str] = {}
        """The formulas entered as typed (``"=A1:A3"``), which the formula engine reads as typed."""
        # When Excel fits a row it lays its wrapped cells out at their columns' widths then, and
        # a width changed later does not refit it (xlformat's capture wrap_fit): a clock
        # orders the row fits and the width changes, so a fit or an AutoFit can use the widths
        # of its time.
        self._clock = 0
        self._row_fitted: dict[int, int] = {}  # row -> when Excel fitted it (0: before the edit)
        self._width_log: list[tuple[int, int, int, float]] = []  # when, columns, width
        self._estimates: Estimates = {}  # the fonts columns were fitted in other faces than
        # the columns' widths before the first width change: (default, those set apart)
        self._opened: tuple[float, dict[int, float]] | None = None
        self._deleted = False

    def _cell_info(self) -> dict[tuple[int, int], tuple[int, bool]]:
        """Each cell's format index and whether it holds a formula, read once, kept current.

        Read only for edits that need a cell's format (a date, :meth:`format`): one pass over
        the sheet's cells.
        """
        if self._cells is None:
            with self._workbook._unshared(self._workbook._pkg.workbook) as book:
                self._cells = {
                    (c.row, c.column): (self._styled.get((c.row, c.column), c.style), False)
                    for c in book.sheet(self._name).cells()
                }
            for at in self._formula_cells():
                self._cells[at] = (self._cells.get(at, (0, False))[0], True)
            for at, style in self._styled.items():
                self._cells.setdefault(at, (style, False))
        return self._cells

    def _formula_cells(self) -> set[tuple[int, int]]:
        """The cells holding a formula, read once (xlio's formulas-only pass), kept current."""
        if self._formulas is None:
            with self._workbook._unshared(self._workbook._pkg.workbook) as book:
                self._formulas = {(f.row, f.column) for f in book.sheet(self._name).formulas()}
        return self._formulas

    def _ref(self, ref: str) -> str:
        """``ref`` on this sheet, as the formula engine names it."""
        name = self._name
        if not (name.replace("_", "a").isalnum() and not name[0].isdigit()):
            name = "'" + name.replace("'", "''") + "'"
        return f"{name}!{ref}"

    def _formats(
        self, data: bytes, ref: str
    ) -> tuple[dict[tuple[int, int] | None, xlio.CellFormat], xlio.Font | None]:
        """The formats of the cells in ``ref`` that have one, and the workbook's Normal font.

        The key ``None`` holds the default format.
        """
        with _reading.shared(data) as book:
            styles = book.styles
            formats = styles.cell_formats
            out: dict[tuple[int, int] | None, xlio.CellFormat] = {None: formats[0]}
            for c in _reading.cells(book, self._name, ref):
                if c.style < len(formats):
                    out[(c.row, c.column)] = formats[c.style]
            normal = next((s for s in styles.cell_styles if s.builtin_id == 0), None)
            xf = normal.xf_id if normal is not None else 0
            style_formats = styles.cell_style_formats
            font = style_formats[xf].font if xf < len(style_formats) else None
        return out, font

    def _xlio(self) -> xlio.edit.Sheet:
        if self._deleted:
            raise KeyError(f"the sheet {self._name!r} was deleted")
        return self._workbook._pkg.sheet(self._name)

    def _edit_lines(self, rows: bool, at: Line, count: int, *, insert: bool) -> None:
        """Whole rows or columns inserted before ``at``, or deleted from it."""
        first, last = row_span(at) if rows else column_span(at)
        if first != last:
            raise ValueError(f"give one {'row' if rows else 'column'} and a count: {at!r}")
        if isinstance(count, bool) or not isinstance(count, int) or count < 1:
            raise ValueError(f"count must be a whole number from 1: {count!r}")
        kind = "rows" if rows else "columns"
        make = getattr(structure.Edit, f"{'insert' if insert else 'delete'}_{kind}")
        edit = make(self._name, first, count)
        lines = Lines(rows, first, count if insert else -count)
        self._workbook._structural(edit, sheet=self._name, lines=lines)

    def _edit_cells(self, range: str, shift: str, *, insert: bool) -> None:
        """Cells inserted into ``range`` or deleted from it, the others shifted."""
        shifts = ("down", "right") if insert else ("up", "left")
        if shift not in shifts:
            raise ValueError(f"shift must be {shifts[0]!r} or {shifts[1]!r}: {shift!r}")
        r1, c1, r2, c2 = area(range)
        if (r1, r2) == (1, MAX_ROW) or (c1, c2) == (1, MAX_COLUMN):
            raise ValueError(f"{range!r} is whole rows or columns: insert or delete those")
        rows = shift in ("down", "up")
        at, count, span = (r1, r2 - r1 + 1, (c1, c2)) if rows else (c1, c2 - c1 + 1, (r1, r2))
        kind = "rows" if rows else "columns"
        make = getattr(structure.Edit, f"{'insert' if insert else 'delete'}_{kind}")
        edit = make(self._name, at, count, span)
        lines = Lines(rows, at, count if insert else -count, span)
        self._workbook._structural(edit, sheet=self._name, lines=lines)

    def _after_structural(self, made: structure.Edit, lines: Lines | None) -> None:
        """Move this sheet's own records after a structural edit (``lines``: on this sheet).

        Formulas typed here are moved as the file's are; with ``lines``, every record keyed by
        a place moves with its cells, and a record of cells deleted goes, as Excel's cells do.
        """
        self._cells = None
        self._formulas = None
        self.entered = {
            at: "=" + structure.move(text[1:], made, host=self._name, legacy=False,
                                     cell=address(*at))
            for at, text in self.entered.items()
        }  # fmt: skip
        if lines is None:
            return

        def cells(keys: Iterable[tuple[int, int]]) -> dict[tuple[int, int], tuple[int, int]]:
            moved = {at: lines.cell(*at) for at in keys}
            return {at: new for at, new in moved.items() if new is not None}

        self.edited = set(cells(self.edited).values())
        self.marked = set(cells(self.marked).values())
        self.widen_cells = set(cells(self.widen_cells).values())
        self.entered = {new: self.entered[at] for at, new in cells(self.entered).items()}
        self._styled = {new: self._styled[at] for at, new in cells(self._styled).items()}
        merged = set()
        for r1, c1, r2, c2 in self._merged:
            a, b = lines.cell(r1, c1), lines.cell(r2, c2)
            if a is not None and b is not None:
                merged.add((*a, *b))
        self._merged = merged
        if not lines.whole:
            # cells shifted: rows and columns keep their places and sizes, and a row whose cells
            # moved refits (capture structure_accept, Windows: a wrapped text moved into a
            # narrower column)
            if lines.rows:
                last = max(self._layout().last_row, lines.at)
                refit = builtins_range(lines.at, last + max(lines.count, 0) + 1)
            else:
                assert lines.span is not None
                refit = builtins_range(lines.span[0], lines.span[1] + 1)
            self.fit_rows.update(refit)
            self._note_row_fits(refit)
            return
        if lines.rows:
            self.fit_rows = {n for r in self.fit_rows if (n := lines.line(r)) is not None}
            self._row_fitted = {
                n: t for r, t in self._row_fitted.items() if (n := lines.line(r)) is not None
            }
            return
        log = []
        for time, first, last, width in self._width_log:
            span = _moved_span(first, last, lines)
            if span is not None:
                log.append((time, *span, width))
        self._width_log = log
        if self._opened is not None:
            default, widths = self._opened
            self._opened = (
                default,
                {n: w for c, w in widths.items() if (n := lines.line(c)) is not None},
            )

    def _write(
        self, row: int, column: int, value: CellValue, number_format: str | int | None
    ) -> None:
        stored, date_format = file_value(value, date1904=self._workbook.date1904)
        code = number_format or date_format
        if not self._free_spill(row, column, stored is None):
            return  # a spilled cell emptied: as in Excel, nothing
        if (row, column) in self._held().headers:
            self._headers.add((row, column))
        self._formula_cells().discard((row, column))
        self.entered.pop((row, column), None)
        self.widen_cells.discard((row, column))
        if code is None:
            self._xlio().set(row, column, stored)
            if self._cells is not None:
                self._cells[(row, column)] = (self._cells.get((row, column), (0, False))[0], False)
        else:
            cells = self._cell_info()
            style = cells.get((row, column), (0, False))[0]
            if number_format is not None or self._workbook._is_general(style):
                base = style
                style = self._workbook._pkg.styles.cell_format(base, change(number_format=code))
                self._workbook._note_format(style, base, code)
                self._styled[(row, column)] = style
            self._xlio().set(row, column, stored, style=style)
            cells[(row, column)] = (style, False)
        self.edited.add((row, column))
        self._workbook._edited()

    @property
    def name(self) -> str:
        """The sheet's name, as its tab shows it."""
        return self._name

    @property
    def index(self) -> int:
        """The sheet's position among the tabs, from 0 (chart sheets counted)."""
        return self._workbook._tabs()[0].index(self._name)

    @property
    def visibility(self) -> SheetState:
        """``"visible"``, ``"hidden"`` or ``"very_hidden"``."""
        _, _, states = self._workbook._tabs()
        return "very_hidden" if states[self._name] == "veryHidden" else states[self._name]  # type: ignore[return-value]

    # Values in -------------------------------------------------------------------------------

    def set(self, ref: str, value: CellValue, *, number_format: str | int | None = None) -> None:
        """Give the cell a constant; ``None`` empties it.

        Route: the object model's ``Range.Value``, what a script's assignment stores; to read the
        text as typed, as a person enters it, use :meth:`enter`.

        A text is always a text, ``"=A1"`` included: use :meth:`set_formula` for a formula, or
        :meth:`enter` for text to read as Excel reads what is typed. A ``date``, ``datetime``
        or ``time`` gets the number format Excel gives a typed date or time, unless
        ``number_format`` gives another: a format's code (``"0.00%"``) or a built-in format's id
        (``xlcraft.BuiltinFormat``).

        A value in a cell that another cell's formula spills into blocks the spill: the formula
        shows ``#SPILL!``, as in Excel, until the cell is empty again. ``None`` there changes
        nothing (capture ``overwrites``, both platforms).

        What is written into a table's header cell names the column: a text as Excel shows it, with
        a number after it where another column has the name, and ``Column1`` or the next number free
        where the cell is emptied. A formula there becomes the text ``0``, as Excel writes it, and
        the notice ``table.header_formula`` names the cell. Formulas that name the column follow
        (capture ``overwrites_2``, both platforms).

        Written over a pivot table's label, a value changes the table as Excel changes it (captures
        ``overwrites`` and ``overwrites_6``, both platforms), on a table in the compact form with
        one row field, at most one column field and one value: an item takes the text as its caption
        (:meth:`change_pivot_field`'s ``item_captions``), unless another item of the field shows it,
        in any case, which then moves to this item's place, the others moving down, with the notice
        ``pivot.item_moved``; the value's caption is renamed, unless a field has the name; the Row
        Labels header, the Column Labels header and a Grand Total take the text as
        ``row_header_caption``, ``column_header_caption`` and ``grand_total_caption``
        (:meth:`change_pivot_table`); a report filter's label takes it as the field's caption,
        unless it is the name of a field on the rows or columns, which then moves to the report
        filters before it, with the notice ``pivot.field_moved``; its choice cell chooses the item
        that shows it. A number names a label by its text. Excel refuses an empty label, a value's
        caption a field has and a choice that is no item; over other tables' labels, or on a
        protected sheet, the value is refused as over any other cell of a pivot table
        (``range.pivot_table``). :meth:`set_values`, :meth:`enter`, :meth:`enter_values` and
        :meth:`write_text` do the same for one cell.

        Raises:
            RefusedError: ``range.legacy_array``: the cell is part of an array formula entered with
                Ctrl+Shift+Enter, which Excel lets no one change (give its whole range);
                ``range.pivot_table``: it is one of a pivot table's value cells, which Excel
                refuses too, or a label Excel refuses the value for (above);
                ``table.column_long``: a text over 255 characters for a table's header cell,
                which Excel cuts (capture ``overwrites_7``): refused, a departure from Excel.
            UnsupportedError: ``pivot.change``: another field's name over a report filter's label
                where that field is not on the rows or columns. Nothing is changed.
            TypeError: Not a value a cell holds.
            ValueError: Not a cell's address, or a value Excel does not hold (a number that is
                not finite, a text over 32,767 characters).
        """
        row, column = cell_position(ref)
        if number_format is None and self._pivot_label_typed(row, column, value):
            return
        self._guard_cells(range_of=ref)
        self._refuse_long_headers([((row, column), value)])
        self._write(row, column, value, number_format)
        self._settle_headers()

    def set_values(self, top_left: str, rows: Rows) -> None:
        """Give a block of cells constants, as :meth:`set` gives one, from ``top_left``.

        Route: the object model's ``Range.Value``, as :meth:`set`; :meth:`enter_values` types
        each text instead.

        Raises:
            RefusedError: As for :meth:`set`; the block may hold a whole array formula, which it
                replaces. Nothing is written.
            TypeError: A row is a ``str`` rather than an iterable of values.
        """
        top, left = cell_position(top_left)
        given: Iterable[Iterable[Any]] = rows_of(rows)
        held = self._held()
        if self._guarded() or held.arrays or held.pivots or held.headers:
            # every value read first: a refusal writes nothing
            block = [list(row) for row in given]
            if [len(row) for row in block] == [1] and self._pivot_label_typed(
                top, left, block[0][0]
            ):
                return
            width = max((len(row) for row in block), default=0)
            if block and width:
                self._guard_cells(box=(top, left, top + len(block) - 1, left + width - 1))
            self._refuse_long_headers(
                ((top + r, left + c), v) for r, row in enumerate(block) for c, v in enumerate(row)
            )
            given = block
        for r, row in enumerate(given):
            for c, value in enumerate(row):
                if top + r > MAX_ROW or left + c > MAX_COLUMN:
                    raise ValueError(f"the values reach past the sheet's last cell from {top_left}")
                self._write(top + r, left + c, value, None)
        self._settle_headers()

    def enter(self, ref: str, text: str) -> None:
        """Put text into the cell as if it were typed there and entered.

        As Excel stores what is typed (xlio's :func:`~xlio.convert_text`, from captures of
        typing on both platforms): ``=`` starts a formula, and so does ``+`` or ``-`` before
        one (``+1+1`` is ``=1+1``); numbers, dates, times, percentages, currencies and fractions
        convert, taking a number format where Excel gives one; ``'`` before the text keeps the
        rest as text and marks the cell (its quote prefix; a cell keeps the mark whatever is
        entered later, as in Excel); a line break turns the cell's wrapping on. The cell's
        number format takes part: a Text cell keeps any text as text, a date, number or
        percentage keeps its format (a number typed into a percentage is divided by 100). Tabs
        and line breaks stay in the cell, as when text is pasted while the cell is being
        edited. ``""`` empties the cell. Typed
        ``=``, ``+`` or ``-`` alone is text.

        The text is read by the workbook's regional settings (:func:`xlcraft.open`'s
        ``regional_settings=``), as Excel reads what a person types: under Germany's, ``1,5`` is
        one and a half, ``1.5`` the first of May, ``5 €`` an amount of euros, and ``;`` separates
        a formula's arguments (``=SUM(1;2)``), so a typed ``=SUM(1,2)`` is ``=SUM(1.2)``.

        As typing does (capture ``layout_accept``, both platforms), a column not sized by hand
        widens for a typed number, date or formula result that does not fit
        (``refit_columns``), and a row without a height set by hand refits for a typed line
        break (``refit_rows``); both are made when the workbook is saved.

        The cell's data validation judges the value as typing does (capture
        ``enter_validation``, both platforms), with the value in place and the formulas that
        read it recomputed: a value a Stop rule forbids is refused; one a Warning or Information
        rule forbids is entered, as a person's Yes or OK enters it, with the notice
        ``validation.warning`` or ``validation.information``. Whole numbers and decimals take
        numbers (a formula by its result), dates and times compare the whole date and time, a
        text length counts the stored value's text, a custom formula passes on TRUE, a nonzero
        number or the text TRUE, and with Ignore blank a bound read from an empty cell, or an
        empty cell a custom formula names, passes everything; a rule over several areas reads
        its relative references from the corner of the box around them, as a conditional
        format does. A list's value is judged as given, numbers by value and texts exactly, an
        inline list's without the spaces around them, where Excel's typing first completes the
        text to an item it begins (``ban`` to ``banana``): a departure (``docs/differs.md``). A
        list given by a name for a range holding a blank cell takes anything with Ignore blank,
        as in Excel. Not judged yet, the value entered with the notice ``validation.unchecked``:
        a list given by a formula, and a rule xlrecalc does not compute.
        :meth:`set` and :meth:`write_text` are not judged, as Excel's object model and paste are
        not.

        Raises:
            RefusedError: Part of an array formula, or a pivot table's cell, as for :meth:`set`;
                ``validation.stop``: a value a Stop rule forbids, with the rule's own error title
                and text, or Excel's ("This value doesn't match the data validation restrictions
                defined for this cell.").
            xlrecalc.FormulaError: A formula Excel does not take as typed (``=1+``, ``==1``,
                ``-5-``, ``=IF(1)``, ``=SUM(``); the cell stays as it was. Excel offers a
                correction for some of these, stored only if the person accepts it, and closes
                a missing parenthesis itself (``=SUM(A1:A3``): neither correction is made here,
                which for the parenthesis is a departure from Excel.
            ValueError: Not a cell's address.
        """
        row, column = cell_position(ref)
        if self._pivot_text_typed(row, column, _checked_text(text), "typed"):
            return
        self._guard_cells(range_of=ref)
        self._enter(row, column, text, "typed")

    def enter_values(self, top_left: str, rows: Rows) -> None:
        """Put a block of texts into cells from ``top_left``, each as :meth:`enter` puts one.

        Every text is read before any cell changes: a formula Excel does not take raises
        :class:`xlrecalc.FormulaError` and changes nothing.

        Raises:
            RefusedError: As for :meth:`set_values`.
            TypeError: A row is a ``str`` rather than an iterable of texts, or a text is not a
                ``str``.
        """
        top, left = cell_position(top_left)
        block = [[_checked_text(text) for text in row] for row in rows_of(rows)]
        self._enter_block(top, left, block, "typed", top_left)

    def write_text(self, top_left: str, text: str, *, drop_final_break: bool = False) -> None:
        """Write tab-separated text from ``top_left``, as Excel's paste spreads it over cells.

        The counterpart of :meth:`read_text`; it follows Excel's paste of text outside
        a cell's edit mode (captures ``enter_accept`` and ``trailing_breaks``, both platforms):
        a tab starts the next column and a line break (LF, CR LF or CR) the next row; a last
        CR LF or CR adds nothing, but a last LF adds an empty row, as in Excel. A field in
        double quotes may hold tabs and line breaks, and its quotes go (``""`` inside is one
        quote); each field converts as typed (:meth:`enter`), except that a leading apostrophe
        stays in the text and marks nothing, there is no automatic percent entry, and ``1/2``
        into a number or percentage is a date; a quoted field's line break turns the cell's
        wrapping on. The text fills a rectangle: a row with fewer fields than the longest, an
        empty row and an empty field empty their cells. A formula Excel does not take (``=1+``)
        is written as its text. ``drop_final_break=True`` drops one last line break (LF, CR LF
        or CR), if there is one, and never more, so that a text ending in LF adds no empty row.

        Raises:
            RefusedError: As for :meth:`set_values`.
            ValueError: Not a cell's address, or the text reaches past the sheet's last cell.
        """
        top, left = cell_position(top_left)
        text = _checked_text(text)
        if drop_final_break:
            if text.endswith("\r\n"):
                text = text[:-2]
            elif text.endswith(("\n", "\r")):
                text = text[:-1]
        block = text_fields(text)
        width = max((len(line) for line in block), default=0)
        block = [line + [""] * (width - len(line)) for line in block]  # a rectangle, as Excel's
        self._enter_block(top, left, block, "pasted", top_left)

    def _enter_block(
        self, top: int, left: int, block: list[list[str]], entry: Entry, top_left: str
    ) -> None:
        width = max((len(line) for line in block), default=0)
        if [len(line) for line in block] == [1] and self._pivot_text_typed(
            top, left, block[0][0], entry
        ):
            return
        if block and width:
            self._guard_cells(box=(top, left, top + len(block) - 1, left + width - 1))
        planned = []
        for r, line in enumerate(block):
            for c, text in enumerate(line):
                if top + r > MAX_ROW or left + c > MAX_COLUMN:
                    raise ValueError(f"the texts reach past the sheet's last cell from {top_left}")
                planned.append((top + r, left + c, self._converted(top + r, left + c, text, entry)))
        self._refuse_long_headers(((row, column), got[0]) for row, column, got in planned)
        judged = (
            self._judge_typed([(r, c, got[0], got[1]) for r, c, got in planned])
            if entry == "typed" else []
        )  # fmt: skip
        for row, column, (value, file_text, changes) in planned:
            self._put(row, column, value, file_text, changes, typed=entry == "typed")
            if file_text is not None and entry == "typed":
                self._fill_column(row, column, file_text)
        self._settle_headers()
        self._note_judged(judged)

    def _enter(self, row: int, column: int, text: str, entry: Entry) -> None:
        value, file_text, changes = self._converted(row, column, _checked_text(text), entry)
        self._refuse_long_headers([((row, column), value)])
        judged = self._judge_typed([(row, column, value, file_text)]) if entry == "typed" else []
        self._put(row, column, value, file_text, changes, typed=entry == "typed")
        if file_text is not None and entry == "typed":
            self._fill_column(row, column, file_text)
        self._settle_headers()
        self._note_judged(judged)

    def _stored_formula(self, row: int, column: int, formula: str) -> str:
        """A formula as typed, in the form Excel stores it in the cell at (row, column).

        Its file form (xlrecalc's ``file_formula``), every structured reference naming its table
        in the table's own spelling (``[@Amount]`` in table ``Tb`` is ``Tb[[#This Row],[Amount]]``;
        xlrecalc's ``structure.qualify``, captures ``structured_refs`` and
        ``structure_table_names`` there, both platforms).

        Raises:
            xlrecalc.FormulaError: Not a formula the formula bar takes, or a structured reference
                naming no table in a cell outside every table, which Excel refuses.
        """
        text = xlrecalc.file_formula(formula, dynamic=False)
        tables = self._workbook._table_parts()
        if not tables:
            return text
        try:
            return structure.qualify(text, tables, sheet=self._name, cell=address(row, column))
        except ValueError as exc:
            raise xlrecalc.FormulaError(f"{formula!r}: {exc}") from exc

    def _fill_column(self, row: int, column: int, file_text: str) -> None:
        """Fill a table's column from a formula entered at (row, column), as Excel fills one.

        Excel's calculated columns (xlrecalc's ``fill_table_column``, capture
        ``structure_table_names`` there, both platforms, typed and through the object model);
        with ``fill_table_columns`` off, or where Excel sets only the cell, nothing more is done.
        """
        workbook = self._workbook
        if not workbook.fill_table_columns:
            return
        package = workbook._pkg
        part = package.sheet(self._name).part
        targets = [
            target
            for _, kind, target, external in package.relationships(part)
            if not external and kind.endswith("/table")
        ]
        host = None
        for target in targets:
            box = _data_rows(package.read(target))
            if box is not None and box[0] <= row <= box[2] and box[1] <= column <= box[3]:
                host = target
                break
        if host is None:
            return
        typed_style = self._cell_info().get((row, column), (0, False))[0]
        workbook._rebase()
        package = workbook._pkg
        got = structure.fill_table_column(
            package.read(part), package.read(host), address(row, column), file_text,
            sheet=self._name,
        )  # fmt: skip
        if got is None:
            return
        new_sheet, new_table = got
        package.set(part, new_sheet)
        package.set(host, new_table)
        box = _data_rows(new_table)
        assert box is not None
        filled = [(r, column) for r in builtins_range(box[0], box[2] + 1) if r != row]
        for at in filled:
            self.entered.pop(at, None)  # the column's formula now, not what was typed there
            self.widen_cells.discard(at)
        # the part holds the formula as Excel stores it, a shared formula's group included: the
        # typed cell is recomputed with the column, not written again at the save
        self.entered.pop((row, column), None)
        self.edited.add((row, column))
        buffer = io.BytesIO()
        workbook._write_to(buffer)
        workbook._reopen(buffer.getvalue())
        self._cells = None
        self._formulas = None
        self._spread_number_format(typed_style, filled)
        self._record_calculated_column(new_table, column - box[1], typed_style)
        self.edited.update(filled)
        workbook._edited()

    def _record_calculated_column(self, table_xml: bytes, index: int, typed_style: int) -> None:
        """Record the filled column's data format as Excel does: the typed cell's number format.

        xlio's ``Sheet.set_calculated_column`` writes the column's calculated formula with its
        ``dataDxfId`` (captures ``table_calc`` and ``table_dxf`` there, both platforms).
        """
        root = ET.fromstring(table_xml)
        name = root.get("displayName") or root.get("name") or ""
        columns = [e for e in root.iter() if e.tag.rsplit("}", 1)[-1] == "tableColumn"]
        column = columns[index]
        formula = next(
            (e.text or "" for e in column if e.tag.rsplit("}", 1)[-1] == "calculatedColumnFormula"),
            None,
        )
        if formula is None:
            return
        code = self._workbook._number_format_of(typed_style)
        if isinstance(code, int):
            code = self._workbook._viewer.builtin_format(code)
        self._xlio().set_calculated_column(
            name, column.get("name") or "", xlio.CalculatedColumn(formula, code)
        )
        # into the parts now: xlio adds the column's dxf at each save of the pending edit
        self._workbook._rebase()
        self._cells = None
        self._formulas = None

    def _spread_number_format(self, typed_style: int, filled: list[tuple[int, int]]) -> None:
        """Give the filled cells without a number format of their own the typed cell's.

        As Excel fills a calculated column (xlio's capture ``table_dxf``, both platforms): the
        number format alone, not the typed cell's font or fill; a filled cell with a number
        format of its own keeps it.
        """
        workbook = self._workbook
        if workbook._is_general(typed_style):
            return
        code = workbook._number_format_of(typed_style)
        cells = self._cell_info()
        writer = self._xlio()
        styles = workbook._pkg.styles
        made: dict[int, int] = {}
        for at in filled:
            base = cells.get(at, (0, False))[0]
            if not workbook._is_general(base):
                continue
            if base not in made:
                change = xlio.edit.Change(number_format=code)
                made[base] = styles.cell_format(base, change)
                workbook._note_format(made[base], base, code)
            writer.set_style(*at, made[base])
            self._styled[at] = made[base]
            cells[at] = (made[base], cells.get(at, (0, False))[1])

    def _converted(
        self, row: int, column: int, text: str, entry: Entry
    ) -> tuple[xlio.CellValue | str | None, str | None, dict[str, object]]:
        """What ``text`` entered into the cell stores: (value or formula, file text, changes).

        For a formula the first item is the formula as typed (``"=A1"``) and the second its
        file text; the changes are those of the cell's format (``xlio.edit.Change`` fields).
        """
        workbook = self._workbook
        style = self._cell_info().get((row, column), (0, False))[0]
        code = workbook._number_format_of(style)
        stored = xlio.convert_text(text, entry=entry, cell_format=code, **workbook._viewer.options)
        changes: dict[str, object] = {}
        if stored.number_format is not None and stored.number_format != code:
            changes["number_format"] = stored.number_format
        if stored.quote_prefix and not workbook._quote_prefix_of(style):
            changes["quote_prefix"] = True  # never cleared by an entry (capture enter_accept)
        if stored.wrap:
            changes["wrap"] = True
        if stored.formula is not None:
            formula = "=" + stored.formula
            try:
                return formula, self._stored_formula(row, column, formula), changes
            except xlrecalc.FormulaError:
                if entry == "typed":
                    raise
                # Excel pastes a formula it does not take as its text (capture enter_accept)
                as_text = xlio.convert_text(
                    text, entry=entry, cell_format=49, **workbook._viewer.options
                )
                return as_text.value, None, changes
        if (
            entry == "typed"
            and text.startswith("=")
            and len(text) > 1
            and not stored.quote_prefix
            and not _is_text_format(code)
        ):
            xlrecalc.file_formula(text)  # raises: Excel refuses the entry
            raise xlrecalc.FormulaError(f"{text!r}: not a formula Excel takes")
        if (
            entry == "typed"
            and text[:1] in ("+", "-")
            and len(text) > 1
            and isinstance(stored.value, str)
            and not stored.quote_prefix
            and not _is_text_format(code)
        ):
            # typed + or - starts a formula, as = does (capture enter_accept: -5- is corrected
            # to -5 when Excel's alerts are off, where 5- stays text, capture trailing_breaks)
            xlrecalc.file_formula("=" + text)  # raises: Excel would offer a correction
        return stored.value, None, changes

    def _put(
        self,
        row: int,
        column: int,
        value: xlio.CellValue | str | None,
        file_text: str | None,
        changes: dict[str, object],
        *,
        typed: bool,
    ) -> None:
        workbook = self._workbook
        if not self._free_spill(row, column, value is None and file_text is None):
            return
        if (row, column) in self._held().headers:
            self._headers.add((row, column))
        cells = self._cell_info()
        style = cells.get((row, column), (0, False))[0]
        if changes:
            base = style
            style = workbook._pkg.styles.cell_format(base, xlio.edit.Change(**changes))  # type: ignore[arg-type]
            workbook._note_format(
                style,
                base,
                changes.get("number_format"),  # type: ignore[arg-type]
                changes.get("quote_prefix"),  # type: ignore[arg-type]
            )
            self._styled[(row, column)] = style
        formulas = self._formula_cells()
        if file_text is not None:
            assert isinstance(value, str)
            self._xlio().set_formula(row, column, file_text, style=style)
            self.entered[(row, column)] = value
            formulas.add((row, column))
        else:
            self._xlio().set(row, column, value, style=style)
            self.entered.pop((row, column), None)
            formulas.discard((row, column))
        cells[(row, column)] = (style, file_text is not None)
        if typed and (file_text is not None or isinstance(value, float)):
            self.widen_cells.add((row, column))
        else:
            self.widen_cells.discard((row, column))
        if typed and isinstance(value, str) and "\n" in value:
            self.fit_rows.add(row)
            self._note_row_fits((row,))
        self.edited.add((row, column))
        workbook._edited()

    def set_formula(self, ref: str, formula: str) -> None:
        """Give the cell a formula, as typed in the formula bar (``"=SUM(B1:B2)"``).

        A formula that returns several values spills, as in Excel 365: it is stored as Excel
        stores a typed formula, through the formula engine's typed-formula path, as
        :meth:`enter` stores one. Unlike :meth:`enter`, it never widens a column (a script's
        write in Excel does not).

        Raises:
            RefusedError: Part of an array formula, or a pivot table's cell, as for :meth:`set`.
            xlrecalc.FormulaError: Not a formula the formula bar takes (no leading ``=``, not
                well formed, a call with a number of arguments its function does not take);
                the cell stays as it was.
            TypeError: The formula is not a ``str``.
            ValueError: Not a cell's address.
        """
        self._guard_cells(range_of=ref)
        row, column = cell_position(ref)
        formula = _checked_text(formula)
        if not formula.startswith("="):
            raise xlrecalc.FormulaError(f"{formula!r}: a formula starts with =")
        file_text = self._stored_formula(row, column, formula)
        self._put(row, column, formula, file_text, {}, typed=False)
        self._fill_column(row, column, file_text)
        self._settle_headers()

    def set_array_formula(self, range: str, formula: str) -> None:
        """Give the range a legacy array formula, as Ctrl+Shift+Enter does.

        The formula is computed over the whole range, as in Excel before dynamic arrays
        (``{=A1:A3*2}``); the range's other cells lose what they held.

        Raises:
            RefusedError: As for :meth:`set_values`: the range may hold another array formula
                whole, which this one replaces, but not part of one.
            xlrecalc.FormulaError: Not a formula the formula bar takes.
            ValueError: Not a range of cells.
        """
        self._guard_cells(range_of=range)
        r1, c1, r2, c2 = area(range)
        self._free_spills((r1, c1, r2, c2))
        formula = _checked_text(formula)
        if not formula.startswith("="):
            raise xlrecalc.FormulaError(f"{formula!r}: a formula starts with =")
        file_text = xlrecalc.file_formula(formula, dynamic=False)
        sheet = self._xlio()
        formulas = self._formula_cells()
        for row in builtins_range(r1, r2 + 1):
            for column in builtins_range(c1, c2 + 1):
                at = (row, column)
                self.entered.pop(at, None)
                self.widen_cells.discard(at)
                self.edited.add(at)
                if at == (r1, c1):
                    sheet.set_formula(row, column, file_text, array_ref=f"{address(r1, c1)}:"
                                      f"{address(r2, c2)}")  # fmt: skip
                    formulas.add(at)
                else:
                    sheet.clear(row, column)
                    formulas.discard(at)
                if self._cells is not None:
                    self._cells[at] = (self._cells.get(at, (0, False))[0], at == (r1, c1))
        # the clears go into the part now: a cell cleared in the same save would take the clear
        # over the array's fill, and the array's other cells would be saved without values
        self._workbook._rebase()
        self._workbook._edited()

    def clear(self, range: str, what: ClearWhat = "contents") -> None:
        """Clear the range as Excel's Clear menu does.

        As Excel clears (capture ``clear_accept``, both platforms): ``"contents"`` the values,
        formulas and hyperlinks, keeping the formats (a link's cell keeps the Hyperlink style)
        and notes; ``"formats"`` the cells' formats and the conditional formats, unmerging the
        merged cells, keeping the values, notes and hyperlinks; ``"all"`` everything;
        ``"notes"`` the notes and threaded comments; ``"hyperlinks"`` the hyperlinks, keeping the
        cells' formats. A hyperlink or a note any cell of the range touches goes whole; a
        conditional format loses the range's cells and goes when it holds none.

        An array formula entered with Ctrl+Shift+Enter goes where the range holds the whole of it.
        A formula whose results spill goes with its first cell, the spilled cells with it; the
        spilled cells alone stay as they are, as in Excel (capture ``overwrites``, both platforms).

        Raises:
            RefusedError: With ``"contents"`` or ``"all"``: ``range.legacy_array``, part of an
                array formula, which Excel refuses; ``range.pivot_table``, part of a pivot table's
                cells, which Excel refuses. Nothing is changed. A pivot table the range holds
                whole, its report filters too, goes, as Excel removes it (captures ``overwrites``
                and ``pivot_whole``, both platforms; :meth:`delete_pivot_table`), with the notice
                ``pivot.lost``.
            ValueError: Not a range, or ``what`` is not one of the five.
            UnsupportedError: ``format.whole_lines``: ``"formats"`` or ``"all"`` on the whole
                sheet over rows that have a format of their own (not captured yet): nothing is
                changed. Whole columns and whole rows lose their own format, as Excel clears
                them (captures ``whole_lines`` and ``clear_rows``), a row keeping its height.
        """
        if what in ("contents", "all"):
            self._guard_cells(range_of=range, whole_pivots=True)
            if what == "all":
                self._guard("format_cells", range)
                self._guard("edit_objects", range)
            self._remove_pivots(area(range), "the cells cleared")  # Excel removes them first
            self._clear_spills(area(range))
        if what in ("formats", "all"):
            self._guard("format_cells", range)
        if what in ("notes", "all"):
            self._guard("edit_objects", range)
        if what == "hyperlinks":
            self._guard("insert_hyperlinks", range)
            self._refuse_held(area(range))
        parts = {
            "contents": ("hyperlinks",),
            "formats": ("conditional_formats",),
            "all": ("hyperlinks", "notes", "conditional_formats"),
            "notes": ("notes",),
            "hyperlinks": ("hyperlinks",),
        }
        if what not in parts:
            raise ValueError(f"what must be one of {', '.join(parts)}: {what!r}")
        r1, c1, r2, c2 = area(range)
        line_styles = self._line_styles(r1, c1, r2, c2) if what in ("formats", "all") else None
        if line_styles is not None and (line_styles[0] or line_styles[1]):
            self._workbook._rebase()  # a line's pending change would replace, not join, this one
        _, data = self._workbook._engine_snapshot()
        with _reading.shared(data) as book:
            read = book.sheet(self._name)
            # lines keeping a format of their own after the clear: an emptied cell on one stays,
            # without a format, so as not to take the line's (capture clear_rows, B3)
            cleared_columns = {
                c for a, b in (line_styles or ([], []))[0] for c in builtins_range(a, b + 1)
            }
            styled_columns = {
                c
                for span in read.columns
                if span.style
                for c in builtins_range(max(span.min, c1), min(span.max, c2) + 1)
                if c not in cleared_columns
            }
            cleared_rows = set((line_styles or ([], []))[1])
            styled_rows = {
                r for r, f in read.rows.items()
                if f.custom_format and f.style and r1 <= r <= r2 and r not in cleared_rows
            }  # fmt: skip
            cells = [
                (c.row, c.column, c.value is not None or c.formula is not None, c.style)
                for c in book.sheet(self._name).cells()
                if r1 <= c.row <= r2 and c1 <= c.column <= c2
            ]
        writer = self._xlio()
        clears = {
            "hyperlinks": writer.clear_hyperlinks,
            "notes": writer.clear_notes,
            "conditional_formats": writer.clear_conditional_formats,
        }
        for part in parts[what]:
            clears[part](r1, c1, r2, c2)
        if what in ("formats", "all"):
            self.unmerge_cells(range)  # Clear Formats unmerges (capture clear_accept)
        if line_styles is not None and line_styles[0]:
            self._clear_column_styles(line_styles[0])
        for row in line_styles[1] if line_styles is not None else []:
            # a row's own format goes, its height kept (capture clear_rows, both platforms)
            writer.set_rows(row, row, xlio.edit.RowChange(style=0))
        formulas = self._formula_cells()
        spills = self._held().spills
        for row, column, has_content, style in cells:
            at = (row, column)
            spill = spills.at(row, column)
            if what in ("contents", "all") and has_content and spill is None:
                writer.clear(row, column)
                if at in self._held().headers:
                    self._headers.add(at)
                formulas.discard(at)
                self.entered.pop(at, None)
                self.widen_cells.discard(at)
                self.edited.add(at)
            if what in ("formats", "all") and style:
                stays = column in styled_columns or row in styled_rows
                if (what == "all" and spill is None) or (not has_content and not stays):
                    writer.set(row, column, None, style=0)
                else:
                    writer.set_style(row, column, 0)
                self._styled[at] = 0
                if self._cells is not None:
                    self._cells[at] = (0, self._cells.get(at, (0, False))[1])
        self._workbook._edited()
        self._settle_headers()

    # Values out ------------------------------------------------------------------------------

    def value(self, ref: str) -> CellValue:
        """The cell's value; a formula's result, computed if an edit made it stale.

        Reading a formula's value may compute it, and what it depends on, through the formula
        engine (as :meth:`Workbook.save` would).
        """
        engine, _ = self._workbook._engine_snapshot()
        return _value(engine.value(self._ref(ref)))

    def formula(self, ref: str) -> str | None:
        """The cell's formula as the formula bar shows it, or ``None``."""
        engine, _ = self._workbook._engine_snapshot()
        return engine.formula(self._ref(ref))

    def values(self, range: str) -> list[list[CellValue]]:
        """The range's values, as rows; formulas' results, computed if an edit made them stale.

        Reading may compute formulas through the formula engine, as :meth:`value` does.
        """
        engine, _ = self._workbook._engine_snapshot()
        return [[_value(v) for v in row] for row in engine.values(self._ref(range))]

    def texts(self, range: str) -> list[list[str]]:
        """The range's values as rows of displayed texts, one per cell.

        For one delimited string instead, see :meth:`read_text`. Each is shown as its number
        format displays it, in full (never ``####``). Reading may
        compute formulas through the formula engine, as :meth:`value` does.
        """
        return [[cell.text for cell in row] for row in self.cells(range)]

    def read_text(
        self,
        range: str,
        *,
        dialect: Dialect | csv.Dialect | type[csv.Dialect] = "excel-tab",
        text: Callable[[CellView], str] | None = None,
        include_hidden: bool = True,
    ) -> str:
        """The range as one delimited text: each cell's displayed text, rows ending CR LF.

        Exactly what Python's :func:`csv.writer` writes for ``dialect``: ``"excel-tab"`` (tabs,
        the default), ``"excel"`` (commas), or a :class:`csv.Dialect` of the caller's, as
        :func:`csv.writer` takes it. ``include_hidden=False`` leaves out hidden rows and
        columns, as Excel's copy does. A field holding the delimiter, a double quote or a
        line break is quoted, its quotes doubled, as Excel's Save As CSV writes them. ``text``
        chooses each cell's text from its view (by default :attr:`CellView.text`, as
        :meth:`texts` gives it), for example ``lambda c: c.formula or c.text``. Rows past the
        sheet's last cell are left out. Reading may compute formulas, as :meth:`value` does.

        This is an export of the range's content, not Excel's clipboard: hidden rows and columns
        are included by default, quoting is Python's (Excel's clipboard quotes only a field
        holding a tab or a line break, and its CSV format leaves quotes alone elsewhere), and
        every character is kept (Excel's CSV clipboard format is in the machine's code page,
        where a character it lacks becomes ``?``). For rows of texts rather than one string, see
        :meth:`texts`.
        """
        if isinstance(dialect, str) and dialect not in ("excel-tab", "excel"):
            raise ValueError(f"dialect must be 'excel-tab', 'excel' or a csv.Dialect: {dialect!r}")
        r1, c1, _, _ = area(range)
        _, data = self._workbook._engine_snapshot()
        hidden_rows: set[int] = set()
        hidden_columns: set[int] = set()
        with _reading.shared(data) as book:
            sheet = book.sheet(self._name)
            last_row = max((c.row for c in sheet.cells()), default=0)
            if not include_hidden:
                hidden_rows = {r for r, f in sheet.rows.items() if f.hidden}
                hidden_columns = {
                    c
                    for span in sheet.columns
                    if span.hidden
                    for c in builtins_range(span.min, span.max + 1)
                }
        out = io.StringIO()
        writer = csv.writer(out, dialect=dialect)
        for r, row in enumerate(self.cells(range)):
            if r1 + r <= last_row and r1 + r not in hidden_rows:
                fields = [
                    (text or _shown)(cell)
                    for c, cell in enumerate(row)
                    if c1 + c not in hidden_columns
                ]
                writer.writerow(fields)
        return out.getvalue()

    def cells(self, range: str) -> list[list[CellView]]:
        """The range's cells, as rows of read-only views.

        Reading may compute formulas through the formula engine, as :meth:`value` does.
        """
        r1, c1, _, _ = area(range)
        engine, data = self._workbook._engine_snapshot()
        values = engine.values(self._ref(range))
        formats, normal = self._formats(data, range)
        date1904 = self._workbook.date1904
        viewer = self._workbook._viewer
        out = []
        for r, row in enumerate(values):
            line = []
            for c, value in enumerate(row):
                at = (r1 + r, c1 + c)
                fmt = formats.get(at) or formats[None]
                code = fmt.number_format or viewer.builtin_format(fmt.number_format_id)
                line.append(
                    CellView(
                        _value(value),
                        engine.formula(self._ref(address(*at))),
                        _text(value, code, date1904, viewer),
                        resolved(fmt, normal, viewer),
                        fmt,
                    )
                )
            out.append(line)
        return out

    def cell_format(self, ref: str) -> ResolvedFormat:
        """The cell's format, every part resolved, in snake case: a read-only snapshot.

        Change it with :meth:`format`.
        """
        _, data = self._workbook._engine_snapshot()
        row, column = cell_position(ref)
        formats, normal = self._formats(data, ref)
        return resolved(formats.get((row, column)) or formats[None], normal, self._workbook._viewer)

    # Formats ---------------------------------------------------------------------------------

    def format(
        self,
        range: str,
        *,
        font: Font | None = None,
        fill: Color | Fill | Literal["none"] | None = None,
        border: Border | None = None,
        alignment: Alignment | None = None,
        protection: Protection | None = None,
        number_format: str | int | None = None,
    ) -> None:
        """Change the range's formats; what is not given stays as it is in each cell.

        Route: the object model's range formats (``NumberFormat``, ``Font``, ``Interior``,
        ``Borders``, alignment, ``Locked``), as captured; the Format Cells dialog sets the same
        properties and is not captured apart.

        Whole columns (``"B:D"``), whole rows (``"3:5"``) and the whole sheet (``"A:XFD"``)
        take the format themselves, as Excel formats ``EntireColumn`` and ``EntireRow`` (capture
        ``whole_lines``, both platforms): the column's or row's own format changes, and every cell
        it holds; a cell is made where a formatted column crosses a row with a format of its own
        (and the reverse), each from the row's (or column's) format; the whole sheet is its
        columns'. ``border``'s ``outline`` on whole columns draws their left and right edges
        (Excel drops the top and bottom ones). A larger font on whole columns raises the sheet's
        default row height, as Excel does; on whole rows, those rows are refitted.

        Raises:
            UnsupportedError: ``format.whole_lines``: a border other than ``outline`` on whole
                columns, or any border on whole rows or the whole sheet (not captured yet):
                nothing is changed. The whole sheet over rows with formats of their own changes
                each row's own format as its cells, and makes no cell where a row crosses the
                columns (capture ``sheet_lines``, both platforms).
        """
        self._guard("format_cells", range)
        r1, c1, r2, c2 = area(range)
        if (r1, r2) == (1, MAX_ROW) or (c1, c2) == (1, MAX_COLUMN):
            self._format_lines(
                range, font=font, fill=fill, border=border, alignment=alignment,
                protection=protection, number_format=number_format,
            )  # fmt: skip
            return
        styles = self._workbook._pkg.styles
        cells = self._cell_info()
        sheet = self._xlio()
        edge: Side | str | None = border.outline if border is not None else None
        made: dict[tuple[int, frozenset[str]], int] = {}
        for row in builtins_range(r1, r2 + 1):
            for column in builtins_range(c1, c2 + 1):
                sides: dict[str, Side | str] = {}
                if edge is not None:
                    sides |= {"top": edge} if row == r1 else {}
                    sides |= {"bottom": edge} if row == r2 else {}
                    sides |= {"left": edge} if column == c1 else {}
                    sides |= {"right": edge} if column == c2 else {}
                existed = (row, column) in cells
                base, has_formula = cells.get((row, column), (0, False))
                key = (base, frozenset(sides))
                if key not in made:
                    made[key] = styles.cell_format(
                        base,
                        change(
                            font=font, fill=fill, border=border, alignment=alignment,
                            protection=protection, number_format=number_format, sides=sides,
                        ),
                    )  # fmt: skip
                    self._workbook._note_format(made[key], base, number_format)
                self._workbook._edited()
                sheet.set_style(row, column, made[key])
                cells[(row, column)] = (made[key], has_formula)
                self._styled[(row, column)] = made[key]
                if number_format is not None and existed:
                    self.widen_cells.add((row, column))
        if font is not None or alignment is not None:
            self.fit_rows.update(builtins_range(r1, r2 + 1))  # capture refit (Mac)
            self._note_row_fits(builtins_range(r1, r2 + 1))

    def _format_lines(
        self,
        range: str,
        *,
        font: Font | None,
        fill: Color | Fill | Literal["none"] | None,
        border: Border | None,
        alignment: Alignment | None,
        protection: Protection | None,
        number_format: str | int | None,
    ) -> None:
        """:meth:`format` on whole columns, whole rows or the whole sheet."""
        r1, c1, r2, c2 = area(range)
        columns = (r1, r2) == (1, MAX_ROW)  # the whole sheet is its columns (whole_lines)

        def refuse(why: str) -> UnsupportedError:
            return UnsupportedError("format.whole_lines", why, sheet=self._name, cells=(range,))

        inner = border is not None and any(
            getattr(border, side) is not None
            for side in ("left", "right", "top", "bottom", "diagonal", "diagonal_up",
                         "diagonal_down")
        )  # fmt: skip
        if inner or (border is not None and not columns):
            raise refuse("borders on whole lines other than a column's outline are not captured")
        workbook = self._workbook
        workbook._rebase()  # the lines' formats go in at once, before the cells read here
        with workbook._unshared(workbook._pkg.workbook) as book:
            read = book.sheet(self._name)
            row_styles = {r: f.style for r, f in read.rows.items() if f.custom_format and f.style}
            column_styles = {
                c: span.style
                for span in read.columns
                if span.style
                for c in builtins_range(span.min, min(span.max, MAX_COLUMN) + 1)
            }
        whole_sheet = columns and (c1, c2) == (1, MAX_COLUMN)
        if whole_sheet and row_styles and border is not None:
            raise refuse("a border on the whole sheet over formatted rows is not captured")
        edge = border.outline if border is not None else None
        groups: list[tuple[int, int, dict[str, Side | str]]] = []
        if not columns or edge is None:
            groups.append((c1, c2, {}) if columns else (r1, r2, {}))
        elif c1 == c2:
            groups.append((c1, c1, {"left": edge, "right": edge}))
        else:
            groups.append((c1, c1, {"left": edge}))
            if c2 - c1 > 1:
                groups.append((c1 + 1, c2 - 1, {}))
            groups.append((c2, c2, {"right": edge}))
        styles = workbook._pkg.styles
        sheet = self._xlio()
        made = {
            first: change(
                font=font, fill=fill, border=border, alignment=alignment, protection=protection,
                number_format=number_format, sides=sides,
            )
            for first, _, sides in groups
        }  # fmt: skip
        layout = self._layout() if columns else None
        for first, last, _ in groups:
            if layout is not None:
                # a column without a <col> takes the sheet's default width, as Excel writes it
                default = layout.file_width(layout.dialog_width_of(None))
                for lo, hi, own in _runs(first, last, layout.columns):
                    sheet.set_columns(lo, hi, xlio.edit.ColumnChange(
                        format=made[first],
                        width=None if own else default,
                        custom_width=None if own else False,
                    ))  # fmt: skip
            else:
                sheet.set_rows(first, last, xlio.edit.RowChange(format=made[first]))
        workbook._edited()
        cells = set(self._cell_info())
        inside = [at for at in cells if (c1 <= at[1] <= c2 if columns else r1 <= at[0] <= r2)]
        if number_format is not None:
            self.widen_cells.update(inside)
        for at in inside:
            self._styled.pop(at, None)
        crossings: dict[tuple[int, int], int] = {}
        if whole_sheet:
            # each formatted row's own format changes as its cells do, and no cell is made
            # where it crosses the columns (capture sheet_lines, both platforms)
            for row in row_styles:
                sheet.set_rows(row, row, xlio.edit.RowChange(format=made[c1]))
        for first, last, _ in groups:
            if whole_sheet:
                break
            if columns:
                for row, style in row_styles.items():
                    for column in builtins_range(first, last + 1):
                        crossings[(row, column)] = styles.cell_format(style, made[first])
            else:
                for column, style in column_styles.items():
                    for row in builtins_range(first, last + 1):
                        crossings[(row, column)] = styles.cell_format(style, made[first])
        workbook._rebase()
        sheet = self._xlio()
        for at, style in crossings.items():
            if at not in cells:
                sheet.set_style(*at, style)
                self._styled[at] = style
        self._cells = None
        workbook._number_formats = None
        if font is not None and columns:
            self._raise_default_height()
        elif not columns and (font is not None or alignment is not None):
            self.fit_rows.update(builtins_range(r1, r2 + 1))
            self._note_row_fits(builtins_range(r1, r2 + 1))

    def _clear_column_styles(self, spans: list[tuple[int, int]]) -> None:
        """Clear Formats on whole columns: each column's own format goes.

        Its ``<col>`` goes with it when it holds nothing else but the sheet's default width
        (capture ``whole_lines``, ``clear_col_keys``, both platforms).
        """
        layout = self._layout()
        default = layout.file_width(layout.dialog_width_of(None))
        writer = self._xlio()

        def bare(column: int) -> bool:
            found = layout.columns.get(column)
            return found is None or (
                not (found.custom or found.best_fit or found.hidden)
                and found.file_width in (None, default)
            )

        for first, last in spans:
            start = first
            for column in builtins_range(first, last + 1):
                if column == last or bare(column + 1) != bare(column):
                    if bare(column):
                        writer.reset_columns(start, column)
                    else:
                        writer.set_columns(start, column, xlio.edit.ColumnChange(style=0))
                    start = column + 1

    def _line_styles(
        self, r1: int, c1: int, r2: int, c2: int
    ) -> tuple[list[tuple[int, int]], list[int]]:
        """The area's whole columns with a format of their own (spans), and whole rows with one.

        The whole sheet is its columns and its rows.
        """
        columns, rows = (r1, r2) == (1, MAX_ROW), (c1, c2) == (1, MAX_COLUMN)
        spans: list[tuple[int, int]] = []
        formatted: list[int] = []
        if not (columns or rows):
            return spans, formatted
        with self._workbook._unshared(self._workbook._pkg.workbook) as book:
            read = book.sheet(self._name)
            if columns:
                spans = [
                    (max(s.min, c1), min(s.max, c2))
                    for s in read.columns
                    if s.style and s.min <= c2 and s.max >= c1
                ]
            if rows:
                formatted = [
                    r for r, f in read.rows.items() if f.custom_format and f.style and r1 <= r <= r2
                ]
        return spans, formatted

    def _lines_formatted(self, r1: int, c1: int, r2: int, c2: int) -> bool:
        """Whether the area is whole columns or rows of which one has a format of its own."""
        columns, rows = (r1, r2) == (1, MAX_ROW), (c1, c2) == (1, MAX_COLUMN)
        if not (columns or rows):
            return False
        with self._workbook._unshared(self._workbook._pkg.workbook) as book:
            read = book.sheet(self._name)
            if columns and any(s.style and s.min <= c2 and s.max >= c1 for s in read.columns):
                return True
            return rows and any(
                f.custom_format and f.style and r1 <= r <= r2 for r, f in read.rows.items()
            )

    def _raise_default_height(self, *, thick_top: bool = False, thick_bottom: bool = False) -> None:
        """The sheet's default row height for its columns' fonts, as Excel sets it (whole_lines).

        ``thick_top``, ``thick_bottom``: a column's borders mark the default row so (captures
        ``style_lines`` and ``border_lines``).
        """
        layout = self._layout()
        with self._workbook._unshared(self._workbook._pkg.workbook) as book:
            formats = book.styles.cell_formats
            fonts = [
                f
                for span in book.sheet(self._name).columns
                if span.style and (f := font_spec(formats[span.style].font)) is not None
            ]
        height, descent = layout.measure.row(
            layout.normal, fonts, thick_top=thick_top, thick_bottom=thick_bottom
        )
        if height != layout.default_height or thick_top or thick_bottom:
            self._xlio().set_sheet_format(
                xlio.edit.SheetFormat(
                    default_row_height=height, descent=descent,
                    thick_top=True if thick_top else None,
                    thick_bottom=True if thick_bottom else None,
                )
            )  # fmt: skip

    def apply_style(self, range: str, name: str) -> None:
        """Apply a named cell style to each cell of the range, as Home > Cell Styles applies it.

        Route: the Cell Styles gallery (captures ``cell_styles``, both platforms, xlio's, copied
        here); the object model's ``Range.Style`` applies the same. Each cell takes the parts the
        style includes (its font, fill, border, number format, alignment or protection, as the
        style defines them) and keeps its own for the rest. A built-in style the workbook lacks
        is added as Excel adds it, its font in the theme's fonts for the workbook's platform.
        A style that changes a row's font refits the row, as :meth:`format` does.

        Args:
            range: The cells.
            name: The style's name as the gallery shows it, compared as Excel compares style
                names, case aside: the workbook's own, or one of Excel's built-in styles
                (``"Good"``, ``"Heading 1"``, ``"20% - Accent1"``, ``"Currency [0]"``, ...).

        Raises:
            KeyError: Neither the workbook nor Excel has a style of that name: nothing is
                changed.
            UnsupportedError: ``format.whole_lines``: the whole sheet, or a style with a
                medium or thick top border on whole lines (not captured): nothing is changed.
                Other borders mark the rows beside them as Excel does (captures
                ``style_lines`` and ``border_lines``).

        Whole columns (``"B:D"``) and whole rows (``"3:5"``) take the style themselves, as
        Excel styles ``EntireColumn`` and ``EntireRow`` (capture ``style_lines``, both
        platforms): the column's or row's own format, and every cell it holds; a styled column
        makes a cell where it crosses a row with a format of its own, a styled row makes none.
        """
        self._guard("format_cells", range)
        r1, c1, r2, c2 = area(range)
        if (r1, r2) == (1, MAX_ROW) or (c1, c2) == (1, MAX_COLUMN):
            self._style_lines(range, name)
            return
        styles = self._workbook._pkg.styles
        cells = self._cell_info()
        made: dict[int, int] = {}
        for row in builtins_range(r1, r2 + 1):
            for column in builtins_range(c1, c2 + 1):
                base, _ = cells.get((row, column), (0, False))
                if base not in made:
                    made[base] = styles.style_format(base, name)  # KeyError before any change
        self._workbook._number_formats = None  # the style may bring its own number format
        new_code = {b: self._workbook._number_format_of(b) != self._workbook._number_format_of(i)
                    for b, i in made.items()}  # fmt: skip
        sheet = self._xlio()
        for row in builtins_range(r1, r2 + 1):
            for column in builtins_range(c1, c2 + 1):
                existed = (row, column) in cells
                base, has_formula = cells.get((row, column), (0, False))
                index = made[base]
                self._workbook._edited()
                sheet.set_style(row, column, index)
                cells[(row, column)] = (index, has_formula)
                self._styled[(row, column)] = index
                if existed and new_code[base]:
                    self.widen_cells.add((row, column))
        self.fit_rows.update(builtins_range(r1, r2 + 1))
        self._note_row_fits(builtins_range(r1, r2 + 1))

    def _style_lines(self, range: str, name: str) -> None:
        """:meth:`apply_style` on whole columns or whole rows (capture ``style_lines``)."""
        r1, c1, r2, c2 = area(range)
        columns = (r1, r2) == (1, MAX_ROW)

        def refuse(why: str) -> UnsupportedError:
            return UnsupportedError("format.whole_lines", why, sheet=self._name, cells=(range,))

        if columns and (c1, c2) == (1, MAX_COLUMN):
            raise refuse("a style on the whole sheet is not captured")
        workbook = self._workbook
        data = workbook._rebase()  # the lines' formats go in at once, before the cells read here
        with workbook._unshared(workbook._pkg.workbook) as book:
            read = book.sheet(self._name)
            row_styles = {r: f.style or 0 for r, f in read.rows.items() if f.custom_format}
            column_styles = {
                c: span.style
                for span in read.columns
                for c in builtins_range(span.min, min(span.max, MAX_COLUMN) + 1)
            }
        styles = workbook._pkg.styles
        cells = self._cell_info()
        if columns:
            lines = {c: column_styles.get(c, 0) for c in builtins_range(c1, c2 + 1)}
            inside = [at for at in cells if c1 <= at[1] <= c2]
            crossings = [(r, c) for r in row_styles for c in lines if (r, c) not in cells]
        else:
            lines = {r: row_styles.get(r, 0) for r in builtins_range(r1, r2 + 1)}
            inside = [at for at in cells if r1 <= at[0] <= r2]
            crossings = []  # a styled row makes no cell where a formatted column crosses it
        bases = {*lines.values(), *(cells[at][0] for at in inside)}
        bases |= {row_styles[r] for r, _ in crossings}
        made = {base: styles.style_format(base, name) for base in bases}  # KeyError: no change
        with workbook._unshared(workbook._pkg.workbook) as book:
            formats = book.styles.cell_formats

            def edge(side_of: str, styles: tuple[str, ...]) -> bool:
                return any(
                    side is not None and side.style in styles
                    for index in made.values()
                    if (border := formats[index].border) is not None
                    for side in [getattr(border, side_of)]
                )

            # the rows a style's edges mark, as in cells (xlformat's row_metrics): a thick or
            # double edge both rows beside it, a medium bottom edge its own row (captures
            # style_lines and border_lines, both platforms)
            bottom_own = edge("bottom", ("thick", "double", "medium"))  # thickBot, own row
            bottom_next = edge("bottom", ("thick", "double"))  # thickTop, the row below
            top_both = edge("top", ("double",))  # thickTop own row, thickBot the row above
            uncaptured = edge("top", ("medium", "thick"))
        if uncaptured:
            workbook._reopen(data)  # the style records just made go too
            raise refuse("a style with a medium or thick top border on whole lines is not captured")
        marks: dict[int, tuple[bool, bool]] = {}  # row -> (thickTop, thickBot)

        def mark(row: int, top: bool = False, bottom: bool = False) -> None:
            if 1 <= row <= MAX_ROW and (top or bottom):
                had = marks.get(row, (False, False))
                marks[row] = (had[0] or top, had[1] or bottom)

        if not columns:
            for row in builtins_range(r1, r2 + 1):
                mark(row, top=top_both, bottom=bottom_own)
                mark(row + 1, top=bottom_next)
                mark(row - 1, bottom=top_both)
        sheet = self._xlio()
        if columns:
            layout = self._layout()
            default = layout.file_width(layout.dialog_width_of(None))
            for column, base in lines.items():
                index = made[base]
                own = column in layout.columns
                if index == 0:
                    found = layout.columns.get(column)
                    bare = found is None or (
                        not (found.custom or found.best_fit or found.hidden)
                        and found.file_width in (None, default)
                    )
                    if bare:
                        sheet.reset_columns(column, column)
                    else:
                        sheet.set_columns(column, column, xlio.edit.ColumnChange(style=0))
                    continue
                sheet.set_columns(column, column, xlio.edit.ColumnChange(
                    style=index,
                    width=None if own else default,
                    custom_width=None if own else False,
                ))  # fmt: skip
        else:
            for row, base in lines.items():
                top, bottom = marks.pop(row, (False, False))
                change = xlio.edit.RowChange(
                    style=made[base], thick_top=True if top else None,
                    thick_bottom=True if bottom else None,
                )  # fmt: skip
                sheet.set_rows(row, row, change)
        workbook._edited()
        for at in inside:
            index = made[cells[at][0]]
            sheet.set_style(*at, index)
            self._styled[at] = index
        for at in crossings:
            index = made[row_styles[at[0]]]
            sheet.set_style(*at, index)
            self._styled[at] = index
        self._cells = None
        workbook._number_formats = None
        if columns:
            # every row of a styled column has its own cell above and below: a column's edges
            # mark every row, and the sheet's default row, as they mark a cell's (captures
            # style_lines, col_heading; border_lines, col_*; both platforms)
            top, bottom = top_both or bottom_next, bottom_own or top_both
            self._raise_default_height(thick_top=top, thick_bottom=bottom)
            if top or bottom:
                layout = self._layout()
                rows = set(layout.rows) | {r for r, _ in self._cell_info()}
                change = xlio.edit.RowChange(
                    thick_top=True if top else None, thick_bottom=True if bottom else None
                )
                for row in sorted(rows):
                    sheet.set_rows(row, row, change)
                workbook._rebase()  # the marks in before a refit sets the rows' heights
        else:
            fit = set(builtins_range(r1, r2 + 1))
            # the rows beside the styled ones that its edges mark, refitted (captures
            # style_lines, row_heading; border_lines, row_* and rows_total; both platforms)
            for row, (top, bottom) in sorted(marks.items()):
                sheet.set_rows(row, row, xlio.edit.RowChange(
                    thick_top=True if top else None, thick_bottom=True if bottom else None
                ))  # fmt: skip
                fit.add(row)
            workbook._rebase()  # the rows' changes in before a refit sets their heights
            self.fit_rows.update(fit)
            self._note_row_fits(fit)

    # Layout ----------------------------------------------------------------------------------

    def _layout(self, *, strict: bool = False) -> Layout:
        """The sheet's columns, rows and merges as the edits so far leave them."""
        buffer = io.BytesIO()
        self._workbook._write_to(buffer)
        return Layout(buffer.getvalue(), self._name, self._workbook.platform, strict=strict)

    def set_column_width(self, columns: Line | tuple[Line, Line], width: float) -> None:
        """Set columns' width (``"B"``, ``"B:D"``, ``(2, 4)``), in Excel's Column Width units.

        The width is the number the Column Width dialog shows, in digits of the workbook's
        Normal font; the file stores it as Excel does for the workbook's platform. 0 hides
        the columns, as in Excel.

        Raises:
            ValueError: Not columns of a sheet, or a width outside 0 to 255.
        """
        self._guard("format_columns")
        if not 0 <= width <= MAX_WIDTH:
            raise ValueError(f"a column's width is from 0 to 255: {width!r}")
        first, last = column_span(columns)
        if width == 0:
            change = xlio.edit.ColumnChange(width=0.0, custom_width=True, best_fit=False)
        else:
            file_width = self._workbook._layout_units().file_width(width)
            # a hidden column given a width is shown, as Excel shows it (capture hide_then_size)
            change = xlio.edit.ColumnChange(
                width=file_width, custom_width=True, best_fit=False, hidden=False
            )
        self._note_widths(first, last, change.width or 0.0)
        if width:  # xlio keeps a pending change per span: a span hidden here gets this one too
            for lo, hi in [s for s in self._hidden_spans if s[0] <= last and s[1] >= first]:
                if first <= lo and hi <= last:
                    self._xlio().set_columns(lo, hi, change)
                else:
                    self._workbook._rebase()
                self._hidden_spans.discard((lo, hi))
        self._xlio().set_columns(first, last, change)
        self._workbook._edited()

    def _note_widths(
        self, first: int, last: int, file_width: float, before: Layout | None = None
    ) -> None:
        """Columns ``first`` to ``last`` take the stored width ``file_width`` now."""
        if self._opened is None:
            layout = before if before is not None else self._layout()
            self._opened = (
                layout.dialog_width_of(None),
                {c: layout.column_dialog_width(c) for c in layout.columns},
            )
        self._clock += 1
        self._width_log.append((self._clock, first, last, file_width))

    def _note_estimates(self, estimates: Estimates) -> None:
        """A column was fitted in other faces than its fonts' own."""
        self._estimates = merged_estimates(self._estimates, estimates)

    def _report_estimates(self) -> None:
        """One notice a code for the columns fitted in other faces than their fonts' own."""
        said = {
            FALLBACK: "that Excel draws in another face where they are not installed; where they "
            "are, Excel's widths differ",
            NO_METRICS: "xlformat does not measure, estimated from another face or size",
        }
        for code, fonts in sorted(self._estimates.items()):
            names = ", ".join(f"{n} (as {face})" for n, face in sorted(fonts.items()))
            self._workbook._notice(Notice(
                code, "approximated",
                f"columns of {self._name!r} were fitted in fonts {said[code]}: {names}",
                sheet=self._name, count=len(fonts),
                context={"fonts": ", ".join(sorted(fonts)),
                         "drawn": ", ".join(fonts[n] for n in sorted(fonts))},
            ))  # fmt: skip
        self._estimates = {}

    def _note_row_fits(self, rows: Iterable[int]) -> None:
        """Excel fits ``rows`` now, at the columns' widths of this moment."""
        self._clock += 1
        for row in rows:
            self._row_fitted[row] = self._clock

    def _width_at(self, column: int, when: int, layout: Layout) -> float:
        """The column's width in dialog units at ``when``; ``layout`` holds the current ones."""
        changed, value = False, 0.0
        for time, first, last, file_width in self._width_log:
            if first <= column <= last:
                if time > when:
                    if not changed and self._opened is not None:
                        return self._opened[1].get(column, self._opened[0])
                    break
                changed, value = True, file_width
        if not changed:
            return layout.column_dialog_width(column)
        return layout.dialog_width_of(value)

    def _fitted_widths(self, row: int, layout: Layout) -> dict[int, float]:
        """The widths of the columns changed since Excel last fitted ``row``, as they were then."""
        when = self._row_fitted.get(row, 0)
        columns = {
            c
            for time, first, last, _ in self._width_log
            if time > when
            for c in builtins_range(first, min(last, max(layout.last_column, 1)) + 1)
        }
        return {c: self._width_at(c, when, layout) for c in columns}

    def set_row_height(self, rows: Line | tuple[Line, Line], height: float) -> None:
        """Set rows' height (``3``, ``"3:5"``, ``(3, 5)``), in points; 0 hides the rows.

        Route: the object model's ``RowHeight`` (captured on both platforms); the Row Height
        dialog (Format > Row > Height) is not captured apart.

        The height is stored as Excel stores it for the workbook's platform: in whole quarter
        pixels on Windows (22.3 is saved as 22.35), in whole quarter points on the Mac (22.3 is
        saved as 22.25).

        Raises:
            ValueError: Not rows of a sheet, or a height outside 0 to 409.5.
        """
        self._guard("format_rows")
        if not 0 <= height <= MAX_HEIGHT:
            raise ValueError(f"a row's height is from 0 to 409.5 points: {height!r}")
        first, last = row_span(rows)
        stored = stored_height(height, self._workbook.platform)
        self._xlio().set_rows(first, last, xlio.edit.RowChange(height=stored, custom_height=True))
        self._workbook._edited()

    def set_default_column_width(self, width: float) -> None:
        """Set the sheet's default column width, as Excel's Default Width does.

        In Column Width dialog units, as :meth:`set_column_width`; columns with a width of
        their own keep it. Excel changes only the sheet's ``defaultColWidth`` (xlio's capture
        ``sheet_format``, both platforms).

        Raises:
            ValueError: A width outside 0 to 255.
        """
        self._guard("format_columns")
        if not 0 <= width <= MAX_WIDTH:
            raise ValueError(f"a column's width is from 0 to 255: {width!r}")
        layout = self._layout()
        file_width = 0.0 if width == 0 else layout.file_width(width)
        # a sheet without <sheetFormatPr> takes one, with the Normal font's row height
        height = None if layout.default_height is not None else layout.fit_height([])
        self._xlio().set_sheet_format(
            xlio.edit.SheetFormat(default_column_width=file_width, default_row_height=height)
        )
        self._workbook._edited()

    def autofit_columns(self, range: str | None = None) -> None:
        """Fit columns' widths to their contents, as a double-click on the column border does.

        By default every column from A to the sheet's last cell. Each column takes the width
        of its widest displayed text in the range, measured in the cell's font. A text with line
        breaks is one line in a cell without Wrap Text, as Excel shows it there, so it takes the
        width of all its lines end to end; a wrapped cell gives its widest line as it wraps at
        the column's width, or at the width its row was last fitted at when that is wider. A
        header with a filter button, an AutoFilter's or a table's, makes room for the button
        (unless it is a number or a date), and a table's header is measured in bold where its
        style draws it so. Merged cells and hidden rows do not count, and a column with nothing to
        show, or hidden, keeps its width.

        A font Excel does not have is measured in the face it draws instead
        (``xlformat.fallback_font``); a size xlformat does not measure is estimated.

        Raises:
            LookupError: Excel draws a font of these cells, or the workbook's Normal font, in a
                face xlformat does not measure. Nothing is changed.
        """
        self._guard("format_columns")
        layout = self._layout(strict=True)
        bounds = self._fit_bounds(range, layout)
        if bounds is None:
            return
        r1, c1, r2, c2 = bounds
        views = self.cells(f"{address(r1, c1)}:{address(r2, c2)}")
        buttons, bold = self._header_cells()
        sheet = self._xlio()
        fitted: list[tuple[int, float, Estimates]] = []
        for c in builtins_range(c1, c2 + 1):
            if layout.column_dialog_width(c) == 0:
                continue
            layout.estimates()
            cells: list[tuple[str, xlio.CellFormat, float | None, bool]] = []
            headers: list[tuple[str, xlio.CellFormat, float | None, bool]] = []
            for r, row in enumerate(views):
                at = (r1 + r, c)
                found = layout.rows.get(at[0])
                merge = layout.merge_of(*at)
                if (found is not None and found.hidden) or (merge and merge[:2] != merge[2:]):
                    continue
                view = row[c - c1]
                # a wrapped cell wraps at the column's width, or at the width its row was
                # fitted at if that is wider: Excel does not refit a row when its column's width
                # changes (xlformat's capture wrap_fit, its held and capped cases included)
                wrap = max(
                    layout.column_dialog_width(c),
                    self._width_at(c, self._row_fitted.get(at[0], 0), layout),
                )
                text = _autofit_text(view, self._workbook)
                general = _general_number(view)
                # a number or a date never wraps (xlformat's capture wrap_numbers)
                one_line = not general and not isinstance(
                    view.value, str | bool | xlrecalc.ErrorValue
                )
                fmt = _bold(view._raw) if at in bold else view._raw
                # a number or a date makes no room for the button (capture wrap_buttons there)
                buttoned = at in buttons and isinstance(view.value, str)
                found_cell = (text, fmt, None if one_line else wrap, general)
                (headers if buttoned else cells).append(found_cell)
            fits = (layout.fit_width(cells), layout.fit_width(headers, drop_down=True))
            points = max((p for p in fits if p is not None), default=None)
            if points is None:
                continue
            width = min(layout.file_width_from_points(points), layout.file_width(MAX_WIDTH))
            if width == layout.stored_width(c):
                continue  # a fit that keeps the width changes nothing (capture wrap_held, Windows)
            fitted.append((c, width, layout.estimates()))
        for c, width, estimates in fitted:
            self._note_widths(c, c, width, layout)
            self._note_estimates(estimates)
            sheet.set_columns(c, c, xlio.edit.ColumnChange(width=width, best_fit=True))
        self._workbook._edited()

    def _header_cells(self) -> tuple[frozenset[tuple[int, int]], frozenset[tuple[int, int]]]:
        """The cells that draw a filter button, and those a table's style draws in bold.

        An AutoFilter's and a table's headers, but for the columns whose button is hidden.
        """
        _, data = self._workbook._engine_snapshot()
        buttons: list[tuple[int, int]] = []
        bold: list[tuple[int, int]] = []
        with _reading.shared(data) as book:
            sheet = book.sheet(self._name)
            own = {s.name: s for s in book.styles.table_styles.styles}
            for found in (sheet.autofilter, *(t.autofilter for t in sheet.tables)):
                if found is None or found.ref is None:
                    continue
                r1, c1, _, c2 = area(found.ref)
                hidden = {
                    f.column_id for f in found.columns if f.hidden_button or not f.show_button
                }
                buttons += [
                    (r1, c) for c in builtins_range(c1, c2 + 1) if c - c1 not in hidden
                ]  # fmt: skip
            for t in sheet.tables:
                name = None if t.style is None else t.style.name
                style = None if name is None else own.get(name) or xlio.presets.table_style(name)
                header = None if style is None else style.element("headerRow")
                dxf = None if header is None else header.dxf
                if t.header_row_count and dxf is not None and dxf.font is not None and (
                    dxf.font.bold
                ):  # fmt: skip
                    r1, c1, _, c2 = area(t.ref)
                    bold += [(r1, c) for c in builtins_range(c1, c2 + 1)]
        return frozenset(buttons), frozenset(bold)

    def autofit_rows(self, range: str | None = None) -> None:
        """Fit rows' heights to their contents, as a double-click on the row border does.

        By default every row from 1 to the sheet's last cell. A row takes the height of its
        tallest displayed cell, every column of the row counted, as xlformat measures Excel's
        fit; a cell merged across rows does not count, one merged across columns counts its
        font only, and a hidden column's cell not at all. Hidden rows keep their height.

        A font Excel does not have is measured in the face it draws instead
        (``xlformat.fallback_font``); a size xlformat does not measure is estimated.

        Raises:
            LookupError: Excel draws a font of these cells, or the workbook's Normal font, in a
                face xlformat does not measure. Nothing is changed.
        """
        self._guard("format_rows")
        layout = self._layout(strict=True)
        bounds = self._fit_bounds(range, layout)
        if bounds is None:
            return
        r1, _, r2, _ = bounds
        fitted = {}
        for row in builtins_range(r1, r2 + 1):
            found = layout.rows.get(row)
            if found is not None and found.hidden:
                continue
            fitted[row] = self._row_fit(row, layout, always=True)
        for row, fit in fitted.items():  # every row measured before any is changed
            if fit is not None:
                self._xlio().set_rows(row, row, fit)
        self._note_row_fits(builtins_range(r1, r2 + 1))
        self._workbook._edited()

    def _row_fit(
        self, row: int, layout: Layout, *, always: bool, widths: dict[int, float] | None = None
    ) -> xlio.edit.RowChange | None:
        """The height Excel fits ``row`` to; with ``always`` false, ``None`` if it is the same.

        ``widths``: columns' widths in dialog units where they are not the current ones.
        """
        last = max(layout.last_column, 1)
        views = self.cells(f"A{row}:{address(row, last)}")[0]
        cells = []
        for c, view in enumerate(views, start=1):
            if layout.column_dialog_width(c) == 0:
                continue
            merge = layout.merge_of(row, c)
            if merge is not None and merge[0] != merge[2]:
                continue
            if merge is not None and merge[1] != merge[3]:
                fmt = view._raw
                alignment = fmt.alignment
                if alignment is not None and alignment.wrap_text:
                    fmt = dataclasses.replace(
                        fmt, alignment=dataclasses.replace(alignment, wrap_text=False)
                    )
                cells.append((c, view.text, fmt))
                continue
            if (row, c) not in layout.records:
                # a cell without a record takes the row's style, else its column's (xlformat's
                # CAPTURING item 119): the row's font comes in as row_font below
                if row in layout.row_fonts:
                    continue
                if c in layout.column_formats:
                    cells.append((c, "", layout.column_formats[c]))
                    continue
            cells.append((c, view.text, view._raw))
        info = layout.rows.get(row)
        top = info is not None and info.thick_top
        bottom = info is not None and info.thick_bottom
        row_font = layout.row_fonts.get(row)
        if row_font is None:
            # a row without a style of its own fits by every styled column's font, beyond its
            # cells too (xlformat's CAPTURING item 119): an empty cell in each
            cells += [(c, "", fmt) for c, fmt in sorted(layout.column_formats.items()) if c > last]
        # the row's thick marks add a device unit each (capture style_lines; xlformat)
        height = layout.fit_height(
            cells, widths, thick_top=top, thick_bottom=bottom, row_font=row_font
        )
        if always or abs(height - layout.current_height(row)) > 0.001:
            descent = layout.fit_descent(
                cells, row_font=row_font, thick_top=top, thick_bottom=bottom
            )
            return xlio.edit.RowChange(
                height=height, custom_height=False, descent=descent,
                thick_top=True if top else None, thick_bottom=True if bottom else None,
            )  # fmt: skip
        return None

    def _fit_bounds(self, range: str | None, layout: Layout) -> tuple[int, int, int, int] | None:
        """The range to fit, cut to the sheet's last cell; ``None`` when nothing is there."""
        if layout.last_row == 0:
            return None
        if range is None:
            return 1, 1, layout.last_row, layout.last_column
        r1, c1, r2, c2 = area(range)
        r2, c2 = min(r2, layout.last_row), min(c2, layout.last_column)
        if r1 > r2 or c1 > c2:
            return None
        return r1, c1, r2, c2

    def _refit(self) -> None:
        """Make the refits Excel makes as text is typed (at the save, from the final values).

        A column not sized by hand widens for a typed number or date that does not fit, or a
        number given a number format it no longer fits in; a row without a height set by hand
        refits for a typed line break or a change of font or alignment (captures
        ``layout_accept`` and ``refit``).
        """
        workbook = self._workbook
        if not (self.widen_cells or self.fit_rows):
            return
        layout = self._layout()
        if self.widen_cells and workbook.refit_columns:
            by_column: dict[int, list[int]] = {}
            for row, column in sorted(self.widen_cells):
                by_column.setdefault(column, []).append(row)
            for column, rows in by_column.items():
                if layout.sized_by_hand(column) or layout.column_dialog_width(column) == 0:
                    continue
                layout.estimates()
                wanted = [self._typed_width(r, column, layout) for r in rows]
                points = max((w for w in wanted if w is not None), default=None)
                if points is not None:
                    self._note_estimates(layout.estimates())
                    width = layout.file_width_from_points(points)
                    self._note_widths(column, column, width, layout)
                    self._xlio().set_columns(
                        column, column, xlio.edit.ColumnChange(width=width, best_fit=True)
                    )
        if self.fit_rows and workbook.refit_rows:
            for row in sorted(self.fit_rows):
                if not layout.row_is_custom(row):
                    widths = self._fitted_widths(row, layout)
                    fit = self._row_fit(row, layout, always=False, widths=widths)
                    if fit is not None:
                        self._xlio().set_rows(row, row, fit)
        self.widen_cells.clear()
        self.fit_rows.clear()

    def _typed_width(self, row: int, column: int, layout: Layout) -> float | None:
        """The points a typed number widens its column to (xlformat's ``typed_width``)."""
        view = self.cells(address(row, column))[0][0]
        fmt, value = view._raw, _measured(view.value)
        if value is None or isinstance(value, str):
            return None
        code = fmt.number_format or self._workbook._viewer.builtin_format(fmt.number_format_id)
        text = _autofit_text(view, self._workbook, code)
        settings = self._workbook._viewer.regional_settings
        return layout.typed_width(value, text, code, fmt, column, settings)

    def hide_columns(self, columns: Line | tuple[Line, Line]) -> None:
        """Hide columns (``"C"``, ``"C:E"``, ``(3, 5)``); each keeps its width.

        Route: the object model's ``EntireColumn.Hidden``; Format > Column > Hide is not
        captured apart.
        """
        self._guard("format_columns")
        span = column_span(columns)
        self._xlio().set_columns(*span, xlio.edit.ColumnChange(hidden=True))
        self._hidden_spans.add(span)
        self._workbook._edited()

    def show_columns(self, columns: Line | tuple[Line, Line]) -> None:
        """Show hidden columns, at the width each had.

        Route: the object model's ``EntireColumn.Hidden``; Format > Column > Unhide is not
        captured apart.
        """
        self._guard("format_columns")
        self._xlio().set_columns(*column_span(columns), xlio.edit.ColumnChange(hidden=False))
        self._workbook._edited()

    def hide_rows(self, rows: Line | tuple[Line, Line]) -> None:
        """Hide rows (``5``, ``"5:7"``, ``(5, 7)``); each keeps its height.

        Route: the object model's ``EntireRow.Hidden``; Format > Row > Hide is not captured
        apart.
        """
        self._guard("format_rows")
        self._xlio().set_rows(*row_span(rows), xlio.edit.RowChange(hidden=True))
        self._workbook._edited()

    def show_rows(self, rows: Line | tuple[Line, Line]) -> None:
        """Show hidden rows, at the height each had.

        Route: the object model's ``EntireRow.Hidden``; Format > Row > Unhide is not captured
        apart.
        """
        self._guard("format_rows")
        self._xlio().set_rows(*row_span(rows), xlio.edit.RowChange(hidden=False))
        self._workbook._edited()

    def merge_cells(self, range: str, *, center: bool = False, discard: bool = False) -> None:
        """Merge the range's cells; ``center=True`` is Merge & Center.

        As Excel merges them (xlio's capture ``layout_apply``): the top-left cell keeps its
        content and every cell of the range takes a copy of its format; Merge & Center also
        centers it.

        Raises:
            RefusedError: ``merge.discards_values``: a cell other than the top-left one holds a
                value, and ``discard`` is not set (Excel asks before it discards them); with
                ``discard``, they are emptied.
                ``range.legacy_array``: the range meets an array formula over several cells,
                whole or in part, and ``range.pivot_table``: a pivot table's cells (capture
                ``overwrites``).
            UnsupportedError: ``merge.overlap``: the range overlaps a merged range (Excel merges
                the two); ``range.spill``: it covers a spilling formula off its first cell while
                that cell holds content (not captured). A merge over a spill is made as in Excel
                (capture ``overwrites``, Windows, and xlio's ``spill_merge``, both platforms): the
                formula stays at its cell, or moves to the merge's first cell where the merge
                covers it elsewhere, showing ``#SPILL!``, and so do the formulas that read it.
            ValueError: A range of one cell.
        """
        self._guard("sheet", range)
        r1, c1, r2, c2 = area(range)
        if (r1, c1) == (r2, c2):
            raise ValueError(f"a merge covers more than one cell: {range!r}")
        layout = self._layout()
        for m in layout.merges:
            if m[0] <= r2 and r1 <= m[2] and m[1] <= c2 and c1 <= m[3]:
                raise UnsupportedError(
                    "merge.overlap",
                    f"{range} overlaps the merged range {address(m[0], m[1])}:"
                    f"{address(m[2], m[3])}",
                    sheet=self._name,
                    cells=(range,),
                )
        self._refuse_held((r1, c1, r2, c2))
        self._refuse_arrays((r1, c1, r2, c2), "merged cells")
        _, data = self._workbook._engine_snapshot()
        with _reading.shared(data) as book:
            cells = list(book.sheet(self._name).cells(range))
        covered = [
            (c.row, c.column)
            for c in cells
            if (c.value is not None or c.formula is not None) and (c.row, c.column) != (r1, c1)
        ]
        if covered and not discard:
            raise RefusedError(
                "merge.discards_values",
                f"merging {range} would discard {len(covered)} value(s) outside its top-left "
                "cell; pass discard=True to merge anyway, as Excel does when asked",
                sheet=self._name,
                cells=tuple(address(*at) for at in covered[:1000]),
            )
        if center:  # the whole range: xlio's merge copies the top-left format as stored
            self.format(range, alignment=Alignment(horizontal="center"))
        spills = self._held().spills
        for spill in spills.meeting((r1, c1, r2, c2)):
            anchor = spill[:2]
            inside = r1 <= anchor[0] <= r2 and c1 <= anchor[1] <= c2
            top_filled = any(
                (c.row, c.column) == (r1, c1) and (c.value is not None or c.formula is not None)
                for c in cells
            )
            if inside and anchor != (r1, c1) and top_filled:
                raise UnsupportedError(
                    "range.spill",
                    f"the merge covers the formula spilling from {address(*anchor)}, and its first "
                    f"cell {address(r1, c1)} holds content, a case not captured: nothing was "
                    "changed",
                    sheet=self._name, cells=(range,),
                )  # fmt: skip
        for at in covered:
            if spills.at(*at) is not None:
                continue  # a spill's cell, its formula's too: xlio's merge leaves it as Excel does
            self._xlio().clear(*at)
            self._formula_cells().discard(at)
            self.entered.pop(at, None)
            self.edited.add(at)
        met = spills.meeting((r1, c1, r2, c2))
        over_spill = bool(met)
        self.marked.update(spill[:2] for spill in met)  # its formula is computed anew
        if over_spill:  # xlio merges over a spill with no change to its cells in the same edit
            self._workbook._rebase()
        self._xlio().merge(r1, c1, r2, c2)
        if over_spill:  # written now: later changes to the spill's cells are edits of their own
            self._workbook._rebase()
        self._merged.add((r1, c1, r2, c2))
        self._mark_box((r1, c1, r2, c2))
        self._workbook._edited()

    def _mark_box(self, box: tuple[int, int, int, int]) -> None:
        """Tell the formula engine the cells of a merge or table made or undone have changed.

        A spill they block, or free, is computed anew (xlrecalc reads merges and tables from the
        file it loads; ``Workbook._engine`` passes these cells to its ``mark_changed``).
        """
        r1, c1, r2, c2 = box
        self.marked.update(
            (r, c) for r in builtins_range(r1, r2 + 1) for c in builtins_range(c1, c2 + 1)
        )

    def unmerge_cells(self, range: str) -> None:
        """Unmerge every merged range the range touches, as Excel's Unmerge Cells does.

        The cells keep the formats the merge gave them, and no value comes back.

        Raises:
            UnsupportedError: ``merge.unmerge_new``: a merge made since the workbook was opened
                (not yet undone).
        """
        self._guard("sheet", range)
        r1, c1, r2, c2 = area(range)
        touched = [
            m
            for m in self._layout().merges
            if m[0] <= r2 and r1 <= m[2] and m[1] <= c2 and c1 <= m[3]
        ]
        for m in touched:
            if m in self._merged:
                raise UnsupportedError(
                    "merge.unmerge_new",
                    "a merge made since the workbook was opened is not undone yet",
                    sheet=self._name,
                    cells=(f"{address(m[0], m[1])}:{address(m[2], m[3])}",),
                )
        for m in touched:
            self._xlio().unmerge(*m)
            self._mark_box(m)
        self._workbook._edited()

    # Find and replace -------------------------------------------------------------------------

    def _found(
        self,
        what: str,
        range: str | None,
        match_case: bool,
        match_entire_cell: bool,
        look_in: str = "formulas",
    ) -> list[tuple[int, int, str, re.Match[str], bool, bool]]:
        """The cells whose formula-bar text matches, by rows.

        Each as (row, column, text, match, quote prefix, in an array formula).
        """
        pattern = _find_pattern(what, match_case)
        engine, data = self._workbook._engine_snapshot()
        box = area(range) if range is not None else None
        with _reading.shared(data) as book:
            sheet = book.sheet(self._name)
            notes: dict[tuple[int, int], str] = {}
            if look_in == "notes":
                threads = {cell_position(t.ref) for t in sheet.threaded_comments}
                for note in sheet.comments:
                    at = cell_position(note.ref)
                    if at not in threads:  # a thread's placeholder is not a note
                        notes[at] = note.text.text
            cells = notes if look_in == "notes" else [(c.row, c.column) for c in sheet.cells()]
            places = sorted(
                (row, column)
                for row, column in cells
                if box is None or (box[0] <= row <= box[2] and box[1] <= column <= box[3])
            )
            arrays = [
                area(f.formula.ref)
                for f in sheet.formulas()
                if f.formula.kind == "array" and f.formula.ref
            ]
        if not places:
            return []
        first = min(r for r, _ in places), min(c for _, c in places)
        last = max(r for r, _ in places), max(c for _, c in places)
        formats, _ = self._formats(data, address(*first) + ":" + address(*last))
        viewer = self._workbook._viewer
        date1904 = self._workbook.date1904
        out = []
        for row, column in places:
            ref = self._ref(address(row, column))
            fmt = formats.get((row, column)) or formats[None]
            code = fmt.number_format or viewer.builtin_format(fmt.number_format_id)
            value = engine.value(ref)
            if look_in == "notes":
                text = notes[row, column]
            elif look_in == "values" and not (
                isinstance(value, float) and xlformat.NumberFormat.parse(code).is_date
            ):
                text = _text(value, code, date1904, viewer)
            else:  # a date's displayed text is not searched (capture find_look_in)
                formula = engine.formula(ref)
                if formula and not viewer.usual:
                    formula = self._bar_formula(engine, ref) or formula
                text = formula or _bar_text(value, code, date1904, viewer)
            if text == "":
                continue
            found = pattern.fullmatch(text) if match_entire_cell else pattern.search(text)
            if found is None:
                continue
            in_array = any(a <= row <= c and b <= column <= d for a, b, c, d in arrays)
            out.append((row, column, text, found, fmt.quote_prefix, in_array))
        return out

    def _bar_formula(self, engine: xlrecalc.Workbook, ref: str) -> str | None:
        """A formula as the formula bar shows it in the viewer's region: ``=A1*1,5+SUM(A1;A2)``.

        By ``FORMULATEXT``, computed in a free cell of the engine's workbook, emptied after.
        """
        free = self._ref(address(MAX_ROW, MAX_COLUMN))
        if engine.formula(free) is not None or engine.value(free) is not None:
            return None
        engine.set_formula(free, f"=FORMULATEXT({ref})", fill_table_column=False)
        text = engine.value(free)
        engine.set(free, None)
        return text if isinstance(text, str) else None

    def find_all(
        self,
        what: str,
        *,
        range: str | None = None,
        look_in: Literal["formulas", "values", "notes"] = "formulas",
        match_case: bool = False,
        match_entire_cell: bool = False,
    ) -> list[str]:
        """The cells Find All lists for ``what``, by rows, as ``"B2"``.

        ``look_in`` is the dialog's Look in (capture ``find_look_in``, both platforms):
        ``"formulas"`` reads a cell as the formula bar shows it: a formula's text, a number
        without its format (1234 under ``#,##0`` is ``1234``), a date as ``3/5/2025``,
        ``TRUE`` (the cells Replace All changes for the same options: captures ``replace_all``
        and ``replace_more``); ``"values"`` reads the displayed text (``1,234``, a formula's
        result), except a date, which is read as in formulas (Excel does not find a date by its
        displayed text); ``"notes"`` reads the notes' text. ``*`` stands for any characters,
        ``?`` for one, ``~`` before either for itself, and case counts only with
        ``match_case``. ``range`` limits the search to its cells (one cell is that cell);
        ``None`` searches the sheet.

        Raises:
            ValueError: ``what`` is empty, or ``look_in`` not one of the three.
        """
        if look_in not in ("formulas", "values", "notes"):
            raise ValueError(f"look_in must be 'formulas', 'values' or 'notes': {look_in!r}")
        found = self._found(what, range, match_case, match_entire_cell, look_in)
        return [address(r, c) for r, c, *_ in found]

    def replace_all(
        self,
        what: str,
        replacement: str,
        *,
        range: str | None = None,
        match_case: bool = False,
        match_entire_cell: bool = False,
    ) -> int:
        """Replace ``what`` with ``replacement`` in the cells, as Replace All; returns how many.

        Both are texts as a person types them in the workbook's region: under Germany's settings
        1.5 is found as ``1,5``, in a formula too (``=A1*1,5+SUM(A1;A2)``), and what a cell then
        holds is read so again (capture ``region_edits``, both platforms).
        Cells are searched as :meth:`find_all` searches them. Each match is replaced (``*``
        taking as few characters as it can: ``a*b`` in ``aXbYb`` makes ``ZYb``), and the cell
        is entered again as typed (:meth:`enter`): ``x12`` without ``x`` is the number 12,
        ``zz=1`` without ``zz`` the formula ``=1``, a formula's text is a new formula
        (``=A6*2`` with ``A6`` replaced by ``A1`` reads A1). A quote-prefixed cell stays text and
        keeps its mark; a cell replaced by nothing is emptied. Route: Replace All, as the
        object model's ``Range.Replace`` makes it (captures ``replace_all`` and ``replace_more``,
        both platforms the same).

        Raises:
            ValueError: ``what`` is empty.
            RefusedError: ``replace.formula``: a replacement would make a formula Excel does not
                take; ``replace.array``: a matching cell is in an array formula;
                ``protection.locked``: a cell to change is locked on a protected sheet. Nothing
                is changed.
        """
        found = self._found(what, range, match_case, match_entire_cell)
        plans = self._replacements(found, what, replacement, match_case, match_entire_cell)
        for row, column, text, prefixed in plans:
            self._put_replaced(row, column, text, prefixed)
        return len(plans)

    def _replacements(
        self,
        found: list[tuple[int, int, str, re.Match[str], bool, bool]],
        what: str,
        replacement: str,
        match_case: bool,
        match_entire_cell: bool,
    ) -> list[tuple[int, int, str, bool]]:
        """Each found cell's new text, every one checked before any is written."""
        pattern = _find_pattern(what, match_case)
        plans = []
        for row, column, text, _, prefixed, in_array in found:
            at = address(row, column)
            if in_array:
                raise RefusedError(
                    "replace.array", f"{at} is part of an array formula", sheet=self._name,
                    cells=(at,),
                )  # fmt: skip
            new = replacement if match_entire_cell else pattern.sub(lambda _: replacement, text)
            if new == text:
                continue
            if new.startswith("=") and not prefixed:
                viewer = self._workbook._viewer
                try:
                    typed = new  # in English, as the engine reads it
                    if not viewer.usual:
                        read = xlio.convert_text(new, entry="typed", **viewer.options).formula
                        if read is None:
                            raise xlrecalc.FormulaError("not one in this region's separators")
                        typed = "=" + read
                    xlrecalc.Formula.parse(typed, **viewer.options)
                except xlrecalc.FormulaError as exc:
                    raise RefusedError(
                        "replace.formula",
                        f"{at} would hold {new!r}, a formula Excel does not take: {exc}",
                        sheet=self._name,
                        cells=(at,),
                    ) from exc
            self._guard_cells(box=(row, column, row, column))
            plans.append((row, column, new, prefixed))
        return plans

    def _put_replaced(self, row: int, column: int, text: str, prefixed: bool) -> None:
        if prefixed and text != "":
            self.set(address(row, column), text)  # stays text; the cell keeps its mark
        else:
            self._enter(row, column, text, "typed")

    # Protection ------------------------------------------------------------------------------

    @property
    def protected(self) -> bool:
        """Whether the sheet is protected (Review > Protect Sheet)."""
        return self._protection_now() is not None

    def protect(
        self,
        password: str | None = None,
        *,
        select_locked_cells: bool = True,
        select_unlocked_cells: bool = True,
        format_cells: bool = False,
        format_columns: bool = False,
        format_rows: bool = False,
        insert_columns: bool = False,
        insert_rows: bool = False,
        insert_hyperlinks: bool = False,
        delete_columns: bool = False,
        delete_rows: bool = False,
        sort: bool = False,
        use_autofilter: bool = False,
        use_pivot_tables: bool = False,
        edit_objects: bool = False,
        edit_scenarios: bool = False,
        user_interface_only: bool = False,
    ) -> None:
        """Protect the sheet, as Review > Protect Sheet does; each keyword is the dialog's box.

        Route: the Protect Sheet dialog, its defaults (selecting cells allowed, nothing else);
        the object model's ``Worksheet.Protect`` writes the same (xlio's capture ``protect``,
        both platforms). The password is stored as Excel 2013 and later store it (SHA-512,
        a random salt, 100,000 iterations).

        On a protected sheet, Excel refuses to change locked cells and every action its boxes
        do not allow (capture ``protected_edits``, both platforms), and so does xlcraft, with
        :class:`RefusedError` (``protection.locked``, ``protection.format_cells`` and the
        others named after these keywords, ``protection.sheet`` for what no box allows: tables,
        conditional formats, validation, merging, cells inserted or deleted).

        ``user_interface_only=True`` is the object model's ``UserInterfaceOnly``: xlcraft's own
        edits to the sheet are allowed until the workbook is closed, while the file is saved
        protected as given; it is not saved (capture ``ui_only``, both platforms), so a workbook
        opened again refuses them.

        Args:
            password: The password, or ``None`` for none. A sheet already protected with a
                password is protected again only with it.
            select_locked_cells: Allow selecting locked cells.
            select_unlocked_cells: Allow selecting unlocked cells.
            format_cells: Allow formatting cells.
            format_columns: Allow formatting columns (widths, hiding).
            format_rows: Allow formatting rows (heights, hiding).
            insert_columns: Allow inserting columns.
            insert_rows: Allow inserting rows.
            insert_hyperlinks: Allow inserting hyperlinks (on unlocked cells).
            delete_columns: Allow deleting columns (whose cells are all unlocked).
            delete_rows: Allow deleting rows (whose cells are all unlocked).
            sort: Allow sorting.
            use_autofilter: Allow using AutoFilter.
            use_pivot_tables: Allow using pivot tables and pivot charts.
            edit_objects: Allow editing objects (notes, pictures).
            edit_scenarios: Allow editing scenarios.
            user_interface_only: Allow xlcraft's own edits until the workbook is closed.

        Raises:
            RefusedError: ``protection.password``: the sheet is protected with a password and
                ``password`` is missing or wrong (Excel asks for it in its Unprotect Sheet
                dialog, or with a wrong one leaves the sheet as it was): nothing is changed.
        """
        self._check_password(password)
        protection = xlio.SheetProtection(
            password=None if password is None else xlio.password_hash(password),
            objects=not edit_objects, scenarios=not edit_scenarios,
            format_cells=not format_cells, format_columns=not format_columns,
            format_rows=not format_rows, insert_columns=not insert_columns,
            insert_rows=not insert_rows, insert_hyperlinks=not insert_hyperlinks,
            delete_columns=not delete_columns, delete_rows=not delete_rows,
            select_locked_cells=not select_locked_cells, sort=not sort,
            auto_filter=not use_autofilter, pivot_tables=not use_pivot_tables,
            select_unlocked_cells=not select_unlocked_cells,
        )  # fmt: skip
        self._xlio().set_protection(protection)
        self._protection_state = [protection]
        self._ui_only = user_interface_only
        self._workbook._edited()

    def unprotect(self, password: str | None = None) -> None:
        """Unprotect the sheet, as Review > Unprotect Sheet does; nothing on a sheet not protected.

        Raises:
            RefusedError: ``protection.password``: the sheet is protected with a password and
                ``password`` is missing or wrong: nothing is changed.
        """
        if self._protection_now() is None:
            return
        self._check_password(password)
        self._xlio().set_protection(None)
        self._protection_state = [None]
        self._ui_only = False
        self._workbook._edited()

    def _protection_now(self) -> xlio.SheetProtection | None:
        if self._protection_state is None:
            with self._workbook._unshared(self._workbook._pkg.workbook) as book:
                self._protection_state = [book.sheet(self._name).protection]
        return self._protection_state[0]

    def _check_password(self, password: str | None) -> None:
        current = self._protection_now()
        stored = None if current is None else current.password
        if stored is not None and (password is None or not stored.verify(password)):
            raise RefusedError(
                "protection.password",
                "the sheet is protected with a password: give the sheet's password",
                sheet=self._name,
            )

    def _guarded(self) -> bool:
        """Whether the sheet's protection applies to xlcraft's edits now."""
        return not self._ui_only and self._protection_now() is not None

    def _guard(self, code: str, cells: str | None = None) -> None:
        """Refuse an action the sheet's protection forbids (``protection.<code>``)."""
        protection = self._protection_now()
        if protection is None or self._ui_only:
            return
        if code != "sheet" and not getattr(protection, _FORBIDS[code]):
            return
        raise RefusedError(
            f"protection.{code}",
            "the sheet is protected"
            + ("" if code == "sheet" else f" and does not allow {code.replace('_', ' ')}")
            + ": unprotect it first, or protect it with user_interface_only=True",
            sheet=self._name,
            cells=(cells,) if cells else (),
        )

    def _guard_lines(self, code: str, at: Line, count: int) -> None:
        """Refuse deleting lines the protection forbids, or that hold locked cells."""
        self._guard(code)
        if not self._guarded():
            return
        rows = code == "delete_rows"
        first = row_span(at)[0] if rows else column_span(at)[0]
        last = first + count - 1
        box = (first, 1, last, MAX_COLUMN) if rows else (1, first, MAX_ROW, last)
        self._guard_cells(box=box, held=False)  # arrays and pivot tables there: xlrecalc refuses

    def _held(self) -> _held.Held:
        """The sheet's arrays, spills and pivot tables, read once a package."""
        package = self._workbook._pkg
        if self._held_in is None or self._held_in[0] is not package:
            with self._workbook._unshared(package.workbook) as book:
                pivots = [
                    package.read(target)
                    for _, kind, target, external in package.relationships(
                        package.sheet(self._name).part
                    )
                    if not external and kind.endswith("/pivotTable")
                ]
                self._held_in = (package, _held.Held(book.sheet(self._name), pivots))
        return self._held_in[1]

    def _refuse_held(
        self,
        box: tuple[int, int, int, int],
        *,
        but: tuple[int, int, int, int] | None = None,
        whole_pivots: bool = False,
    ) -> None:
        """Refuse writing over part of an array formula, or over a pivot table's cells.

        ``but``: cells moved away meanwhile, with the arrays they hold whole. ``whole_pivots``: a
        pivot table whose cells all lie in ``box``, its report filters too, is not refused (the
        edit removes it, :meth:`_remove_pivots`).
        """
        held = self._held()
        for array in held.arrays.meeting(box):
            if not _held.within(array, box) and (but is None or not _held.within(array, but)):
                at = f"{address(*array[:2])}:{address(*array[2:])}"
                raise RefusedError(
                    "range.legacy_array",
                    f"part of the array formula in {at}, which Excel lets no one change: give "
                    "the whole range",
                    sheet=self._name,
                    cells=(at,),
                )
        whole = {
            name for name, boxes in _pivot_tables(held.pivots)
            if whole_pivots and all(_held.within(b, box) for b in boxes)
        }  # fmt: skip
        for name, cells in held.pivots:
            if _held.meets(cells, box) and name not in whole:
                at = f"{address(*cells[:2])}:{address(*cells[2:])}"
                raise RefusedError(
                    "range.pivot_table",
                    f"cells of the pivot table {name!r} ({at}): change it with "
                    "change_pivot_table, change_pivot_field or change_pivot_value, or delete it "
                    "with delete_pivot_table",
                    sheet=self._name,
                    cells=(at,),
                )

    def _note_header_formulas(
        self, table: str, at: Sequence[tuple[int, int]], *, written: bool = False
    ) -> None:
        """Report formulas of a table's header that gave way to texts.

        Those they showed, or ``0`` for one ``written`` into the header of a table that was there.
        """
        if not at:
            return
        cells = tuple(address(*cell) for cell in at)
        more = f" and {len(cells) - 3} more" if len(cells) > 3 else ""
        self._workbook._notice(Notice(
            "table.header_formula", "changed",
            f"table {table}: {len(cells)} header cell(s) held a formula and hold "
            + ("0 now, as Excel writes there" if written else "the text it showed")
            + f", a table's header holding texts alone: {', '.join(cells[:3])}{more}",
            self._name, cells[:1000], len(cells), {"table": table},
        ))  # fmt: skip

    def _remove_pivots(
        self,
        box: tuple[int, int, int, int] | None = None,
        how: str = "the whole sheet's cells",
        *,
        names: Collection[str] | None = None,
    ) -> None:
        """Delete the pivot tables ``box`` holds whole (all: ``None``), each with ``pivot.lost``.

        As Excel removes a table an edit takes whole: Clear All over it, then the edit (captures
        ``overwrites`` and ``pivot_whole``, both platforms).
        """
        for name, boxes in _pivot_tables(self._held().pivots):
            if box is not None and not all(_held.within(b, box) for b in boxes):
                continue
            if names is not None and name not in names:
                continue
            self.delete_pivot_table(name)
            cells = tuple(f"{address(*b[:2])}:{address(*b[2:])}" for b in boxes)
            self._workbook._notice(Notice(
                "pivot.lost", "changed",
                f"pivot table {name!r} was removed with {how}, as Excel removes it",
                sheet=self._name, cells=cells, count=1, context={"table": name, "lost": name},
            ))  # fmt: skip

    def _settle_pasted(self, tiles: Sequence[tuple[int, int, int, int]]) -> None:
        """:meth:`_settle_headers` for the header cells a paste wrote, or a move left empty."""
        self._headers = {
            at for at in self._held().headers if any(_held.within((*at, *at), t) for t in tiles)
        }
        self._settle_headers(shown=True)

    def _settle_headers(self, *, shown: bool = False) -> None:
        """Name the columns of tables by their header cells written just now, as Excel does.

        The text a cell shows is its column's name, with a number after it where another column
        has it; an emptied one is ``Column1``, or the next number free; a formula gives way to
        the text ``0`` (capture ``overwrites_2``), or with ``shown``, as a paste leaves it, the
        text it showed (captures ``overwrites`` and ``overwrites_2``). Formulas that name the
        column follow (both platforms).
        """
        cells, self._headers = sorted(self._headers), set()
        tables: dict[str, list[tuple[int, str]]] = {}
        formulas = self._formula_cells() & set(cells)
        for at in cells:
            table, place = self._held().headers[at]
            # a formula there gives the text 0 in Excel (capture overwrites_2, both platforms)
            text = "0" if at in formulas and not shown else self.texts(address(*at))[0][0]
            tables.setdefault(table, []).append((place, text))
        for table, given in tables.items():
            names = list(self._held().columns[table])
            for place, _ in given:
                names[place] = ""
            for place, text in given:
                names[place] = _free_name(text, names)
            old = self._held().columns[table]
            changed = [k for k, _ in given if names[k] != old[k]]
            if len(changed) > 1:  # two may trade names: each by way of one no column has
                for k in changed:
                    self._rename_table_column(
                        table, self._held().columns[table][k], f"Column{10**6 + k}"
                    )
            for k in changed:
                self._rename_table_column(table, self._held().columns[table][k], names[k])
        for table in tables:
            self._note_header_formulas(
                table,
                [at for at in cells if at in formulas and self._held().headers[at][0] == table],
                written=not shown,
            )
        for at in cells:
            table, place = self._held().headers[at]
            name = self._held().columns[table][place]
            if at in formulas or self.value(address(*at)) != name:
                self._xlio().set(*at, name)
                self._formula_cells().discard(at)
                self.entered.pop(at, None)
                self.widen_cells.discard(at)
                self.edited.add(at)
                self._workbook._edited()

    def _refuse_arrays(self, box: tuple[int, int, int, int], where: str) -> None:
        """Refuse any array formula over several cells in ``box``, part of it or whole."""
        for array in self._held().arrays.meeting(box):
            at = f"{address(*array[:2])}:{address(*array[2:])}"
            raise RefusedError(
                "range.legacy_array",
                f"the array formula in {at}: Excel allows no array formula over several cells in "
                f"{where}",
                sheet=self._name,
                cells=(at,),
            )

    def _free_spill(self, row: int, column: int, empty: bool) -> bool:
        """Before a cell is written: what becomes of the spill it is in, as in Excel.

        Its formula written over, the other cells empty; another cell filled, the formula is
        entered anew, so that the formula engine finds its way blocked (``#SPILL!``) and, once
        the cell is empty again, free. ``False``: a spilled cell emptied, which changes nothing.
        """
        held = self._held()
        box = held.spills.at(row, column)
        if box is None:
            return True
        if (row, column) != box[:2]:
            if empty:
                return False
            self._enter_again(box)
        else:
            self._empty_spill(box)
        return True

    def _free_spills(self, box: tuple[int, int, int, int]) -> None:
        """:meth:`_free_spill` for every spill an area written over meets."""
        for spill in self._held().spills.meeting(box):
            if _held.within((*spill[:2], *spill[:2]), box):
                self._empty_spill(spill)
            else:
                self._enter_again(spill)

    def _clear_spills(self, box: tuple[int, int, int, int]) -> None:
        """Before an area is emptied: a spill whose formula is in it goes whole."""
        for spill in self._held().spills.meeting(box):
            if _held.within((*spill[:2], *spill[:2]), box):
                self._empty_spill(spill)

    def _empty_spill(self, box: tuple[int, int, int, int]) -> None:
        """Empty the spilled cells of the formula in the first cell of ``box``."""
        self._held().spills.drop(box)
        for row in builtins_range(box[0], box[2] + 1):
            for column in builtins_range(box[1], box[3] + 1):
                if (row, column) != box[:2]:
                    self._xlio().clear(row, column)
                    self.edited.add((row, column))

    def _enter_again(self, box: tuple[int, int, int, int]) -> None:
        """Enter the formula that spills over ``box`` again, its cells empty but for it."""
        typed = self.formula(address(*box[:2]))
        text = self._held().formulas[box]
        self._empty_spill(box)
        assert typed is not None
        self._put(*box[:2], typed, text, {}, typed=False)

    def _rules(self) -> list[xlio.DataValidation]:
        """The sheet's validation rules as the edits so far leave them."""
        package = self._workbook._pkg
        if self._rules_in is None or self._rules_in[0] is not package:
            _, data = self._workbook._engine_snapshot()
            with _reading.shared(data) as book:
                own = [s.name.casefold() for s in book.sheets].index(self._name.casefold())
                names = {  # the names this sheet's formulas see: its own over the workbook's
                    n.name.casefold(): n.text
                    for n in sorted(book.defined_names, key=lambda n: n.sheet is not None)
                    if n.sheet is None or n.sheet == own
                }
                rules = list(book.sheet(self._name).data_validations)
                self._rules_in = (package, rules, names)
        return self._rules_in[1]

    def _judge_typed(
        self, typed: Sequence[tuple[int, int, Any, str | None]]
    ) -> list[tuple[str, _validate.Verdict]]:
        """Judge typed values by the cells' validation, in order, before any is written.

        ``typed``: each cell, the value it stores and, for a formula, its file text (the value
        then being the formula as typed). Excel's typing judges each value with the ones typed
        before it in place, formulas that read it recomputed (capture ``enter_validation``,
        both platforms). Returns the values a Warning or Information rule forbids and those not
        judged, for :meth:`_note_judged`.

        Raises:
            RefusedError: ``validation.stop``: a value a Stop rule forbids, with the rule's own
                error title and text, or Excel's. Nothing is written.
        """
        rules = self._rules()
        if not rules or not any(_validate.rule_at(rules, r, c) for r, c, _, _ in typed):
            return []
        engine, _ = self._workbook._engine_snapshot()

        def resolver(ref: xlrecalc.Reference) -> Any:
            text = ref.a1 if ref.sheet is not None else self._ref(ref.a1)
            if ref.is_cell:
                return engine.value(text)
            return tuple(tuple(row) for row in engine.values(text))

        names = self._rules_in[2] if self._rules_in is not None else {}

        def cells(source: str) -> Sequence[Sequence[Any]] | None:
            """A list's source, a range or a name for one, as the engine holds it."""
            text = names.get(source.casefold(), source).removeprefix("=")
            if not _validate.RANGE.fullmatch(text):
                return None
            return engine.values(text if "!" in text else self._ref(text))

        out: list[tuple[str, _validate.Verdict]] = []
        try:
            for row, column, value, file_text in typed:
                at = address(row, column)
                if file_text is not None:
                    engine.set_formula(self._ref(at), str(value))
                else:
                    engine.set(self._ref(at), _validate.engine_value(value))
                rule = _validate.rule_at(rules, row, column)
                if rule is None:
                    continue
                verdict = _validate.judge(
                    rule, row, column, sheet=self._name, resolver=resolver,
                    date1904=self._workbook.date1904, viewer=self._workbook._viewer,
                    now=self._workbook._clock(), typed=engine.value(self._ref(at)), cells=cells,
                )  # fmt: skip
                if verdict.outcome == "fail" and rule.error_style == "stop":
                    title = f"{rule.error_title}: " if rule.error_title else ""
                    raise RefusedError(
                        "validation.stop",
                        f"Excel refuses the value typed in {at}: {title}"
                        f"{rule.error or _validate.DEFAULT_MESSAGE}",
                        sheet=self._name, cells=(at,),
                    )  # fmt: skip
                if verdict.outcome != "pass":
                    out.append((at, verdict))
        finally:
            self._workbook._snapshot = None  # the engine holds the typed values: read anew
        return out

    def _note_judged(self, judged: Sequence[tuple[str, _validate.Verdict]]) -> None:
        """The notices for values entered that a rule forbids, or that no rule judged."""
        groups: dict[str, list[tuple[str, _validate.Verdict]]] = {}
        for at, verdict in judged:
            code = (
                "validation.unchecked" if verdict.outcome == "unchecked"
                else f"validation.{verdict.rule.error_style}"
            )  # fmt: skip
            groups.setdefault(code, []).append((at, verdict))
        for code, found in groups.items():
            cells = tuple(at for at, _ in found)
            rule = found[0][1].rule
            if code == "validation.unchecked":
                text = (
                    f"{len(cells)} value(s) typed were entered without judging the cell's "
                    f"validation ({found[0][1].why}), {cells[0]} first"
                )
            else:
                style = code.partition(".")[2]
                text = (
                    f"{len(cells)} value(s) typed fail the cell's validation, {cells[0]} first, "
                    f"and were entered as a person's {'Yes' if style == 'warning' else 'OK'} "
                    f"to Excel's {style.capitalize()} box enters them"
                )
            self._workbook._notice(Notice(
                code, "kept", text, self._name, cells[:1000], len(cells),
                {"rule": rule.type or "any"},
            ))  # fmt: skip

    def _refuse_long_headers(self, given: Iterable[tuple[tuple[int, int], Any]]) -> None:
        """Refuse a text over 255 characters for a table's header cell, before any change.

        Excel cuts both the column's name and the cell's text to 255 characters, by the object
        model and by typing (capture ``overwrites_7``, both platforms): a script would lose text
        it did not ask to lose, so the edit is refused instead (``docs/differs.md``).
        """
        headers = self._held().headers
        for at, value in given:
            if at in headers and isinstance(value, str) and len(value) > MAX_COLUMN_NAME:
                table, _ = headers[at]
                raise RefusedError(
                    "table.column_long",
                    f"a text of {len(value)} characters for a header cell of the table {table}, "
                    f"where a column's name has {MAX_COLUMN_NAME} at most: Excel would cut it",
                    sheet=self._name, cells=(address(*at),),
                )  # fmt: skip

    def _pivot_text_typed(self, row: int, column: int, text: str, entry: Entry) -> bool:
        """:meth:`_pivot_label_typed` for a text entered, as it stores; a formula is no label."""
        held = self._held().pivots
        if not any(_held.meets(box, (row, column, row, column)) for _, box in held):
            return False
        value, file_text, _ = self._converted(row, column, text, entry)
        if file_text is not None:
            return False
        return self._pivot_label_typed(row, column, value)

    def _move_to_pages(
        self, table: xlio.PivotTable, names: list[str], page: int, field: int, at: str
    ) -> None:
        """Move a row or column field to the report filters, before the filter ``page``.

        As Excel does when the field's name is written over that filter's label (capture
        ``overwrites_6``, both platforms).

        Raises:
            UnsupportedError: ``pivot.change``: the field is a value or a report filter, or on
                no axis; not captured.
        """
        rows = [names[k] for k in table.row_fields if k >= 0]
        columns = [names[k] for k in table.column_fields if k >= 0]
        pages = [names[p.field] for p in table.page_fields]
        moved = names[field]
        if moved not in rows and moved not in columns:
            raise UnsupportedError(
                "pivot.change", f"{moved!r}, a field on neither the rows nor the columns, written "
                "over a report filter's label: not captured, nothing was changed",
                sheet=self._name, cells=(at,),
            )  # fmt: skip
        left = "rows" if moved in rows else "columns"
        pages.insert(pages.index(names[page]), moved)
        self.change_pivot_table(
            table.name, rows=[n for n in rows if n != moved],
            columns=[n for n in columns if n != moved], pages=pages,
        )  # fmt: skip
        self._workbook._notice(Notice(
            "pivot.field_moved", "changed",
            f"pivot table {table.name!r}: {moved!r} written over the report filter "
            f"{names[page]!r}'s label moved the field {moved!r} from the {left} to the report "
            "filters, as Excel does: change_pivot_table puts it back",
            sheet=self._name, cells=(at,), count=1,
            context={"table": table.name, "field": moved, "from": left},
        ))  # fmt: skip

    def _pivot_label_typed(self, row: int, column: int, value: Any) -> bool:
        """Change a pivot table as a value written over one of its labels changes it in Excel.

        ``False``: not a label :func:`_pivot_labels.label_at` reads, which the caller refuses as
        before. Excel refuses an empty label, a value's caption another field has, and a report
        filter's choice that is none of its items (capture ``overwrites_6``, both platforms).
        """
        held = self._held().pivots
        if self._guarded() or not any(_held.meets(b, (row, column, row, column)) for _, b in held):
            return False  # on a protected sheet a label is refused as any cell: not captured
        if value is not None and not isinstance(value, (str, int, float)):
            return False  # a date or another kind of value: not captured
        state = self._workbook._pivot_state()
        found = None
        for at, table in state.tables:
            if at.casefold() == self._name.casefold():
                label = _pivot_labels.label_at(table, row, column)
                if label is not None:
                    found = table, label
                    break
        if found is None:
            return False
        table, label = found
        at = address(row, column)

        def refused(why: str) -> RefusedError:
            return RefusedError(
                "range.pivot_table", f"Excel makes no such change to the pivot table "
                f"{table.name!r}: {why}", sheet=self._name, cells=(at,),
            )  # fmt: skip

        if value is None or value == "":
            raise refused("an item or a field's name is never empty")
        viewer = self._workbook._viewer
        text = _pivot_labels.shown(value, viewer)
        names = [f.name for f in table.cache.fields]

        def named(item: int) -> str:
            assert label.field is not None
            return _pivot_labels.item_text(table, label.field, item, viewer)

        if label.role == "column_header":
            self.change_pivot_table(table.name, column_header_caption=text)
        elif label.role == "row_header":
            self.change_pivot_table(table.name, row_header_caption=text)
        elif label.role == "grand_total":
            self.change_pivot_table(table.name, grand_total_caption=text)
        elif label.role == "caption":
            value_name = table.data_fields[0].name or names[table.data_fields[0].field]
            if text == value_name:
                return True
            taken = {n.casefold() for n in names} | {
                f.caption.casefold() for f in table.fields if f.caption is not None
            }
            if text.casefold() in taken:
                raise refused(f"{text!r} is a field's name already")
            self.change_pivot_value(table.name, value_name, name=text)
        elif label.role in ("page_label", "page_choice"):
            assert label.field is not None
            name, field = names[label.field], table.fields[label.field]
            if label.role == "page_label":
                own = field.caption if field.caption is not None else name
                if text == own:
                    return True
                other = [
                    k for k, n in enumerate(names)
                    if k != label.field and n.casefold() == text.casefold()
                ]  # fmt: skip
                if other:
                    self._move_to_pages(table, names, label.field, other[0], at)
                else:
                    self.change_pivot_field(table.name, name, caption=text)
            else:
                items = [k for k, i in enumerate(field.items) if i.type == "data"]
                match = [
                    k for k in items
                    if named(k).casefold() == text.casefold()
                ]  # fmt: skip
                if not match:
                    raise refused(f"{text!r} is not an item of the field {name!r}")
                item = _pivot_labels.item_value(table, label.field, match[0])
                self.change_pivot_field(table.name, name, page_items=item)
        else:  # an item
            assert label.field is not None
            assert label.item is not None
            name, field = names[label.field], table.fields[label.field]
            items = [k for k, i in enumerate(field.items) if i.type == "data"]
            if text == named(label.item):
                return True
            other = [
                k for k in items if k != label.item
                and named(k).casefold() == text.casefold()
            ]  # fmt: skip
            if other:  # the item named takes this one's place, the others moving down
                order = [k for k in items if k != other[0]]
                order.insert(order.index(label.item), other[0])
                self.change_pivot_field(
                    table.name, name,
                    item_order=[_pivot_labels.item_value(table, label.field, k) for k in order],
                )  # fmt: skip
                moved = named(other[0])
                self._workbook._notice(Notice(
                    "pivot.item_moved", "changed",
                    f"pivot table {table.name!r}: {text!r} written over the item "
                    f"{named(label.item)!r} of {name!r} "
                    f"moved the item {moved!r} there, as Excel does: change_pivot_field's "
                    "item_order puts it back",
                    sheet=self._name, cells=(at,), count=1,
                    context={"table": table.name, "field": name, "item": moved},
                ))  # fmt: skip
            else:
                captions: dict[Any, str] = {
                    _pivot_labels.item_value(table, label.field, k): caption
                    for k in items if (caption := field.items[k].caption) is not None
                }  # fmt: skip
                captions[_pivot_labels.item_value(table, label.field, label.item)] = text
                self.change_pivot_field(table.name, name, item_captions=captions)
        return True

    def _guard_cells(
        self,
        *,
        range_of: str | None = None,
        box: tuple[int, int, int, int] | None = None,
        held: bool = True,
        whole_pivots: bool = False,
    ) -> None:
        """Refuse changing cells of which one is locked (``protection.locked``).

        With ``held``, part of an array formula (``range.legacy_array``) and a pivot table's cells
        (``range.pivot_table``) too; with ``whole_pivots``, a pivot table the cells hold whole is
        not refused.
        """
        if range_of is not None:
            box = area(split_sheet(range_of)[1] if "!" in range_of else range_of)
        assert box is not None
        if held:
            for table in self._held().named_in(box):  # its columns' names change with the cells
                self._workbook._check_table_names(self._name, table)
            self._refuse_held(box, whole_pivots=whole_pivots)
        if self._guarded() and self._any_locked(*box):
            raise RefusedError(
                "protection.locked",
                "the cells include locked cells of a protected sheet: unprotect it first, or "
                "protect it with user_interface_only=True",
                sheet=self._name,
                cells=(address(box[0], box[1]) + ":" + address(box[2], box[3]),),
            )

    def _any_locked(self, r1: int, c1: int, r2: int, c2: int) -> bool:
        """Whether a cell of the area is locked, by its format, its row's or its column's."""
        with self._workbook._unshared(self._workbook._pkg.workbook) as book:
            formats = book.styles.cell_formats
            read = book.sheet(self._name)
            row_styles = {r: f.style or 0 for r, f in read.rows.items() if f.custom_format}
            column_styles = {
                c: span.style
                for span in read.columns
                if span.style
                for c in builtins_range(max(span.min, c1), min(span.max, c2) + 1)
            }

        def locked(style: int) -> bool:
            found = formats[style] if 0 <= style < len(formats) else None
            return found is None or found.protection is None or found.protection.locked

        cells = self._cell_info()
        inside = 0
        for (row, column), (style, _) in cells.items():
            if r1 <= row <= r2 and c1 <= column <= c2:
                inside += 1
                if locked(style):
                    return True
        if inside == (r2 - r1 + 1) * (c2 - c1 + 1):
            return False

        def empty_style(row: int, column: int) -> int:
            return row_styles.get(row, column_styles.get(column, 0))

        if (r2 - r1 + 1) * (c2 - c1 + 1) <= 200_000:
            return any(
                (row, column) not in cells and locked(empty_style(row, column))
                for row in builtins_range(r1, r2 + 1)
                for column in builtins_range(c1, c2 + 1)
            )
        # a large area: locked unless every row in it, or every column, is formatted unlocked
        rows_unlocked = all(
            r in row_styles and not locked(row_styles[r]) for r in builtins_range(r1, r2 + 1)
        )
        columns_unlocked = all(
            c in column_styles and not locked(column_styles[c]) for c in builtins_range(c1, c2 + 1)
        )
        return not (rows_unlocked or columns_unlocked)

    # Page setup -----------------------------------------------------------------------------

    def set_page_setup(
        self,
        *,
        orientation: Literal["portrait", "landscape"] | None = None,
        paper_size: int | None = None,
        scale: int | None = None,
        fit_to: tuple[int, int] | None = None,
        margins: Margins | None = None,
        center_horizontally: bool | None = None,
        center_vertically: bool | None = None,
        header: HeaderFooter | None = None,
        footer: HeaderFooter | None = None,
        first_header: HeaderFooter | None = None,
        first_footer: HeaderFooter | None = None,
        even_header: HeaderFooter | None = None,
        even_footer: HeaderFooter | None = None,
        print_gridlines: bool | None = None,
        print_headings: bool | None = None,
        first_page_number: int | None = None,
        black_and_white: bool | None = None,
        draft: bool | None = None,
        page_order: Literal["down_then_over", "over_then_down"] | None = None,
    ) -> None:
        """Change the sheet's page setup, as File > Page Setup does; ``None`` leaves each as is.

        Route: the Page Setup dialog, the object model's ``PageSetup`` setting the same (capture
        ``page_setup``, both platforms; the keys' cases equal the object model's). What Excel
        takes from the machine's printer, a printer settings part and the printer's paper size
        when none is given, is not written (a known deviation).

        Args:
            orientation: Portrait or landscape.
            paper_size: Excel's paper number (``XlPaperSize``: 1 Letter, 5 Legal, 9 A4).
            scale: Adjust to this percent (10 to 400); turns fitting off.
            fit_to: Fit to (pages wide, pages tall), 0 for automatic (the dialog's blank); turns
                the scale off.
            margins: The margins in inches; a margin left ``None`` stays as it is.
            center_horizontally: Center on the page horizontally.
            center_vertically: Center on the page vertically.
            header: The header (every page, or the odd pages with ``even_header``).
            footer: The footer.
            first_header: A header of its own on the first page ("Different first page").
            first_footer: A footer of its own on the first page.
            even_header: A header of its own on even pages ("Different odd and even pages").
            even_footer: A footer of its own on even pages.
            print_gridlines: Print the gridlines.
            print_headings: Print the row and column headings.
            first_page_number: The first page's number (automatic when not given).
            black_and_white: Print in black and white.
            draft: Print in draft quality.
            page_order: Down, then over, or over, then down.

        Raises:
            ValueError: Both ``scale`` and ``fit_to``, a scale outside 10 to 400, a page count
                outside 0 to 32767, a negative margin or a header over 255 characters: nothing
                is changed.
        """
        if scale is not None and fit_to is not None:
            raise ValueError("give scale or fit_to, not both: the dialog has one or the other")
        if fit_to is not None and (len(fit_to) != 2 or not all(0 <= n <= 32767 for n in fit_to)):
            raise ValueError(f"fit_to is (pages wide, pages tall), each 0 to 32767: {fit_to}")
        if scale is not None and not 10 <= scale <= 400:
            raise ValueError(f"a scale is 10 to 400 percent: {scale}")
        with self._workbook._unshared(self._workbook._pkg.workbook) as book:
            current = book.sheet(self._name).page_setup
        old_margins = current.margins or xlio.PageMargins()
        new_margins = None
        if margins is not None:
            values = {}
            for name in ("left", "right", "top", "bottom", "header", "footer"):
                given = getattr(margins, name)
                if given is not None and given < 0:
                    raise ValueError(f"a margin is 0 or more: {name} {given}")
                old = getattr(old_margins, name)
                values[name] = given if given is not None else (
                    old if old is not None else _NORMAL_MARGINS[name])  # fmt: skip
            new_margins = xlio.PageMargins(**values)
        options = None
        if any(v is not None for v in (center_horizontally, center_vertically, print_gridlines,
                                       print_headings)):  # fmt: skip
            was = current.options or xlio.PrintOptions()
            options = xlio.PrintOptions(
                grid_lines=was.grid_lines if print_gridlines is None else print_gridlines,
                headings=was.headings if print_headings is None else print_headings,
                horizontal_centered=was.horizontal_centered
                if center_horizontally is None else center_horizontally,
                vertical_centered=was.vertical_centered
                if center_vertically is None else center_vertically,
            )  # fmt: skip
        texts = {
            "odd_header": header, "odd_footer": footer, "first_header": first_header,
            "first_footer": first_footer, "even_header": even_header, "even_footer": even_footer,
        }  # fmt: skip
        headers = None
        if any(v is not None for v in texts.values()):
            was_hf = current.header_footer or xlio.HeaderFooter()
            codes = {k: header_footer_code(v) for k, v in texts.items() if v is not None}
            headers = dataclasses.replace(
                was_hf,
                **codes,  # type: ignore[arg-type]
                different_first=was_hf.different_first
                or bool(codes.get("first_header") or codes.get("first_footer")),
                different_odd_even=was_hf.different_odd_even
                or bool(codes.get("even_header") or codes.get("even_footer")),
            )
        change = xlio.edit.PageSetupChange(
            paper_size=paper_size,
            orientation=orientation,
            scale=scale,
            fit_to_width=None if fit_to is None else fit_to[0],
            fit_to_height=None if fit_to is None else fit_to[1],
            fit_to_page=True if fit_to is not None else (False if scale is not None else None),
            first_page_number=first_page_number,
            page_order=None if page_order is None else (
                "downThenOver" if page_order == "down_then_over" else "overThenDown"),
            black_and_white=black_and_white,
            draft=draft,
            margins=new_margins,
            options=options,
            header_footer=headers,
        )  # fmt: skip
        self._xlio().set_page_setup(change)
        self._workbook._edited()

    def set_print_area(self, range: str | Sequence[str] | None) -> None:
        """Set the sheet's print area, as Page Layout > Print Area > Set Print Area does.

        The print area is the sheet's ``Print_Area`` name (capture ``page_setup``: the keys'
        and the object model's ``PageSetup.PrintArea`` write the same), several areas as a
        list; ``None`` clears it.
        """
        self._print_name("Print_Area", None if range is None else
                         ([range] if isinstance(range, str) else list(range)))  # fmt: skip

    def set_print_titles(self, *, rows: str | None = None, columns: str | None = None) -> None:
        """Set the rows and columns repeated on every printed page (Page Setup's Sheet tab).

        ``rows`` such as ``"1:2"``, ``columns`` such as ``"A:B"``; ``None`` leaves each as it
        is, ``""`` clears it. Written as the sheet's ``Print_Titles`` name, the columns first, as
        Excel writes it (capture ``page_setup``).
        """
        with self._workbook._unshared(self._workbook._pkg.workbook) as book:
            found = book.sheet(self._name).print_titles
        was_rows = (found.rows or "").replace("$", "") if found else ""
        was_columns = (found.columns or "").replace("$", "") if found else ""
        rows = was_rows if rows is None else rows
        columns = was_columns if columns is None else columns
        parts = []
        for lines, digits in ((columns, False), (rows, True)):
            if lines:
                first, _, last = lines.partition(":")
                last = last or first
                if first.isdigit() != digits or last.isdigit() != digits:
                    raise ValueError(f"not whole {'rows' if digits else 'columns'}: {lines!r}")
                parts.append(f"${first}:${last}")
        self._print_name("Print_Titles", parts or None)

    def _print_name(self, name: str, areas: list[str] | None) -> None:
        book = self._workbook._pkg.book
        if areas is None:
            with self._workbook._unshared(self._workbook._pkg.workbook) as read:
                sheet_read = read.sheet(self._name)
                found = sheet_read.print_area if name == "Print_Area" else sheet_read.print_titles
            there = found is not None
            if there:
                book.remove_name(name, sheet=self._name)
        else:
            sheet = _quoted_sheet(self._name)
            parts = []
            for part in areas:
                if name == "Print_Area":
                    r1, c1, r2, c2 = area(part)
                    part = f"${address(r1, c1).replace(str(r1), '')}${r1}" + (
                        "" if (r1, c1) == (r2, c2)
                        else f":${address(r2, c2).replace(str(r2), '')}${r2}")  # fmt: skip
                parts.append(f"{sheet}!{part}")
            book.set_name(name, ",".join(parts), sheet=self._name)
            # Excel gives the sheet its page setup with the name (capture page_setup)
            self._xlio().set_page_setup(xlio.edit.PageSetupChange())
        self._workbook._edited()

    # Outline --------------------------------------------------------------------------------

    def group_rows(self, rows: Line | tuple[Line, Line]) -> None:
        """Group rows one level deeper, as Data > Group does on whole rows.

        Route: Group on the rows selected (capture ``outline``, both platforms; the object
        model's ``Range.Group`` gives the same): each row's outline level grows by one, the
        sheet's deepest level follows.

        Raises:
            RefusedError: ``outline.levels``: a row would pass Excel's eighth level.
        """
        self._group(True, row_span(rows), 1)

    def ungroup_rows(self, rows: Line | tuple[Line, Line]) -> None:
        """Ungroup rows one level, as Data > Ungroup does on whole rows.

        Raises:
            ValueError: None of the rows is grouped (Excel's ``Ungroup`` fails there).
        """
        self._group(True, row_span(rows), -1)

    def group_columns(self, columns: Line | tuple[Line, Line]) -> None:
        """Group columns one level deeper, as :meth:`group_rows` groups rows."""
        self._group(False, column_span(columns), 1)

    def ungroup_columns(self, columns: Line | tuple[Line, Line]) -> None:
        """Ungroup columns one level, as :meth:`ungroup_rows` ungroups rows."""
        self._group(False, column_span(columns), -1)

    def collapse_rows(self, rows: Line | tuple[Line, Line]) -> None:
        """Hide the detail of the group holding ``rows``, as Data > Hide Detail does.

        The group is the deepest one the rows are in, as far as it runs; its rows are hidden
        and its summary row (below it, or above as the sheet's outline settings say) is marked
        collapsed (capture ``outline``).

        Raises:
            ValueError: The rows are in no group, nor a group's summary row.
        """
        self._detail(True, row_span(rows), show=False)

    def expand_rows(self, rows: Line | tuple[Line, Line]) -> None:
        """Show the detail of the group holding ``rows``, as Data > Show Detail does.

        The group's rows are shown, but those of a deeper group that stays collapsed, and its
        summary row is no longer marked collapsed.

        Raises:
            ValueError: The rows are in no group, nor a group's summary row.
        """
        self._detail(True, row_span(rows), show=True)

    def collapse_columns(self, columns: Line | tuple[Line, Line]) -> None:
        """Hide the detail of the group holding ``columns``, as :meth:`collapse_rows` does."""
        self._detail(False, column_span(columns), show=False)

    def expand_columns(self, columns: Line | tuple[Line, Line]) -> None:
        """Show the detail of the group holding ``columns``, as :meth:`expand_rows` does."""
        self._detail(False, column_span(columns), show=True)

    def show_outline_levels(self, *, rows: int | None = None, columns: int | None = None) -> None:
        """Show the outline to a level, as the outline's level buttons do (``1`` to ``8``).

        As ``Outline.ShowLevels`` shows them (capture ``outline_levels``, Windows): the lines
        of the levels past it are hidden, the others shown, and only the summary lines of that
        level's groups are marked collapsed.

        Args:
            rows: The level of the rows to show, or ``None`` to leave the rows.
            columns: The level of the columns to show, or ``None`` to leave the columns.

        Raises:
            ValueError: A level outside 1 to 8.
        """
        for level in (rows, columns):
            if level is not None and not 1 <= level <= 8:
                raise ValueError(f"an outline level is 1 to 8: {level}")
        self._guard("sheet")
        for is_rows, level in ((True, rows), (False, columns)):
            if level is None:
                continue
            self._workbook._rebase()
            levels, collapsed, hidden, after, own = self._outline(is_rows)
            marks: dict[int, bool] = {}
            for k in builtins_range(1, max(levels.values(), default=0) + 1):
                runs = sorted(n for n, v in levels.items() if v >= k)
                for start, end in _spans(runs):
                    line = end + 1 if after else start - 1
                    if line >= 1:
                        marks[line] = k == level
            for n, v in levels.items():
                if (v >= level) != (n in hidden):
                    self._change_lines(is_rows, n, n, own, hidden=v >= level)
            for line, mark in marks.items():
                if mark != (line in collapsed):
                    self._change_lines(is_rows, line, line, own, collapsed=mark)
        self._workbook._edited()

    def set_outline_settings(
        self, *, summary_below: bool | None = None, summary_right: bool | None = None
    ) -> None:
        """Set where the outline's summary rows and columns go, as Data > Outline Settings does.

        As the object model's ``Outline.SummaryRow`` and ``SummaryColumn`` set them (capture
        ``outline_settings``, both platforms): the sheet's ``outlinePr`` changes, and a group
        whose detail is hidden is marked collapsed on its summary line on the new side too, its
        mark on the old side kept; nothing is hidden or shown.

        Args:
            summary_below: Summary rows below their detail (``True``, Excel's default) or above
                it (``False``); ``None`` leaves the rows as they are.
            summary_right: Summary columns right of their detail (``True``, the default) or left
                of it (``False``); ``None`` leaves the columns as they are.
        """
        self._guard("sheet")
        self._workbook._rebase()  # a line's pending change would replace, not join, a mark
        marks: list[tuple[bool, int, AbstractSet[int]]] = []
        for is_rows, wanted in ((True, summary_below), (False, summary_right)):
            if wanted is None:
                continue
            levels, collapsed, hidden, after, own = self._outline(is_rows)
            if wanted == after:
                continue
            for k in builtins_range(1, max(levels.values(), default=0) + 1):
                for start, end in _spans(sorted(n for n, v in levels.items() if v >= k)):
                    line = end + 1 if wanted else start - 1
                    detail = builtins_range(start, end + 1)
                    if line >= 1 and line not in collapsed and all(n in hidden for n in detail):
                        marks.append((is_rows, line, own))
        self._xlio().set_outline_properties(
            summary_below=summary_below, summary_right=summary_right
        )
        for is_rows, line, own in marks:
            self._change_lines(is_rows, line, line, own, collapsed=True)
        self._workbook._edited()

    def _outline(
        self, rows: bool
    ) -> tuple[dict[int, int], AbstractSet[int], AbstractSet[int], bool, AbstractSet[int]]:
        """Lines' outline levels, collapsed and hidden lines, and summaries' side.

        Also, for columns, the columns with a ``<col>`` of their own.
        """
        with self._workbook._unshared(self._workbook._pkg.workbook) as book:
            read = book.sheet(self._name)
            properties = read.properties
            if rows:
                lines = {r: (f.outline_level, f.collapsed, f.hidden) for r, f in read.rows.items()}
                after = properties.summary_below
                own: AbstractSet[int] = frozenset()
            else:
                lines = {
                    c: (span.outline_level, span.collapsed, span.hidden)
                    for span in read.columns
                    for c in builtins_range(span.min, min(span.max, MAX_COLUMN) + 1)
                }
                after = properties.summary_right
                own = set(lines)
        levels = {n: v[0] for n, v in lines.items() if v[0]}
        return (
            levels,
            {n for n, v in lines.items() if v[1]},
            {n for n, v in lines.items() if v[2]},
            after,
            own,
        )

    def _change_lines(
        self, rows: bool, first: int, last: int, own: AbstractSet[int], **change: Any
    ) -> None:
        sheet = self._xlio()
        layout = self._layout()
        if "outline_level" in change and layout.default_height is None:
            # the levels go into <sheetFormatPr>, which a sheet without one takes whole
            height = layout.fit_height([])
            sheet.set_sheet_format(xlio.edit.SheetFormat(default_row_height=height))
        if rows:
            sheet.set_rows(first, last, xlio.edit.RowChange(**change))
            return
        default = layout.file_width(layout.dialog_width_of(None))
        for lo, hi, has in _runs(first, last, dict.fromkeys(own)):
            sized = xlio.edit.ColumnChange(**change)
            if not has:  # a column without a <col> takes the sheet's default width
                sized = dataclasses.replace(sized, width=default, custom_width=False)
            sheet.set_columns(lo, hi, sized)

    def _group(self, rows: bool, span: tuple[int, int], delta: int) -> None:
        self._guard("sheet")
        self._workbook._rebase()  # a line's pending change would replace, not join, this one
        first, last = span
        levels, _, _, _, own = self._outline(rows)
        now = {n: levels.get(n, 0) for n in builtins_range(first, last + 1)}
        if delta > 0 and max(now.values()) >= 7:
            raise RefusedError(
                "outline.levels",
                "Excel groups at most eight levels: the lines are at the deepest already",
                sheet=self._name,
            )
        if delta < 0 and not any(now.values()):
            raise ValueError("none of the lines is grouped")
        new = {n: max(0, v + delta) for n, v in now.items()}
        start = first
        for n in builtins_range(first + 1, last + 2):
            if n > last or new[n] != new[start]:
                self._change_lines(rows, start, n - 1, own, outline_level=new[start])
                start = n
        self._workbook._edited()

    def _detail(self, rows: bool, span: tuple[int, int], *, show: bool) -> None:
        self._guard("sheet")
        self._workbook._rebase()  # a line's pending change would replace, not join, this one
        first, last = span
        levels, collapsed, hidden, after, own = self._outline(rows)
        level = max((levels.get(n, 0) for n in builtins_range(first, last + 1)), default=0)
        if level == 0:  # a summary line: the group beside it, as Hide or Show Detail takes it
            beside = first - 1 if after else last + 1
            level = levels.get(beside, 0)
            first = last = beside
        if level == 0:
            raise ValueError("the lines are in no group, nor summarize one")

        def extent(n: int, k: int) -> tuple[int, int]:
            s, e = n, n
            while levels.get(s - 1, 0) >= k:
                s -= 1
            while levels.get(e + 1, 0) >= k:
                e += 1
            return s, e

        def summary(s: int, e: int) -> int:
            return e + 1 if after else s - 1

        s, e = extent(first, level)
        if show:
            for n in builtins_range(s, e + 1):
                inner = any(
                    summary(*extent(n, k)) in collapsed
                    for k in builtins_range(level + 1, levels.get(n, 0) + 1)
                )
                if n in hidden and not inner:
                    self._change_lines(rows, n, n, own, hidden=False)
        else:
            self._change_lines(rows, s, e, own, hidden=True)
        line = summary(s, e)
        if 1 <= line <= (MAX_ROW if rows else MAX_COLUMN):
            self._change_lines(rows, line, line, own, collapsed=not show)
        self._workbook._edited()

    def freeze_panes(self, cell: str) -> None:
        """Freeze the rows above ``cell`` and the columns left of it, as View > Freeze Panes does.

        ``"B2"`` freezes row 1 and column A, ``"A2"`` row 1 (Freeze Top Row on a sheet scrolled
        to the top), ``"B1"`` column A (Freeze First Column). Route: Freeze Panes with ``cell``
        selected on the sheet scrolled to A1 (capture ``freeze_panes``, both platforms). Excel's
        command freezes what is visible above and left of the selection, so on a sheet scrolled
        down it freezes from the window's top row; the argument says which rows and columns,
        whatever the saved scroll position, and the view is scrolled to A1, as Excel's result
        from the top. A frozen or split pane the sheet has is replaced.

        Raises:
            ValueError: ``cell`` is A1, where Excel freezes the middle of its window (a size
                xlcraft has no window for), or not one cell.
        """
        row, column = cell_position(cell)
        if (row, column) == (1, 1):
            raise ValueError(
                "freezing at A1 freezes the middle of Excel's window: give the first cell "
                'below and right of the frozen part ("B2" freezes row 1 and column A)'
            )
        self._xlio().freeze(row - 1, column - 1)
        self._workbook._edited()

    def unfreeze_panes(self) -> None:
        """Remove the sheet's frozen or split panes, as View > Unfreeze Panes does."""
        self._xlio().unfreeze()
        self._workbook._edited()

    # AutoFilter -------------------------------------------------------------------------------

    def _filter_state(self) -> tuple[xlio.AutoFilter | None, tuple[xlio.Table, ...]]:
        _, data = self._workbook._engine_snapshot()
        with _reading.shared(data) as book:
            sheet = book.sheet(self._name)
            return sheet.autofilter, sheet.tables

    def add_autofilter(self, range: str) -> None:
        """Turn on the filter buttons over ``range``, its first row the header, as Data > Filter.

        Route: Data > Filter (Ctrl+Shift+L) with the list selected (capture
        ``autofilter_record``, the keys and the object model alike): the sheet's filter record
        and the hidden sheet-level name ``_xlnm._FilterDatabase`` for the range. A sheet has one
        filter, as in Excel.

        Raises:
            ValueError: The sheet has a filter already (``filter.exists``), or ``range`` is one
                row, or whole rows or columns (give the list's range).
            UnsupportedError: ``filter.table``: the range overlaps a table (a table's own filter
                is not written yet).
            RefusedError: ``protection.sheet``: the sheet is protected.
        """
        self._guard("sheet")
        r1, c1, r2, c2 = area(range)
        if r1 == r2 or (r1, r2) == (1, MAX_ROW) or (c1, c2) == (1, MAX_COLUMN):
            raise ValueError(f"give the list's range, its header row and the rows below: {range!r}")
        self._add_filter(r1, c1, r2, c2)

    def _add_filter(self, r1: int, c1: int, r2: int, c2: int) -> None:
        existing, tables = self._filter_state()
        if existing is not None:
            raise ValueError(
                f"filter.exists: the sheet {self._name!r} has a filter over {existing.ref}; "
                "Excel allows one a sheet: remove it first"
            )
        for table in tables:
            t1, u1, t2, u2 = area(table.ref)
            if t1 <= r2 and r1 <= t2 and u1 <= c2 and c1 <= u2:
                raise UnsupportedError(
                    "filter.table",
                    f"the range overlaps the table {table.name!r}, whose own filter is not "
                    "written yet",
                    sheet=self._name,
                    cells=(table.ref,),
                )
        self._xlio().set_autofilter(xlio.AutoFilter(address(r1, c1) + ":" + address(r2, c2)))
        self._workbook._edited()

    def filter_column(self, column: Line, criterion: filters.Criterion | None) -> None:
        """Filter the sheet's list by ``criterion`` on ``column``, hiding the rows not kept.

        ``column`` is the sheet's column (``"B"`` or ``2``) inside the filter's range;
        ``None`` clears that column's criterion. Every filtered column is evaluated again over
        all the list's rows, and a row is shown when each column keeps it, as Excel does; rows
        hidden by hand inside the list are shown or hidden like the others. The rows are
        hidden now and not refiltered after later edits, as in Excel. Which rows each kind of
        criterion keeps, and the record written, are Excel's (:mod:`xlcraft.filters`;
        captures ``autofilter_match`` and ``autofilter_record``, both platforms).

        Raises:
            ValueError: ``column`` is outside the filter's range, or the criterion is not one
                Excel takes (a count of 0, an unknown period).
            UnsupportedError: ``filter.no_filter``: the sheet has no filter
                (:meth:`add_autofilter`); ``filter.error_column``: :class:`filters.Top` on a
                column holding an error (Excel for Windows refuses it); ``filter.icon``: a
                filter by icon; ``filter.conditional_color``: a color filter over a conditional
                format xlcraft does not evaluate (a color scale); ``filter.dynamic``: a dynamic
                filter of a period xlcraft does not work out; ``filter.theme_color``: a color
                filter by a theme color the workbook's theme lacks.
            RefusedError: ``protection.use_autofilter``: a protected sheet that does not allow
                filtering.
        """
        self._guard("use_autofilter")
        existing, _ = self._filter_state()
        if existing is None or existing.ref is None:
            raise UnsupportedError(
                "filter.no_filter",
                f"the sheet {self._name!r} has no filter: add one first (add_autofilter)",
                sheet=self._name,
            )
        r1, c1, r2, c2 = area(existing.ref)
        number = column_number(column)
        if not c1 <= number <= c2:
            raise ValueError(f"column {column!r} is outside the filter's range {existing.ref}")
        column_id = number - c1
        others = [c for c in existing.columns if c.column_id != column_id]
        mine = next((c for c in existing.columns if c.column_id == column_id), None)
        hidden_button = mine.hidden_button if mine is not None else False
        show_button = mine.show_button if mine is not None else True
        buttons = hidden_button or not show_button
        ctx, made = self._filter_context()
        new: list[xlio.FilterColumn] = []
        if criterion is None:
            if buttons:
                new = [xlio.FilterColumn(column_id, hidden_button=hidden_button,
                                         show_button=show_button)]  # fmt: skip
        else:
            entries = self._filter_entries(r1 + 1, r2, number, _wants_color(criterion))
            fc, dxf = _filter.record(column_id, criterion, entries, ctx, self._filter_rgb)
            if dxf is not None and isinstance(criterion, (filters.CellColor, filters.FontColor)):
                dxf_id = self._add_dxf(dxf)
                made[dxf_id] = self._filter_rgb(criterion.color) if criterion.color else None
                cell = isinstance(criterion, filters.CellColor)
                fc = dataclasses.replace(fc, color=xlio.ColorFilter(dxf_id, cell_color=cell))
            new = [dataclasses.replace(fc, hidden_button=hidden_button, show_button=show_button)]
        columns = sorted([*others, *new], key=lambda c: c.column_id)
        self._refilter(r1, r2, c1, columns, ctx)
        self._xlio().set_autofilter(
            xlio.AutoFilter(existing.ref, tuple(columns), existing.sort_state)
        )
        self._workbook._edited()

    def clear_filters(self) -> None:
        """Clear every column's criterion and show the list's rows, as Data > Clear does.

        The filter's buttons stay. Rows hidden inside the list are shown, those hidden by hand
        too.

        Raises:
            UnsupportedError: ``filter.no_filter``: the sheet has no filter.
            RefusedError: ``protection.use_autofilter``: a protected sheet that does not allow
                filtering.
        """
        self._guard("use_autofilter")
        existing, _ = self._filter_state()
        if existing is None or existing.ref is None:
            raise UnsupportedError(
                "filter.no_filter", f"the sheet {self._name!r} has no filter", sheet=self._name
            )
        buttons = tuple(
            xlio.FilterColumn(c.column_id, hidden_button=c.hidden_button, show_button=c.show_button)
            for c in existing.columns
            if c.hidden_button or not c.show_button
        )
        r1, _, r2, _ = area(existing.ref)
        self._show_rows(r1 + 1, r2)
        self._xlio().set_autofilter(xlio.AutoFilter(existing.ref, buttons, existing.sort_state))
        self._workbook._edited()

    def remove_autofilter(self) -> None:
        """Turn the filter off, as Data > Filter toggled again.

        Its buttons and criteria go, and the list's rows are shown (capture
        ``autofilter_record``, cases ``keys_off`` and ``om_remove``). Nothing happens on a
        sheet without a filter.

        Raises:
            RefusedError: ``protection.sheet``: the sheet is protected.
        """
        self._guard("sheet")
        existing, _ = self._filter_state()
        if existing is None:
            return
        if existing.ref is not None:
            r1, _, r2, _ = area(existing.ref)
            self._show_rows(r1 + 1, r2)
        self._xlio().set_autofilter(None)
        self._workbook._edited()

    def _show_rows(self, first: int, last: int) -> None:
        _, data = self._workbook._engine_snapshot()
        with _reading.shared(data) as book:
            rows = book.sheet(self._name).rows
            hidden = [r for r, f in rows.items() if f.hidden and first <= r <= last]
        for start, end in _row_runs(hidden):
            self._xlio().set_rows(start, end, xlio.edit.RowChange(hidden=False))

    def _add_dxf(self, dxf: xlio.DifferentialFormat) -> int:
        return self._workbook._pkg.styles.add_differential(dxf)

    def _filter_context(self) -> tuple[_filter.Context, dict[int, str | None]]:
        """The context criteria are evaluated in, and the dxfs made in this call."""
        _, data = self._workbook._engine_snapshot()
        with _reading.shared(data) as book:
            dxfs = book.styles.differential_formats
            theme = book.theme.colors if book.theme is not None else None
            palette = book.styles.indexed_colors
        made: dict[int, str | None] = {}

        def dxf_color(index: int, cell: bool) -> str | None:
            if index in made:
                return made[index]
            dxf = dxfs[index] if index < len(dxfs) else None
            fill = dxf.fill if dxf is not None else None
            if not isinstance(fill, xlio.PatternFill) or fill.pattern == "none":
                return None  # No Fill, Automatic (captures autofilter_match, autofilter_more)
            # Excel reads a font color's foreground, and a cell color's background where it
            # differs from the foreground, a white one then being No Fill (cases g_font_red,
            # g_cell_red_excel, k_white_both, k_red_fg_only); a theme or indexed color there
            # matches no cell (kt_*_dxf_*), and an automatic foreground is Automatic (o_autofont)
            fore, back = fill.foreground, fill.background
            color = fore if not cell or back is None else back
            if color is not None and color.auto:
                return None
            if color is not None and (color.theme is not None or color.indexed is not None):
                return _filter.NOTHING
            rgb = _filter.rgb_of(color, theme, palette, font=False)
            different = cell and fore is not None and back is not None and fore.rgb != back.rgb
            return None if different and rgb == _filter.WHITE else rgb

        ctx = _filter.Context(
            self._workbook._viewer,
            self._workbook.date1904,
            self._workbook._clock(),
            dxf_color,
        )  # fmt: skip
        return ctx, made

    def _filter_rgb(self, color: Color) -> str:
        """A criterion's color as ``RRGGBB``, a theme color through the workbook's theme."""
        if isinstance(color, ThemeColor):
            _, data = self._workbook._engine_snapshot()
            with _reading.shared(data) as book:
                theme = book.theme.colors if book.theme is not None else None
            rgb = _filter.rgb_of(color, theme, None, font=False)
            return rgb or "000000"
        text = color.lstrip("#").upper()
        if not re.fullmatch(r"[0-9A-F]{6}", text):
            raise ValueError(f"not a color: {color!r} (write '#RRGGBB')")
        return text

    def _refilter(
        self, r1: int, r2: int, c1: int, columns: Sequence[xlio.FilterColumn],
        ctx: _filter.Context,
    ) -> None:  # fmt: skip
        """Hide the list's rows that some column does not keep, and show the others."""
        shown = [True] * (r2 - r1)
        for fc in columns:
            entries = self._filter_entries(r1 + 1, r2, c1 + fc.column_id, fc.color is not None)
            for i, keep in enumerate(_filter.keeps(fc, entries, ctx)):
                shown[i] = shown[i] and keep
        _, data = self._workbook._engine_snapshot()
        with _reading.shared(data) as book:
            rows = book.sheet(self._name).rows
            now = {r for r, f in rows.items() if f.hidden and r1 < r <= r2}
        hide = [r1 + 1 + i for i, s in enumerate(shown) if not s and r1 + 1 + i not in now]
        show = [r1 + 1 + i for i, s in enumerate(shown) if s and r1 + 1 + i in now]
        for rows_, hidden in ((hide, True), (show, False)):
            for start, end in _row_runs(rows_):
                self._xlio().set_rows(start, end, xlio.edit.RowChange(hidden=hidden))

    def _filter_entries(
        self, first: int, last: int, column: int, colors: bool
    ) -> list[_filter.Entry]:
        """The cells of ``column`` from row ``first`` to ``last``, as a filter reads them."""
        ref = address(first, column) + ":" + address(last, column)
        engine, data = self._workbook._engine_snapshot()
        values = [row[0] for row in engine.values(self._ref(ref))]
        formats, normal = self._formats(data, ref)
        date1904 = self._workbook.date1904
        viewer = self._workbook._viewer
        with _reading.shared(data) as book:
            sheet = book.sheet(self._name)
            covered = set()
            for merge in sheet.merges:
                m1, n1, m2, n2 = area(merge)
                if n1 <= column <= n2:
                    covered |= {(r, c) for r in builtins_range(m1, m2 + 1)
                                for c in builtins_range(n1, n2 + 1)} - {(m1, n1)}  # fmt: skip
            theme = book.theme.colors if book.theme is not None else None
            palette = book.styles.indexed_colors
            shown = self._cf_colors(sheet, first, last, column) if colors else {}
        out = []
        for i, value in enumerate(values):
            row = first + i
            if (row, column) in covered:
                out.append(_filter.Entry(None, ""))
                continue
            fmt = formats.get((row, column)) or formats[None]
            code = fmt.number_format or viewer.builtin_format(fmt.number_format_id)
            text = _text(value, code, date1904, viewer).strip(" ")
            number = isinstance(value, float) and not isinstance(value, bool)
            date = number and xlformat.NumberFormat.parse(code).is_date
            fill = font = None
            if colors:
                fill, font = shown.get(row, (_NO_CF, _NO_CF))
                if fill is _NO_CF:
                    pattern = fmt.fill
                    fill = (
                        _filter.rgb_of(pattern.foreground, theme, palette, font=False)
                        if isinstance(pattern, xlio.PatternFill)
                        and pattern.pattern not in (None, "none")
                        else None
                    )
                if font is _NO_CF:
                    face = fmt.font or normal
                    font = _filter.rgb_of(face.color if face else None, theme, palette,
                                          font=True)  # fmt: skip
            out.append(_filter.Entry(value, text, bool(date), fill, font))
        return out

    def _cf_colors(
        self, sheet: xlio.Sheet, first: int, last: int, column: int
    ) -> dict[int, tuple[Any, Any]]:
        """The fill and font colors conditional formats show in the column, by row."""
        found: dict[int, list[Any]] = {}
        theme = None
        rules = []
        for cf in sheet.conditional_formats:
            boxes = [area(part) for part in cf.sqref.split()]
            rows = [
                r
                for r in builtins_range(first, last + 1)
                if any(b[0] <= r <= b[2] and b[1] <= column <= b[3] for b in boxes)
            ]
            if rows:
                rules += [(rule.priority or 0, cf, rule, rows) for rule in cf.rules]
        if not rules:
            return {}
        engine, _ = self._workbook._engine_snapshot()

        def resolver(ref: xlrecalc.Reference) -> Any:
            text = ref.a1 if ref.sheet is not None else self._ref(ref.a1)
            if ref.is_cell:
                return engine.value(text)
            return tuple(tuple(row) for row in engine.values(text))

        stopped: set[int] = set()
        for _, cf, rule, rows in sorted(rules, key=lambda t: t[0]):
            dxf = rule.dxf
            if rule.type in ("colorScale",):
                raise UnsupportedError(
                    "filter.conditional_color",
                    "a color filter over a color scale's colors",
                    sheet=self._name,
                    cells=(cf.sqref,),
                )
            if dxf is None or rule.type in ("dataBar", "iconSet"):
                continue
            try:
                formula = xlrecalc.ConditionalFormula.from_rule(
                    rule.type or "", rule.formulas, sqref=cf.sqref, text=rule.text,
                    operator=rule.operator, time_period=rule.time_period, sheet=self._name,
                    **self._workbook._viewer.options,
                )  # fmt: skip
                cells = [address(r, column) for r in rows]
                applies = formula.applies_many(
                    cells, resolver=resolver, date1904=self._workbook.date1904,
                    now=self._workbook._clock(),
                )  # fmt: skip
            except (ValueError, xlrecalc.UnsupportedError, xlrecalc.FormulaError) as exc:
                raise UnsupportedError(
                    "filter.conditional_color",
                    f"a color filter over a conditional format xlcraft does not evaluate: {exc}",
                    sheet=self._name,
                    cells=(cf.sqref,),
                ) from exc
            fill = dxf.fill if isinstance(dxf.fill, xlio.PatternFill) else None
            color = dxf.font.color if dxf.font is not None else None
            for r, hit in zip(rows, applies, strict=True):
                if not hit or r in stopped:
                    continue
                slot = found.setdefault(r, [_NO_CF, _NO_CF])
                if fill is not None and slot[0] is _NO_CF:
                    # a rule's solid fill shows its background (xlio's capture cf_ui)
                    shade = fill.background or fill.foreground
                    slot[0] = _filter.rgb_of(shade, theme, None, font=False)
                if color is not None and slot[1] is _NO_CF:
                    slot[1] = _filter.rgb_of(color, theme, None, font=True)
                if rule.stop_if_true:
                    stopped.add(r)
        return {r: (v[0], v[1]) for r, v in found.items()}

    # Pivot tables ------------------------------------------------------------------------------

    def _pivot_plans(
        self, only: str | None = None, change: _PivotChange | None = None
    ) -> list[tuple[Sheet, _pivots.Refresh]]:
        """The refreshes of this sheet's pivot tables, each checked.

        With ``only``, that of the table named and of every other table on its cache, which Excel
        refreshes with it. ``change``: an edit of the table named, which it gives as edited from
        the table and its cache's records: its plan first, then those of the tables a slicer
        connects it with, over those records.
        """
        state = self._workbook._pivot_state()
        if only is None:
            return state.plans([(n, t) for n, t in state.tables if n == self._name])
        named = state.table(self._name, only)
        if change is None:
            return state.plans(
                [(n, t) for n, t in state.tables if t.cache.part == named.cache.part]
            )
        records = state.records(named)
        beside = state.beside([(self._name, named)])
        return state.plans([(self._name, change(named, records)), *beside], records=records)

    def _pivot_source(
        self, ref: str, engine: Any, data: bytes
    ) -> tuple[list[list[Any]], dict[tuple[int, int], tuple[str, int]]]:
        """A pivot's source range on this sheet: its values, and each cell's number format.

        The headers are the texts they show.
        """
        values = engine.values(self._ref(ref))
        formats, _ = self._formats(data, ref)
        r1, c1, _, _ = area(ref)
        viewer = self._workbook._viewer
        codes = {}
        for r in builtins_range(len(values)):
            for c in builtins_range(len(values[0]) if values else 0):
                fmt = formats.get((r1 + r, c1 + c)) or formats[None]
                code = fmt.number_format or viewer.builtin_format(fmt.number_format_id)
                codes[r, c] = (code, fmt.number_format_id)
        found = [list(row) for row in values]
        # a field is named by the text its header shows, a number's, a date's or an error's too
        # (capture pivot_headers, both platforms)
        for c, header in enumerate(found[0] if found else ()):
            if header is not None and not isinstance(header, str):
                found[0][c] = xlformat.format_cell(
                    _measured(header), codes[0, c][0], date1904=self._workbook.date1904,
                    **viewer.options,
                ).text  # fmt: skip
        return found, codes

    def add_pivot_table(
        self,
        source: str,
        cell: str,
        *,
        rows: Sequence[str | PivotField] = (),
        columns: Sequence[str | PivotField] = (),
        values: Sequence[tuple[str, str] | PivotValue],
        pages: Sequence[str | PivotField] = (),
        form: Literal["compact", "outline", "tabular"] = "compact",
        subtotals_at: Literal["top", "bottom"] = "top",
        values_axis: Literal["columns", "rows"] = "columns",
        values_position: int | None = None,
        grand_totals_for_rows: bool = True,
        grand_totals_for_columns: bool = True,
        empty_text: str | None = None,
        show_empty: bool = True,
        error_text: str | None = None,
        merge_labels: bool = False,
        style: str | None = None,
        calculated_fields: Mapping[str, str] | None = None,
        calculated_items: Sequence[CalculatedItem] = (),
        allow_multiple_filters: bool = False,
        show_values_row: bool = False,
        share_cache: bool = True,
        row_headers: bool = True,
        column_headers: bool = True,
        banded_rows: bool = False,
        banded_columns: bool = False,
        autofit_columns: bool = True,
        preserve_formatting: bool = True,
        compact_indent: int = 1,
        pages_order: Literal["down_then_over", "over_then_down"] = "down_then_over",
        pages_per_line: int = 0,
        sort_using_custom_lists: bool = True,
        show_field_headers: bool = True,
        show_expand_buttons: bool = True,
        show_tooltips: bool = True,
        classic_layout: bool = False,
        sort_field_list: bool = False,
        print_expand_buttons: bool = False,
        print_titles: bool = False,
        repeat_labels_on_pages: bool = True,
        enable_show_details: bool = True,
        alt_title: str | None = None,
        alt_text: str | None = None,
        row_header_caption: str | None = None,
        grand_total_caption: str | None = None,
        column_header_caption: str | None = None,
        auto_refresh: bool | None = None,
        refresh_on_open: bool | None = None,
        save_source_data: bool | None = None,
        missing_items_limit: int | None = None,
        name: str | None = None,
    ) -> str:
        """Make a pivot table of a range at ``cell`` on this sheet, as Insert > PivotTable does.

        As the dialog makes it with the fields placed and set (the object model's
        ``PivotCaches.Create``, ``CreatePivotTable`` and the fields' and table's settings; xlio's
        captures ``pivot_create``, ``pivot_build`` and ``pivot_build_options``): its own cache,
        items in the order Excel builds them (on the workbook's platform), values computed by
        ``xlrecalc.pivot``, value fields named as Excel names them (``Sum of Amount``), and its
        columns fitted to the table's own cells (xlio's capture ``pivot_widths``), unless a
        value sits below the table, which turns fitting off.

        Dates are not grouped by themselves, as the object model leaves them. When a person adds a
        date field, Excel for Windows groups it, into years, quarters and months for example,
        unless an option of that person's Excel is off (xlio's capture ``pivot_autogroup``). Here
        ``rows=["Date"]`` gives the dates; ``PivotField("Date", group=PivotGroup(("months",
        "years")))`` groups them.

        Excel keeps one copy of the source data (a cache) for all the pivot tables built over the
        same range, and a grouping belongs to that copy: in Excel, if one table groups Amount into
        ranges, a second table built over the same data shows ranges too. Here a new table shows
        what this call asks for, whatever other tables have: it shares the copy only where the
        groupings agree and the copy holds the source as it is now, and otherwise gets its own.
        **This differs from Excel** (capture ``pivot_share_cache``, both platforms). Tables that
        share a copy are grouped, ungrouped and refreshed together from then on, and a slicer can
        connect only tables that share one. ``share_cache=False`` always makes a separate copy.

        The grand totals' names follow Excel's UI and object model (capture
        ``pivot_grand_totals``, both platforms). The file format, and libraries that follow it,
        name the two the other way round: ``rowGrandTotals`` is the row at the bottom. The four
        choices of PivotTable Design > Grand Totals:

        ========================  =========================  ============================
        Grand Totals              ``grand_totals_for_rows``  ``grand_totals_for_columns``
        ========================  =========================  ============================
        Off for Rows and Columns  ``False``                  ``False``
        On for Rows and Columns   ``True``                   ``True``
        On for Rows Only          ``True``                   ``False``
        On for Columns Only       ``False``                  ``True``
        ========================  =========================  ============================

        Args:
            source: The range with its header row, sheet-qualified (``"Data!A1:D9"``), or the name
                of a table or of a defined name of one range (``"Sales"``), which the pivot table
                then follows as it grows (xlio's capture ``pivot_source``, both platforms; a
                table's totals row is left out). The header texts are the fields' names, a repeated
                one numbered as Excel numbers it (``Units``, ``Units2``). Whole columns
                (``"Data!A:D"``), or a range ending below its data, take in the rows added later,
                at the next refresh; of the empty rows, one is kept, as Excel keeps one, and shows
                as ``(blank)``; of a table's, every one (capture ``pivot_whole_columns``, both
                platforms).
            cell: The table's top-left cell on this sheet (``"A3"``), below its report filters.
            rows: The row fields, outermost first: a name, or a :class:`PivotField` with its
                settings.
            columns: The column fields, outermost first, likewise.
            values: The value fields: ``(field, function)`` or a :class:`PivotValue`.
            pages: The report filters (the Filters area), top first, likewise.
            form: The Report Layout, and each field's where it gives none.
            subtotals_at: Where each field's subtotals go where it gives no place.
            values_axis: Where Σ Values goes with two value fields or more.
            values_position: Its place among that axis's fields; ``None`` for last.
            grand_totals_for_rows: The Grand Total column at the right, which totals each row
                (Excel's "Show grand totals for rows", ``PivotTable.RowGrand``; the file's
                ``colGrandTotals``), where there are column fields.
            grand_totals_for_columns: The Grand Total row at the bottom, which totals each
                column ("Show grand totals for columns", ``PivotTable.ColumnGrand``; the file's
                ``rowGrandTotals``).
            empty_text: The text shown in empty cells; ``None`` for none.
            show_empty: "For empty cells show" on.
            error_text: The text shown for error values; ``None`` shows the errors.
            merge_labels: Merge and center cells with labels. With
                ``show_field_headers=False`` and two values or more, Excel's merges cover captions
                (:doc:`/oddities`).
            style: The PivotTable style; ``None`` for the workbook's default.
            calculated_fields: Calculated fields, each a formula by its name
                (``{"Price": "Amount/Units"}``), to name among ``values``.
            calculated_items: Calculated items (:class:`CalculatedItem`) of the row and column
                fields, whatever their fields in the solve order: where two meet, the later one's
                formula gives the cell (:meth:`set_solve_order`). Each comes after its field's
                items, or where its name sorts in a sorted field, as the dialog adds it to a table
                just built (xlrecalc's capture ``pivot_citem_build``, both platforms).
            allow_multiple_filters: "Allow multiple filters per field" (the PivotTable Options
                dialog). It changes only what Excel's menus do later (capture
                ``pivot_two_filters``, Windows): off, a second filter set there on a field
                replaces its first; on, a value filter stays beside a label or date filter. The
                filters given here do not depend on it.
            show_values_row: "Show the Values row" (PivotTable Options > Display): with two value
                fields or more alone on the columns, a row above their names.
            share_cache: Use the copy of the source data (the pivot cache) another pivot table over
                the same source has, where it holds what this call asks for: every field used
                grouped the same (none asked: none there), the same calculated items, the
                calculated fields given here, no setting of the copy given here that it has
                otherwise, and the source's values as they are now. A copy made or refreshed
                in this session is taken as current where only ``NOW``, ``TODAY`` or ``RAND`` gave
                another value since; after the source changed, :meth:`Workbook.refresh_pivots` first
                brings the copy up to date, so that it can be shared. Otherwise, and with ``False``,
                the table gets a copy of its own.
            row_headers: Row Headers, of the PivotTable Style Options, as the next three.
            column_headers: Column Headers.
            banded_rows: Banded Rows.
            banded_columns: Banded Columns.
            autofit_columns: "Autofit column widths on update".
            preserve_formatting: "Preserve cell formatting on update"; off, a refresh drops the
                formats given to the table's cells.
            compact_indent: "When in compact form indent row labels", in characters, 0 to 127.
            pages_order: How the report filters are laid out: ``"down_then_over"`` or
                ``"over_then_down"``, as :meth:`set_page_setup` says it of pages.
            pages_per_line: "Report filter fields per column", per row where they go over first;
                0 for all of them in one.
            sort_using_custom_lists: "Use Custom Lists when sorting": days and months in their own
                order, not the alphabet's.
            show_field_headers: "Display field captions and filter drop downs". Off with
                ``merge_labels`` and two values or more, Excel's merges cover captions.
            show_expand_buttons: "Show expand/collapse buttons".
            show_tooltips: "Show contextual tooltips".
            classic_layout: "Classic PivotTable layout (enables dragging of fields in the grid)":
                every field in tabular form, as Excel lays them out with it.
            sort_field_list: The PivotTable Fields pane lists the fields from A to Z, not in the
                source's order.
            print_expand_buttons: "Print expand/collapse buttons when displayed on PivotTable".
            print_titles: "Set print titles": the table's labels are the sheet's print titles.
            repeat_labels_on_pages: "Repeat row labels on each printed page".
            enable_show_details: "Enable show details"; off, :meth:`show_details` is refused, as
                Excel refuses it.
            alt_title: The alternative text's title; ``None`` for none.
            alt_text: Its description; ``None`` for none.
            row_header_caption: The text of the row labels' header in the compact form,
                ``None`` for Excel's own (``Row Labels``): as typing over the cell gives it
                (capture ``overwrites``, both platforms).
            grand_total_caption: The text of the Grand Total row and column, ``None`` for Excel's
                own (``Grand Total``); likewise.
            column_header_caption: The text of the column labels' header in the compact form,
                ``None`` for Excel's own (``Column Labels``); likewise (capture ``overwrites_6``).
            auto_refresh: Excel's Auto Refresh: Excel for Windows refreshes the table when a person
                edits its source there. ``None``: as the shared copy has it, on for a new one, as
                Insert > PivotTable makes it. The setting belongs to the copy of the source data, so
                to every table that shares it. **It does not refresh a table when the file is
                opened**: after a script changes the source and saves, the table shows the old
                values in Excel until someone there edits a cell of the source (Excel for Windows)
                or refreshes it; Excel for Mac keeps the setting and never acts on it (capture
                ``pivot_auto_refresh``, both platforms). Refresh before the save
                (:meth:`Workbook.refresh_pivots`).
            refresh_on_open: "Refresh data when opening the file". This one and the next two belong
                to the copy of the source data too, so to every table that shares it; ``None``: as
                the shared copy has it, or off for a new one.
            save_source_data: "Save source data with file", on for a new copy. Off, the file is
                smaller and the table still shows its values, but nothing can edit it, here or in
                Excel, before a refresh: turn it off last.
            missing_items_limit: "Number of items to retain per field", those gone from the source
                that a field's lists still offer: 0 for None, 1,048,576 for Max; ``None`` for
                Automatic.
            name: The table's name; ``None`` for the first ``PivotTableN`` the workbook does
                not hold.

        Returns:
            The table's name, as :meth:`refresh_pivot` takes it.

        Raises:
            KeyError: No sheet of the source's name.
            ValueError: A source that is neither a range with its sheet nor such a name, or is
                without records or with a column without a header, a field its header
                lacks, a function or a form xlrecalc does not name, a report filter's items on
                another field, a setting of an item the field has not, an order by hand beside a
                sort, a group's bound or a filter's date with a time zone, or a name this sheet's
                pivot tables hold.
            RefusedError: ``pivot.destination``: the table would cover a value, a table,
                another pivot table or merged cells (capture ``pivot_destination``: Excel
                refuses over a pivot table and builds none over the others; where a person
                would be asked whether to replace the cells, xlcraft refuses rather than
                change them unasked); ``pivot.number_format``: a number format on a field
                holding text (capture ``pivot_field_formats``: Excel refuses it);
                ``pivot.filter``: a filter Excel refuses (:meth:`change_pivot_field`);
                ``protection.sheet``.
            UnsupportedError: ``pivot.size``: more than 5,000,000 value cells, the empty ones
                counted; ``pivot.grouped``: a grouping not written yet (values other than
                the dates or numbers it takes, a grouped field given a
                number format, a field it adds whose name the source holds);
                ``pivot.function``: a value xlrecalc does not compute;
                ``pivot.filter``: as :meth:`change_pivot_field`; ``pivot.calculated``: calculated
                items beside what :meth:`set_calculated_item` refuses. Nothing is changed.
        """
        self._guard("sheet")
        if classic_layout:
            form = "tabular"
        chosen = _pivot_change.table_options({
            "autofit_columns": autofit_columns, "preserve_formatting": preserve_formatting,
            "compact_indent": compact_indent, "pages_order": pages_order,
            "pages_per_line": pages_per_line, "sort_using_custom_lists": sort_using_custom_lists,
            "show_field_headers": show_field_headers, "show_expand_buttons": show_expand_buttons,
            "show_tooltips": show_tooltips, "classic_layout": classic_layout,
            "sort_field_list": sort_field_list, "print_expand_buttons": print_expand_buttons,
            "print_titles": print_titles, "repeat_labels_on_pages": repeat_labels_on_pages,
            "enable_show_details": enable_show_details, "alt_title": alt_title,
            "alt_text": alt_text,
        })  # fmt: skip
        captions = {
            k: v for k, v in (("row_header_caption", row_header_caption),
                              ("grand_total_caption", grand_total_caption),
                              ("column_header_caption", column_header_caption)) if v is not None
        }  # fmt: skip
        _pivot_change.check_captions(captions)
        specs = {
            where: [f if isinstance(f, PivotField) else PivotField(str(f)) for f in given]
            for where, given in (("rows", rows), ("columns", columns), ("pages", pages))
        }
        wanted = [
            v if isinstance(v, PivotValue)
            else PivotValue(v[0], cast("pivot.SummaryFunction", v[1]))  # checked by the engine
            for v in values
        ]  # fmt: skip
        for spec in (*specs["rows"], *specs["columns"]):
            if spec.page_items is not None:
                raise ValueError(f"report filter items on {spec.name!r}, not a report filter")
        for spec in specs["pages"]:
            if spec.filters:
                raise ValueError(f"filters on {spec.name!r}, a report filter")
        for spec in (f for given in specs.values() for f in given):
            if spec.item_order and spec.sort is not None:
                raise ValueError(f"{spec.name!r} given both a sort and an order by hand")
        source_sheet, ref = split_sheet(source)
        self._workbook._rebase()  # pending cells, names and merges in, where xlio looks for them
        engine, data = self._workbook._engine_snapshot()
        with _reading.shared(data) as book:
            if source_sheet is None:
                found = _pivots.named_source(source, book)
                if found is None:
                    raise ValueError(
                        f"the source {source!r} is no range with its sheet, nor a table with "
                        "headers or a defined name of one range"
                    )
                whole, qualified = found, source
            else:
                r1, c1, r2, c2 = area(ref)  # whole columns too, as Excel writes them
                whole = self._workbook[source_sheet].name, f"{address(r1, c1)}:{address(r2, c2)}"
                qualified = f"'{whole[0].replace(chr(39), chr(39) * 2)}'!{whole[1]}"
            source_sheet, ref = self._workbook._read_box(
                whole, book, source if source == qualified else None
            )
        held = self._workbook[source_sheet]
        table, codes = held._pivot_source(ref, engine, data)
        if len(table) < 2:
            raise ValueError(f"the source has no records under its header: {source!r}")
        box = (held._name, ref)
        read = _pivot_stale.sources(self._workbook, data, [box])[box]
        header = _pivots.field_names(table[0])
        specs, groups = _pivots.grouped_fields(specs, header)
        added = [n for n in groups if n not in header]  # fields grouping adds to the cache
        known = {*header, *added, *(calculated_fields or {})}
        placed = [spec for found in specs.values() for spec in found]
        for field_name in (
            *(f.name for f in placed), *(v.field for v in wanted),
            *(v.base_field for v in wanted if v.base_field is not None),
        ):  # fmt: skip
            if field_name not in known:
                raise ValueError(f"the source's header has no field {field_name!r}")
        for spec in placed:
            if spec.name not in header:
                continue
            column = header.index(spec.name)
            if spec.number_format is not None and any(
                isinstance(r[column], str) for r in table[1:]
            ):
                raise RefusedError(
                    "pivot.number_format", f"Excel gives no number format to {spec.name!r}, a "
                    "field holding text", sheet=self._name,
                )  # fmt: skip
        for item in calculated_items:
            if item.field not in {f.name for f in (*specs["rows"], *specs["columns"])}:
                raise ValueError(f"a calculated item of {item.field!r}, no row or column field")
        if calculated_fields:
            _pivots.check_formulas(header, calculated_fields, viewer=self._workbook._viewer)
        filters: dict[str, list[PivotFilter]] = {}
        for spec in placed:
            of = groups.get(spec.name)
            homes = _pivots.filter_homes(
                spec.name, spec.filters, None if of is None else (of.base, of.by)
            )
            for field_name, given in homes.items():
                if given:
                    at = header.index(field_name) if field_name in header else None
                    items = None if at is None else [
                        _pivots._value(row[at], codes.get((r, at), ("General", 0))[0],
                                       self._workbook.date1904)
                        for r, row in enumerate(table[1:], start=1)
                    ]  # fmt: skip
                    filters.setdefault(field_name, []).extend(_pivots.read_filters(
                        given, items, date1904=self._workbook.date1904, now=self._workbook._now,
                        viewer=self._workbook._viewer,
                    ))  # fmt: skip
        value_names = _pivots.value_names(wanted)
        build = functools.partial(
            _pivots.build, codes=codes,
            rows=[f.name for f in specs["rows"]], columns=[f.name for f in specs["columns"]],
            pages=[f.name for f in specs["pages"]],
            values=wanted,
            fields={
                f.name: _pivots.field_spec(
                    f, form, subtotals_at, wanted, self._workbook._viewer
                )
                for f in placed
            },
            placed=placed,
            grand_totals_for_rows=grand_totals_for_rows,
            grand_totals_for_columns=grand_totals_for_columns,
            place={"values_axis": values_axis, "values_position": values_position},
            calculated_fields=calculated_fields, calculated_items=calculated_items, groups=groups,
            filters=filters, value_names=value_names,
            date1904=self._workbook.date1904, author=self._workbook._author,
            now=self._workbook._now, viewer=self._workbook._viewer,
            quirks=self._workbook._quirks, sort_using_custom_lists=sort_using_custom_lists,
        )  # fmt: skip
        refresh = build(table)
        options = {
            k: v for k, v in (
                ("refresh_on_open", refresh_on_open), ("save_source_data", save_source_data),
                ("missing_items_limit", missing_items_limit),
            ) if v is not None
        }  # fmt: skip
        if missing_items_limit is not None and not 0 <= missing_items_limit <= MAX_ROW:
            raise ValueError(f"missing_items_limit={missing_items_limit}: from 0 to {MAX_ROW:,}")
        joined = None
        if share_cache:
            joined = self._joinable(
                source if source == qualified else None, whole, box, header,
                {n for n in (*(f.name for f in placed), *(v.field for v in wanted),
                             *(v.base_field for v in wanted if v.base_field is not None),
                             *(g.base for g in groups.values())) if n in header},
                {g.base: g.spec for g in groups.values()}, calculated_fields or {},
                refresh,
                {"auto_refresh": auto_refresh,
                 **{_pivot_change.CACHE_OPTIONS[k]: v for k, v in options.items()}},
                engine, data,
            )  # fmt: skip
        styles = self._workbook._pkg.styles
        names = [*header, *added, *(calculated_fields or {})]
        row, column = cell_position(cell)
        if style is None:
            with _reading.shared(data) as book:
                style = book.styles.table_styles.default_pivot_style or "PivotStyleLight16"

        def add(
            refresh: xlio.edit.PivotRefresh, names: Sequence[str],
            formulas: Mapping[str, str] | None, shared: tuple[str, str] | None,
        ) -> str:  # fmt: skip
            return self._xlio().add_pivot_table(
                qualified, refresh, row=row, column=column,
                rows=[f.name for f in specs["rows"]], columns=[f.name for f in specs["columns"]],
                pages=[f.name for f in specs["pages"]],
                values=[_pivots.data_field(v, names, refresh, styles) for v in wanted],
                fields={f.name: _pivots.xlio_field(f, form, subtotals_at, wanted, styles,
                                                   names, refresh)
                        for f in placed},
                form=form, values_axis=values_axis, values_position=values_position,
                row_grand_totals=grand_totals_for_columns,  # xlio's names are the file's
                column_grand_totals=grand_totals_for_rows,
                empty_text=empty_text, show_empty=show_empty, error_text=error_text,
                merge_labels=merge_labels, show_values_row=show_values_row,
                style=xlio.PivotStyleInfo(
                    style or None, row_headers, column_headers, banded_rows, banded_columns, True
                ),
                **chosen,
                calculated_fields=formulas, name=name,
                filters=[_pivots.xlio_filter(f, names.index(n), value_names)
                         for n, given in filters.items() for f in given],
                multiple_field_filters=allow_multiple_filters,
                auto_refresh=auto_refresh, refresh_on_load=refresh_on_open,
                save_data=save_source_data, missing_items_limit=missing_items_limit,
                share_cache_with=shared,
            )  # fmt: skip

        made = None
        if joined is not None:
            key, shared, records = joined
            cache = shared.cache
            over = _pivots.joined(
                build([header, *records]), shared, self._workbook.date1904,
                self._workbook._viewer,
            )  # fmt: skip
            formulas = {f.name: f.formula for f in cache.fields if f.formula is not None}
            # a copy xlio joins no table to (one that lists items gone, say): its own then
            with contextlib.suppress(ValueError):
                made = add(over, [f.name for f in cache.fields], formulas, key)
        try:
            if made is None:
                made = add(refresh, names, calculated_fields, None)
        except ValueError as e:
            if str(e).startswith("a pivot table at "):
                raise RefusedError(
                    "pivot.destination", f"Excel makes no such table here: {e}",
                    sheet=self._name, cells=(cell,),
                ) from e  # fmt: skip
            if _pivots.TOO_MANY.match(str(e)):
                raise UnsupportedError(
                    "pivot.size", f"{e}: put fewer fields, or fewer items, on its rows and columns",
                    sheet=self._name,
                ) from e  # fmt: skip
            raise
        self._workbook._sources_read[self, made.casefold()] = read
        self._workbook._edited()
        if captions:  # xlio makes a table with Excel's own; a change gives the others
            self._changed_pivot(made, lambda _: captions)
        self._fit_new_pivot(made)
        return made

    def _joinable(
        self, source: str | None, whole: tuple[str, str], box: tuple[str, str],
        header: Sequence[str],
        used: Collection[str], groups: Mapping[str, PivotGroup], formulas: Mapping[str, str],
        refresh: xlio.edit.PivotRefresh, options: Mapping[str, Any], engine: Any, data: bytes,
    ) -> tuple[tuple[str, str], xlio.PivotTable, list[list[Any]]] | None:  # fmt: skip
        """The table whose pivot cache a new one shares, and the cache's records.

        ``source``: the name it is asked over, or ``None`` for the range ``whole``; ``box``: the
        rows of it a cache keeps.
        """
        at = (
            xlio.PivotSource("worksheet", sheet=whole[0], ref=whole[1]) if source is None
            else xlio.PivotSource("worksheet", name=source)
        )  # fmt: skip
        items = [
            CalculatedItem(header[c.field], c.name, c.formula) for c in refresh.calculated_items
            if c.field < len(header)
        ]  # fmt: skip
        with _reading.shared(data) as book:
            every = [(s.name, t) for s in book for t in s.pivot_tables]

            def current(table: xlio.PivotTable) -> bool:
                on = next(s for s, t in every if t is table)
                return _pivot_stale.matches(self._workbook, on, table, box, engine, data)

            found = _pivot_share.shared_cache(
                [t for _, t in every], at, header, used, groups, formulas, items, options, current
            )
            if found is None:
                return None
            rows = [[_pivots._engine(v) for v in r] for r in found.cache.records()]
            on = next(s for s, t in every if t is found)
            return (on, found.name), found, rows

    def _fit_new_pivot(self, name: str) -> None:
        """Excel's fit of a table it builds, when the table fits its columns."""
        data = self._workbook._rebase()
        part = None
        with _reading.shared(data) as book:
            for t in book.sheet(self._name).pivot_tables:
                if t.name == name:
                    part = t.part
        if part is None:
            return
        head = re.search(rb"<(?:\w+:)?pivotTableDefinition\b[^>]*>", self._read_part(data, part))
        if head is not None and re.search(rb'\suseAutoFormatting="(?:1|true)"', head[0]):
            self._fit_pivot(name, built=True)

    @staticmethod
    def _read_part(data: bytes, part: str) -> bytes:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            return z.read(part.lstrip("/"))

    def _refreshed(self, plan: _pivots.Refresh, ref: str) -> str:
        """What follows a table's refresh: its columns fitted, its approximations noticed."""
        if ref and ":" not in str(ref):  # none said where the table's cells did not change
            self._note_blocked(plan.name, str(ref))
        elif plan.autofit and ref:
            self._fit_pivot(plan.name)
        if plan.ungrouped:
            fields = ", ".join(plan.ungrouped)
            self._workbook._notice(
                Notice(
                    "pivot.ungrouped",
                    "changed",
                    f"pivot table {plan.name!r}: the refresh removed the grouping of {fields}, "
                    "whose source holds a value it does not take (a blank or a text among dates), "
                    "as Excel removes it without a message",
                    sheet=self._name,
                    count=len(plan.ungrouped),
                    context={"table": plan.name, "fields": fields},
                )
            )
        for chosen_of, item in plan.unchosen.items():
            self._note_unchosen(plan.name, chosen_of, item)
        if plan.gone:
            self._note_lost(plan.name, [
                f"{n!r} from the table, which its source no longer has" for n in plan.gone
            ])  # fmt: skip
        if plan.unverified:
            self._workbook._notice(
                Notice(
                    "pivot.unverified",
                    "approximated",
                    f"pivot table {plan.name!r}: a count total over records holding an error, "
                    "with column fields, rests on one case of Excel's",
                    sheet=self._name,
                    cells=plan.unverified,
                )
            )
        return str(ref)

    def _note_unchosen(self, name: str, field: str, item: Any) -> None:
        """Report a report filter whose one item left the source, and what it shows since."""
        view = next(v for v in self._workbook.pivot_tables
                    if v.name == name and v.sheet == self._name)  # fmt: skip
        now = next((f.page_items for f in view.pages if f.name == field), None)
        shows = "every item" if now is None else repr(now)
        self._workbook._notice(
            Notice(
                "pivot.lost",
                "changed",
                f"pivot table {name!r}: the report filter {field!r} showed {item!r}, which its "
                f"source no longer has, and shows {shows} now, as Excel chooses without a message",
                sheet=self._name,
                count=1,
                context={"table": name, "lost": f"{field}: {item}"},
            )
        )

    def _plain_rules(self, data: bytes) -> dict[int | None, tuple[str, int]]:
        """The sheet's conditional formats but those of pivot tables' fields, by their priorities.

        Each its ranges and how many cells they hold.
        """
        out: dict[int | None, tuple[str, int]] = {}
        if b"conditionalFormatting" not in self._read_part(data, self._xlio().part):
            return out
        with _reading.shared(data) as book:
            for f in book.sheet(self._name).conditional_formats:
                boxes = [area(r) for r in f.sqref.split()]
                held = sum((b[2] - b[0] + 1) * (b[3] - b[1] + 1) for b in boxes)
                if not f.pivot:
                    out.update({rule.priority: (f.sqref, held) for rule in f.rules})
        return out

    def _note_uncovered(self, name: str, ref: str, data: bytes) -> None:
        """Report the sheet's conditional formats a pivot table laid out took off its values.

        ``data``: the workbook before. As Excel does (xlio's capture ``pivot_conditions_more``,
        ``plain``): only a rule of the table's own follows them. One added over a cell off the
        values is the sheet's.
        """
        if not ref:  # its cells did not change
            return
        box = area(ref)
        held = {
            priority: (sqref, count)
            for priority, (sqref, count) in self._plain_rules(data).items()
            if any(r[0] <= box[2] and box[0] <= r[2] and r[1] <= box[3] and box[1] <= r[3]
                   for r in map(area, sqref.split()))
        }  # fmt: skip
        if not held:
            return
        now = self._plain_rules(self._workbook._rebase())
        cut = [sqref for priority, (sqref, count) in held.items()
               if now.get(priority, ("", 0))[1] < count]  # fmt: skip
        if not cut:
            return
        over = ", ".join(dict.fromkeys(cut))
        self._workbook._notice(
            Notice(
                "pivot.lost",
                "changed",
                f"pivot table {name!r}: {len(cut)} conditional format{'s' * (len(cut) > 1)} of the "
                f"sheet over {over} no longer cover{'s' * (len(cut) == 1)} the table's values, as "
                "in Excel, which keeps there only the table's own rules: a rule added over the "
                "table's values alone is one",
                sheet=self._name, cells=tuple(" ".join(dict.fromkeys(cut)).split()),
                count=len(cut), context={"table": name, "lost": f"conditional formats over {over}"},
            )
        )  # fmt: skip

    def _note_blocked(self, name: str, ref: str) -> None:
        """Report a table left as one ``#SPILL!`` cell, and the filled cells in its way."""
        data = self._workbook._rebase()
        row, column = cell_position(ref)
        needed = _pivot_blocked.extent(data, self._xlio().part, ref)
        if needed is None:
            return  # a table drawn in one cell
        box = f"{ref}:{address(row + needed[0] - 1, column + needed[1] - 1)}"
        with _reading.shared(data) as book:
            held = tuple(
                address(c.row, c.column) for c in book.sheet(self._name).cells(box)
                if c.value is not None and (c.row, c.column) != (row, column)
            )  # fmt: skip
            table = next(t for t in book.sheet(self._name).pivot_tables if t.name == name)
            pages = len(table.page_fields)
            if not held and pages and row > pages + 1:  # its report filters' cells, above it
                box = f"{address(row - pages - 1, column)}:{address(row - 2, column + 1)}"
                held = tuple(
                    address(c.row, c.column) for c in book.sheet(self._name).cells(box)
                    if c.value is not None
                )  # fmt: skip
        named = ", ".join(held[:10]) + (f" and {len(held) - 10} more" if len(held) > 10 else "")
        self._workbook._notice(
            Notice(
                "pivot.blocked",
                "changed",
                f"pivot table {name!r} needs {box}, where {named or 'another cell'} "
                f"{'holds a value' if len(held) < 2 else 'hold values'}: "
                f"nothing was overwritten, and the table shows #SPILL! in {ref} alone, as in "
                "Excel, until those cells are cleared and it is refreshed",
                sheet=self._name,
                cells=held,
                count=len(held),
                context={"table": name, "range": box},
            )
        )

    def _fit_pivot(self, name: str, *, built: bool = False) -> None:
        """Fit the columns a pivot table covers to its own cells, as Excel does on a refresh.

        With "Autofit column widths on update" on, Excel fits the table's columns to the
        displayed text of the table's cells only (a value above or below it in the same column
        does not count), writing the width as fitted and set; a column the table leaves keeps
        its width (xlio's capture ``pivot_widths``, both platforms). What counts is
        ``_pivots.fit_of``'s (capture ``pivot_label_widths``, both platforms): in outline and
        tabular form the outer row fields' columns are never fitted; headers count their
        drop-down button, labels the room on their left. A named style's headers, grand total row
        and first two levels of outer row labels are measured bold, every style as
        ``PivotStyleLight16`` (``Medium9``, ``Dark2``, ``Light1`` fit so); with the table's headers
        off the header rows are measured unbolded (xlio's capture ``pivot_fit``, which turns row
        and column headers off together: the column headers' flag is taken).

        ``built``: the table was just made in outline or tabular form: its outer row fields'
        columns take the widths the compact table Excel builds first left them.
        """
        data = self._workbook._rebase()
        self._workbook._edited()  # the table's cells as the refresh wrote them
        self._cells = None
        self._formulas = None
        with _reading.shared(data) as book:
            table = next(t for t in book.sheet(self._name).pivot_tables if t.name == name)
        r1, c1, r2, c2 = area(table.location.ref)
        head = re.search(
            rb"<(?:\w+:)?pivotTableDefinition\b[^>]*>", self._read_part(data, table.part)
        )
        merged = head is not None and re.search(rb'\smergeItem="(?:1|true)"', head[0]) is not None
        fit = _pivots.fit_of(table, merged)
        styled = table.style is not None and bool(table.style.name)
        headers = styled and table.style is not None and table.style.show_column_headers
        body = r1 + table.location.first_data_row
        bold_rows = set(builtins_range(r1, body)) if headers else set()
        if styled and table.row_grand_totals:  # the grand total row, by the file's name
            bold_rows.add(r2)
        layout = self._layout()
        views = self.cells(f"{address(r1, c1)}:{address(r2, c2)}")
        button = 16 * 0.75 if _platform_name(self._workbook.platform) == "windows" else 15.0

        def points(
            row: int, c: int, *, bold: bool, buttons: int = 0, room: tuple[int, bool] | None = None
        ) -> float | None:
            view = views[row - r1][c - c1]
            fmt = view._raw
            if bold:
                fmt = _bold(fmt)
            text = _autofit_text(view, self._workbook)
            if room is not None and text:
                return layout.label_width(
                    text, fmt, room[0], subtotal=room[1], indent=table.compact_indent,
                    buttons=table.show_expand_buttons,
                )  # fmt: skip
            found = layout.fit_width(
                [(text, fmt, None, _general_number(view))], drop_down=buttons > 0
            )
            return None if found is None else found + button * max(buttons - 1, 0)

        def widest(c: int) -> float | None:
            return max(
                (
                    p
                    for row in builtins_range(r1, r2 + 1)
                    if (p := points(
                        row, c, buttons=fit.buttons.get((row, c), 0), room=fit.rooms.get((row, c)),
                        bold=row in bold_rows or (styled and (row, c) in fit.bold),
                    )) is not None
                ),
                default=None,
            )  # fmt: skip

        layout.estimates()
        wanted: dict[int, float | None] = {}
        rests: dict[int, Estimates] = {}
        for c in builtins_range(fit.first, c2 + 1):
            wanted[c], rests[c] = widest(c), layout.estimates()
        if fit.header is not None and fit.header[0][1] <= c2:  # none over no columns
            (row, c), every = fit.header
            found = points(row, c, bold=row in bold_rows, buttons=fit.buttons[row, c])
            if found is None and not table.show_field_headers:
                # hidden, the header leaves its button's room (capture pivot_display_widths, the
                # same under both its Normal fonts)
                found = button + (4.5 if button == 12 else 4)
            own = layout.estimates()
            for each in every:
                rests[each] = merged_estimates(rests[each], own)
                wanted[each] = max(
                    (p for p in (wanted[each], found) if p is not None), default=None
                )
        if built and fit.first > c1:
            compact = self._compact_widths(table, fit.first, views, points, wanted)
            own = layout.estimates()
            wanted |= compact
            rests |= {c: merged_estimates(rests.get(c, {}), own) for c in compact}
        sheet = self._xlio()
        for c, found in sorted(wanted.items()):
            if found is None or layout.column_dialog_width(c) == 0:
                continue
            width = min(layout.file_width_from_points(found), layout.file_width(MAX_WIDTH))
            self._note_widths(c, c, width, layout)
            self._note_estimates(rests.get(c, {}))
            sheet.set_columns(
                c, c, xlio.edit.ColumnChange(width=width, best_fit=True, custom_width=True)
            )

    def _compact_widths(
        self, table: xlio.PivotTable, last: int, views: Any, points: Any,
        wanted: Mapping[int, float | None],
    ) -> dict[int, float | None]:  # fmt: skip
        """The outer row fields' columns as the compact table Excel builds first fits them.

        The first holds every label there, the next ones its values (capture
        ``pivot_label_widths``), in the workbook's default style, whatever style is set after;
        beside column fields those are not captured, and left alone.
        """
        r1, c1, _, _ = area(table.location.ref)
        body = r1 + table.location.first_data_row
        layout = self._layout()
        title = "Row Labels"
        normal = views[0][0]._raw
        if normal.font is not None:
            normal = dataclasses.replace(normal, font=dataclasses.replace(normal.font, bold=True))
        found = [layout.fit_width([(title, normal, None, False)], drop_down=True)]
        inner = len(table.row_fields) - 1
        for k, line in enumerate(table.row_items):
            if line.type == "grand":
                found.append(points(body + k, c1, bold=True))
            elif line.type == "data":
                for depth in builtins_range(line.repeat, line.repeat + len(line.members)):
                    c = min(c1 + depth, last)
                    bold = depth < min(2, inner)
                    found.append(points(body + k, c, bold=bold, room=(depth, False)))
        out = {c1: max((p for p in found if p is not None), default=None)}
        if not table.column_fields:
            values = c1 + table.location.first_data_column
            for k in builtins_range(1, last - c1):
                if values + k - 1 in wanted:
                    out[c1 + k] = wanted[values + k - 1]
        return out

    def show_details(self, cell: str) -> str:
        """Make a new sheet of the records behind a pivot table's value or total cell.

        Route: Show Details (a double click on the cell), the object model's ``Range.ShowDetail``
        (capture ``pivot_drill``, both platforms). The sheet takes the first ``SheetN`` no sheet has
        and goes just before the pivot table's sheet, which it replaces as the active sheet. The
        records are the pivot cache's (as of the table's last refresh, not the source's cells now):
        those the cell's row and column items name, under the report filters' chosen items, without
        hidden items (a slicer's too) and those that label and date filters and timelines leave out.
        Value and Top 10 filters do not count, as in Excel: a total under one gives more records
        than it adds up. A cell that names the finest period filtered dates are grouped by gives the
        period's every record. A calculated item has no records, and a total over one gives the
        other items'. Every source column is there in the cache's order (calculated fields left
        out), the records ordered by the row fields' items, the innermost first, then the column
        fields', as the table shows them. They become a table (the first ``TableN`` the workbook
        does not hold, in its default table style); a cell with no records gives the headers over
        one empty row. A date shows as ``m/d/yyyy``, with its time if it has one, and a column whose
        header (with its filter button) or values are wider than it is widened to fit.

        Returns:
            The new sheet's name.

        Raises:
            ValueError: ``cell`` is not one of a pivot table's value or total cells.
            RefusedError: ``pivot.drill_disabled``: the table's Enable show details is off
                (``enableDrill="0"``); Excel refuses too.
            UnsupportedError: ``pivot.filter``: the table has a filter no capture settles: one over
                dates grouped by several periods, but in a cell of the finest, or one by dates
                relative to the day of a last refresh the file does not say.
        """
        from xlcraft import _drill

        row, column = cell_position(cell)
        _, data = self._workbook._engine_snapshot()
        with _reading.shared(data) as book:
            tables = list(book.sheet(self._name).pivot_tables)
            custom = dict(book.styles.number_formats)
            found = self._details(
                data, tables, list(book.timeline_caches), custom, cell, row, column
            )
        sheet = self._workbook.create_sheet(before=self._name)
        width = len(found.names)
        rows = [[_drill.time_alone(v) for v in row] for row in found.rows]
        sheet.set_values("A1", [found.names, *rows])
        last = max(len(rows), 1) + 1
        # a date's own cell alone takes its format: a blank takes none, a text stays General; the
        # column's data format, as both platforms write it (captures pivot_drill and
        # pivot_drill_dates): the form, date or date with time, of three or more of its last five
        # cells, or of all of them where fewer; numFmtId 19 with the code of the built-in date (14),
        # 27 with a date and time's (22), 24 or 26 with a time's (19 or 21; capture region_open):
        # five above the cells'
        viewer = self._workbook._viewer
        dxfs = {}
        for c, code in enumerate(found.formats, start=1):
            if code != _drill.DATE_FORMAT or not rows:
                continue
            forms = [
                viewer.time_format if isinstance(row[c - 1], dt.time)
                else None if not isinstance(row[c - 1], dt.datetime)
                else _drill.DATE_TIME_FORMAT if _has_time(row[c - 1]) else code
                for row in rows
            ]  # fmt: skip
            for form, of in itertools.groupby(enumerate(forms, start=2), key=lambda x: x[1]):
                run = [r for r, _ in of]
                if form is not None:
                    sheet.format(f"{address(run[0], c)}:{address(run[-1], c)}", number_format=form)
            last_five = forms[-5:]
            shown = next((f for f in (code, _drill.DATE_TIME_FORMAT, viewer.time_format)
                          if last_five.count(f) >= min(3, len(last_five))), None)  # fmt: skip
            if shown is None:
                continue
            text = viewer.builtin_format(shown)
            if not viewer.usual:
                # the region's separator as a code holds it (capture region_edits: dd/mm/yy), and
                # without the language of its AM and PM (region_open_mx: h:mm:ss AM/PM)
                text = re.sub(r"^\[\$-\w+\]", "", text).replace(".", "/")
            dxf = xlio.DifferentialFormat(
                number_format_id=shown + 5, number_format=text.replace(" ", r"\ ")
            )
            dxfs[c] = self._workbook._pkg.styles.add_differential(dxf)
        ref = f"A1:{address(last, width)}"
        sheet._add_table(ref, data_dxfs=dxfs, insert_row=not rows)
        sheet._xlio().set_selection([(1, 1, last, width)])  # the table selected, as Excel leaves it
        sheet._fit_details(width, last)
        return sheet.name

    def _details(
        self, data: bytes, tables: list[xlio.PivotTable], timelines: list[xlio.TimelineCache],
        custom: Mapping[int, str], cell: str, row: int, column: int,
    ) -> Any:  # fmt: skip
        """The records behind ``cell`` (``_drill.details``), its table found and checked."""
        from xlcraft import _drill

        table = next((t for t in tables if _inside(t.location.ref, row, column)), None)
        if table is None:
            raise ValueError(f"{cell!r} is not in a pivot table on sheet {self._name!r}")
        head = re.search(
            rb"<(?:\w+:)?pivotTableDefinition\b[^>]*>", self._read_part(data, table.part)
        )
        if head is not None and re.search(rb'\senableDrill="(?:0|false)"', head[0]):
            raise RefusedError(
                "pivot.drill_disabled",
                f"pivot table {table.name!r} has Enable show details turned off",
                sheet=self._name, cells=(cell,),
            )  # fmt: skip
        if not table.filters:
            return _drill.details(table, row, column, self._workbook._viewer)
        key = (self._name.casefold(), table.name.casefold())
        mine = [t for t in timelines if key in {(s.casefold(), n.casefold()) for s, n in t.tables}]

        def kept(source: Mapping[str, Sequence[Any]], named: Collection[str]) -> list[bool]:
            try:
                return _pivots.kept_records(
                    table, source, named, timelines=mine,
                    date1904=self._workbook.date1904, viewer=self._workbook._viewer,
                    custom=custom, quirks=self._workbook._quirks,
                )  # fmt: skip
            except (ValueError, xlrecalc.UnsupportedError) as exc:
                raise UnsupportedError(
                    "pivot.filter", f"pivot table {table.name!r} has {exc}: nothing was changed",
                    sheet=self._name, cells=(cell,),
                ) from exc  # fmt: skip

        return _drill.details(table, row, column, self._workbook._viewer, kept=kept)

    def _fit_details(self, width: int, last: int) -> None:
        """Fit a Show Details table's columns as Excel does (capture ``pivot_drill``).

        Either every column, to its header, bold with its filter button, and to its values, marked
        best fit, or only those whose header needs more than the sheet's default width: which, and
        each width, by xlformat's ``show_details_widths``.
        """
        layout = self._layout()
        views = self.cells(f"A1:{address(last, width)}")
        sheet = self._xlio()
        # the sheet's default width (a column past the table's: entering the values may have
        # widened a date's column already)
        default = layout.column_points(width + 1)
        values = []
        for c in builtins_range(width):
            column = [row[c] for row in views[1:]]
            codes = [
                v._raw.number_format
                or self._workbook._viewer.builtin_format(v._raw.number_format_id)
                for v in column
            ]
            values.append([(_measured(v.value), n) for v, n in zip(column, codes, strict=True)])
        layout.estimates()
        settings = self._workbook._viewer.regional_settings
        headers = [str(v.value or "") for v in views[0]]
        asked = layout.details_widths(headers, values, default, settings)
        estimates = layout.estimates()
        for c, points in enumerate(asked.widths, start=1):
            if points is None:
                continue
            fitted = min(layout.file_width_from_points(points), layout.file_width(MAX_WIDTH))
            self._note_widths(c, c, fitted, layout)
            self._note_estimates(estimates)
            sheet.set_columns(
                c, c,
                xlio.edit.ColumnChange(width=fitted, best_fit=asked.fits_table, custom_width=True),
            )  # fmt: skip

    def refresh_pivot(self, name: str) -> str:
        """Refresh the pivot table ``name`` from its source, as PivotTable Analyze > Refresh.

        Route: Refresh (Alt+F5), the object model's ``PivotTable.RefreshTable`` (xlio's
        captures ``pivot_refresh`` and ``pivot_spill``, both platforms). The table reads its
        source range as it is now, that of the table or defined name its source names
        (``pivot_source``): items no record holds stay as missing, new ones are added
        after, lines and values computed as Excel computes them (``xlrecalc.pivot``), the cache
        and the cells written as Excel writes a refresh. A table that would grow over a cell
        holding a value is not drawn, as in Excel: its top-left cell shows ``#SPILL!``, and a
        notice names the cells in the way (``pivot.blocked``). Who
        refreshed it is the workbook's ``author=`` (left out without one); when, its ``now=``.
        Its own filters, its slicers' and its timelines' apply anew. Every other table on its
        cache is refreshed too, whatever its sheet, as Excel refreshes a cache.
        A grouping the source no longer fits (a blank or a text arrived among its dates or
        numbers; a date of a group by hand gone) is removed with the fields it added, as Excel
        removes it without a message (xlio's capture ``pivot_group_changes``, both platforms), and
        reported (notice ``pivot.ungrouped``, naming the fields).
        A value whose rule rests on one case of Excel's is written and reported (notice
        ``pivot.unverified``).

        Changing the source's cells does not refresh the table, here or when Excel opens the file:
        saved without a refresh, the table shows the old values there too. Excel for Windows then
        refreshes it by itself at the next edit of a cell of its source where the table has Auto
        Refresh on, as Insert > PivotTable and :meth:`add_pivot_table` make it; Excel for Mac only
        when asked (capture ``pivot_auto_refresh``, both platforms).

        Returns:
            The table's range now (``"A3:F8"``; one cell when left as ``#SPILL!``).

        Raises:
            KeyError: The sheet has no pivot table of that name (case aside).
            UnsupportedError: The table is outside the refresh xlcraft makes: ``pivot.source`` (not
                a range of the workbook, a table or a name of one range; or a header renamed or
                deleted whose field is a report filter, is on the axis of the values field, is one
                of two value fields, or is the base of some values shown as another),
                ``pivot.page_fields`` (report filters alone), ``pivot.function`` (a value shown
                relative to a column field with subtotals beside two values, which xlrecalc does
                not compute),
                ``pivot.grouped`` (a text, a logical or an error among numbers grouped over
                blanks, which Excel saves in a file it may not open),
                ``pivot.shape`` (Σ Values twice; a table
                without values with fields, or elsewhere than the location Insert > PivotTable gives
                an empty one),
                ``pivot.calculated`` (a calculated item xlrecalc does not compute, or beside what
                Excel refuses), ``pivot.filter`` (a filter no capture settles),
                ``pivot.formats`` (formats of the table's own that xlio does not lay out: format
                records of shapes not captured, a format setting such as a gradient
                fill), ``pivot.size`` (more than 5,000,000 value cells, the empty
                ones
                counted). Nothing is changed.
            RefusedError: ``protection.sheet``: the sheet is protected (Excel refuses it).
        """
        self._guard("sheet")
        plans = self._pivot_plans(name)
        for sheet, _ in plans:
            sheet._guard("sheet")
        refs = self._workbook._refresh_pivots(plans)
        return next(ref for (sheet, table), ref in refs.items()
                    if sheet == self._name and table.casefold() == name.casefold())  # fmt: skip

    def delete_pivot_table(self, name: str) -> None:
        """Delete a pivot table, as Clear All over its whole range does.

        A ``GETPIVOTDATA`` formula that named one of its cells is left reading nothing (``#REF!``
        in Excel, capture ``overwrites_5``): the notice ``references.lost`` counts them.

        Route: the whole table selected, its report filters too, then Home > Clear > Clear All
        (xlio's capture ``pivot_remove``, both platforms). Its cells are emptied, with their
        formats, merged labels, notes, links, validations and conditional formats, and its cache
        goes unless another pivot table, a slicer or a timeline reads it. A slicer or
        timeline connected to it stays on its sheet, connected to the other tables it filters or to
        none;
        :meth:`Workbook.delete_slicer` and :meth:`Workbook.delete_timeline` delete them.

        A PivotChart of the table stays, as a plain chart, with the notice
        ``pivot.chart_unlinked``: its series' names, labels and values are fixed at the last ones
        it showed, and no longer follow the cells (xlio's capture ``pivot_chart_unlink``, both
        platforms; ``docs/differs.md`` for Excel for Mac). A chart whose file holds none of its
        last values, as another program may write it, keeps its references instead.

        Raises:
            KeyError: The sheet has no pivot table of that name (case aside).
            RefusedError: ``protection.sheet``: the sheet is protected.
        """
        self._guard("sheet")
        found = self._workbook._pivot_state().table(self._name, name)
        data = self._workbook._rebase()
        key = (self._name.casefold(), found.name.casefold())

        def showing(data: bytes) -> list[tuple[str, xlio.Chart]]:
            return [
                (sheet, c)
                for sheet, held in _chart_refs.shown(data, self._workbook._read_limits).items()
                for c in held
                if c.pivot_source is not None and _chart_refs.pivot_table(c.pivot_source) == key
            ]

        charts = showing(data)
        if charts:  # fixed at the values the table shows now, not at those of the last save
            self._workbook._pivot_chart_caches([c for _, c in charts], data)
            data = self._workbook._rebase()
            charts = showing(data)
        self._xlio().remove_pivot_table(found.name)
        self._workbook._unlinked.update(c.part for _, c in charts)
        unlinked: dict[tuple[str, bool], list[str]] = {}
        for sheet, c in charts:
            if sheet != self._workbook._deleting:  # a chart there goes with its sheet
                fixed = all(s.val is None or s.val.cache is not None for s in c.series)
                named = (c.frame.name if c.frame is not None else None) or c.part
                unlinked.setdefault((sheet, fixed), []).append(named)
        for (sheet, fixed), names in unlinked.items():
            it, its = ("it", "its") if len(names) == 1 else ("they", "their")
            shows = (
                f"now {'shows' if it == 'it' else 'show'} {its} last values, and no longer "
                f"{'follows' if it == 'it' else 'follow'} the cells"
                if fixed else f"still {'reads' if it == 'it' else 'read'} the cells the table held"
            )  # fmt: skip
            self._workbook._notice(Notice(
                "pivot.chart_unlinked", "changed",
                f"{', '.join(sorted(names))} showed the pivot table {found.name!r}, removed: {it} "
                f"{'stays' if it == 'it' else 'stay'} as "
                f"{'a plain chart' if it == 'it' else 'plain charts'}, which {shows}",
                sheet=sheet, count=len(names), context={"table": found.name},
            ))  # fmt: skip
        self._workbook._edited()
        self._note_pivot_readers(data, found.name, area(found.location.ref))

    def _note_pivot_readers(self, data: bytes, name: str, box: tuple[int, int, int, int]) -> None:
        """Count the ``GETPIVOTDATA`` formulas that read the deleted table: ``#REF!`` in Excel.

        Capture ``overwrites_5``: a deleted table leaves ``#REF!`` where ``GETPIVOTDATA`` names
        one of its cells. A formula counts where a reference in it falls inside the table.
        """
        here = self._name.casefold()
        named: set[tuple[int, int]] = set()

        def reads(sheet: str, text: str) -> bool:
            if "getpivotdata(" not in text.casefold():
                return False
            for m in _CELL_REF.finditer(text):
                on = (m["sheet"] or "").strip("'").replace("''", "'").casefold() or sheet.casefold()
                row, column = cell_position(m["cell"].replace("$", ""))
                if on == here and box[0] <= row <= box[2] and box[1] <= column <= box[3]:
                    named.add((row, column))
                    return True
            return False

        counts, cells = _lost.readers(data, reads)
        self.marked.update(named)  # the table they named is gone: they are computed anew
        counts["names"] = 0  # a name holds no GETPIVOTDATA that Excel computes
        if any(counts.values()):
            self._workbook._notice(
                _lost.notice(self._name, counts, cells, lost=f"the pivot table {name} {{it}} read")
            )
        self._workbook._rebase()  # its parts gone, for the next edit to find
        self._cells = None
        self._formulas = None

    def _changed_pivot(
        self, name: str, settings: Callable[[PivotTableView], Mapping[str, Any]]
    ) -> str:
        """Change a pivot table by the settings ``settings`` gives of its view; its new range."""
        self._guard("sheet")
        state = self._workbook._pivot_state()
        named = state.table(self._name, name)
        with _reading.shared(state.data) as book:
            custom = dict(book.styles.number_formats)
            default = book.styles.table_styles.default_pivot_style or "PivotStyleLight16"
        part = self._read_part(state.data, named.part)
        kinds = (part, custom, self._workbook.date1904, self._workbook._viewer)
        view = _pivot_view.view_of(self._name, named, *kinds)
        given = dict(settings(view))
        held = {
            **_pivot_view.off_table(named, *kinds),
            **{f.name: f for f in (*view.rows, *view.columns, *view.pages)},
        }  # fmt: skip
        alone = given.pop("group", None)
        given, groupings = _pivot_change.regroupings(given, held, view.groups)
        if alone is not None:
            groupings.append(alone)
        if groupings:
            with self._workbook._all_or_none(state):
                return self._regrouped_pivot(state, named, given, view, held, groupings)
        first_step = _pivot_change.unlisted(named, given)
        if first_step is not None:
            with self._workbook._all_or_none(state):
                self._changed_pivot(name, lambda _: first_step)
                again: dict[str, Any] = {k: given[k] for k in _pivot_change.AREAS if k in given}
                home = self._workbook[self._pivot_home(state, named, given)]
                return home._changed_pivot(given.get("name", named.name), lambda _: again)
        source, cell = given.pop("source", None), given.pop("cell", None)
        renamed = given.pop("name", named.name)
        other = bool(given) or source is not None
        target, place = self._pivot_place(state, named, cell, renamed)
        records = state.records(named)
        lost: list[str] = []
        wanted = _pivot_change.changed(
            named, view, records, given, self._workbook._pkg.styles, default,
            _pivots.own_names(named, custom, self._workbook.date1904, self._workbook._viewer),
            lost, _pivot_view.off_table(named, *kinds), _pivot_view.position_of_values(part),
            functools.partial(
                _pivots.read_filters, date1904=self._workbook.date1904, now=self._workbook._now,
                viewer=self._workbook._viewer,
            ),
        )  # fmt: skip
        if source is None:
            beside = state.beside([(self._name, named)])
            plans = state.plans([(self._name, wanted), *beside], records=records)
        else:
            wanted, plans = self._pivot_repointed(state, wanted, source)
        for sheet, _ in plans:
            sheet._guard("sheet")
        first, plan = plans[0]
        plans[0] = (first, dataclasses.replace(
            plan, beyond=plan.beyond or "pivot.change",
            autofit=plan.autofit and other,  # moved or renamed alone, the columns stay
        ))  # fmt: skip
        wanted = dataclasses.replace(wanted, name=renamed)
        linked = [] if source is None else state.linked(self._name, named)
        if _FORMAT.search(part):
            lost += self._formats_lost(named, wanted)
        ref = self._workbook._change_pivot(plans, wanted, target, place)
        if linked:
            after = self._workbook._pivot_state()
            now = after.table(target._name, renamed)
            still = after.linked(target._name, now)
            lost += [f"its connection to the {n}" for n in linked if n not in still]
        target._note_lost(renamed, lost)
        return ref

    def _regrouped_pivot(
        self, state: PivotState, table: xlio.PivotTable, given: Mapping[str, Any],
        view: PivotTableView, held: Mapping[str, PivotField],
        groupings: Sequence[tuple[PivotField, PivotGroup | None]],
    ) -> str:  # fmt: skip
        """A change that groups or ungroups fields: the rest of it, then each grouping.

        A field grouped otherwise is ungrouped first, but for numbers, whose steps change in place.
        """
        home, name = self, table.name
        same = {a: [f.name for f in getattr(view, a)] for a in _pivot_change.AREAS}
        if any(
            k not in same or [f if isinstance(f, str) else f.name for f in v] != same[k]
            or any(isinstance(f, PivotField) and f != held.get(f.name) for f in v)
            for k, v in given.items()
        ):  # fmt: skip
            home = self._workbook[self._pivot_home(state, table, given)]
            self._changed_pivot(name, lambda _: given)
            name = given.get("name", name)
        ref = ""
        for spec, group in groupings:
            was = view.groups.get(spec.name)
            numbers = group is not None and group.by == "range" and was is not None and (
                was.by == "range"
            )  # fmt: skip
            if was is not None and group is not None and not numbers:
                home._regroup_pivot(name, spec.name, None)
            ref = home._regroup_pivot(name, spec.name, group)
            bare = PivotField(spec.name)
            if group is not None and dataclasses.replace(spec, group=None) != bare:
                target = _pivot_regroup.finest(spec.name, group)
                own = {
                    f.name: getattr(spec, f.name) for f in dataclasses.fields(spec)
                    if f.name not in ("name", "group")
                    and getattr(spec, f.name) != getattr(bare, f.name)
                }  # fmt: skip
                ref = home.change_pivot_field(name, target, **own)
        return ref

    def _regroup_pivot(self, name: str, field: str, group: PivotGroup | None) -> str:
        """Group a field, or ungroup it (``None``), from a pivot table, in all on its cache."""
        state = self._workbook._pivot_state()
        named = state.table(self._name, name)
        every = [(n, t) for n, t in state.tables if t.cache.part == named.cache.part]
        every.sort(key=lambda x: x != (self._name, named))
        for sheet, _ in every:
            self._workbook[sheet]._guard("sheet")
        made = _pivot_regroup.regrouped([t for _, t in every], 0, field, group)
        records = state.records(named)
        slicers, gone, renewed = _pivot_regroup.slicers_after(state.slicers, named, made[0], field)
        plans = state.plans(
            [(n, t) for (n, _), t in zip(every, made, strict=True)], records=records,
            slicers=slicers,
        )  # fmt: skip
        plans = [
            (s, dataclasses.replace(p, beyond=p.beyond or "pivot.grouped")) for s, p in plans
        ]  # fmt: skip
        formats = self._formats_lost(named, made[0], every=True)
        ref = self._workbook._change_pivot(plans, made[0], self, None)
        what = f"{field!r} {'ungrouped' if group is None else 'grouped'}"
        lost = []
        for k, (_, t) in enumerate(every):
            own = [i for f in t.fields if f.name == field for i in f.items if i.type == "data"]
            if len(made[k].fields) == len(t.fields):  # numbers, whose items are made anew
                if any(i.caption is not None for i in own):
                    lost.append(f"the names of {field!r}'s items in {t.name!r}")
                if any(i.hidden for i in own):
                    lost.append(f"the hidden items of {field!r} in {t.name!r}")
        for which, what_goes in ((gone, "slicer {!r}"), (renewed, "the choice in slicer {!r}")):
            caches = {c.name.casefold() for c in which}
            lost += [what_goes.format(v.name) for _, v in state.slicer_views
                     if v.cache.casefold() in caches]  # fmt: skip
        lost += formats
        self._note_lost(name, lost)
        if others := every[1:]:
            names = ", ".join(f"{t.name!r} on {n!r}" for n, t in others)
            self._workbook._notice(
                Notice(
                    "pivot.shared",
                    "changed",
                    f"{what} from pivot table {name!r} is {what.split()[-1]} in every table that "
                    f"shares its copy of the source data: {names}",
                    sheet=self._name,
                    cells=tuple(t.location.ref for n, t in others if n == self._name),
                    count=len(others),
                    context={"table": name, "field": field, "others": names},
                )
            )
        return ref

    def _formats_lost(
        self, table: xlio.PivotTable, wanted: xlio.PivotTable, every: bool = False
    ) -> list[str]:
        """The formats of its own a pivot table's change drops, in words, by their fields.

        Those of its cells and the conditional ones, which xlio tells alike.

        ``every``: those of the other tables on its cache too, each named.
        """
        try:
            dropped = self._workbook._pkg.book.pivot_formats_dropped(
                (self._name, table.name), wanted
            )
        except ValueError:
            return []  # the change itself is refused, and says why
        out = []
        for (_, name), formats in dropped.items():
            if not every and name.casefold() != table.name.casefold():
                continue
            fields = ", ".join(repr(n) for n in dict.fromkeys(n for f in formats for n in f))
            of = f" of {name!r}" if every else " of the table's own"
            what = f"{len(formats)} format{'s' if len(formats) > 1 else ''}{of}"
            out.append(f"{what} (of its cells, or conditional)"
                       + (f", over {fields}" if fields else ""))  # fmt: skip
        return out

    def _pivot_home(
        self, state: PivotState, table: xlio.PivotTable, given: Mapping[str, Any]
    ) -> str:
        """The sheet a change leaves a pivot table on."""
        target, _ = self._pivot_place(
            state, table, given.get("cell"), given.get("name", table.name)
        )
        return target._name

    def _pivot_place(
        self, state: PivotState, table: xlio.PivotTable, cell: str | None, name: str
    ) -> tuple[Sheet, tuple[str, int, int] | None]:
        """Where a pivot table goes: its sheet, and its top left there where ``cell`` says one.

        Raises:
            KeyError: No such sheet.
            ValueError: No name, or one another pivot table of that sheet has.
        """
        sheet, place = None if cell is None else split_sheet(cell), None
        target = self if sheet is None or sheet[0] is None else self._workbook[sheet[0]]
        target._guard("sheet")
        if sheet is not None:
            place = (target._name, *cell_position(sheet[1]))
        if not isinstance(name, str) or not name:
            raise ValueError("a pivot table without a name")
        taken = {
            t.name.casefold() for on, t in state.tables
            if on == target._name and (on, t.name) != (self._name, table.name)
        }  # fmt: skip
        if name.casefold() in taken:
            raise ValueError(f"the sheet {target._name!r} has a pivot table {name!r} already")
        return target, place

    def _note_lost(self, name: str, lost: Sequence[str]) -> None:
        """Report what a pivot table's change took with it, as Excel does without a message."""
        if not lost:
            return
        what = "; ".join(lost)
        self._workbook._notice(
            Notice(
                "pivot.lost",
                "changed",
                f"pivot table {name!r}: the change also removed {what}, as Excel removes it "
                "without a message",
                sheet=self._name,
                count=len(lost),
                context={"table": name, "lost": what},
            )
        )

    def _pivot_repointed(
        self, state: PivotState, table: xlio.PivotTable, source: str
    ) -> tuple[xlio.PivotTable, list[tuple[Sheet, _pivots.Refresh]]]:
        """``table`` over another source, as Change Data Source points it, and its refresh."""
        sheet, ref = split_sheet(source)
        if sheet is None:
            with _reading.shared(state.data) as book:
                found = _pivots.named_source(source, book)
            if found is None:
                raise ValueError(f"the source {source!r} is no range with its sheet, nor a table "
                                 "with headers or a defined name of one range")  # fmt: skip
            at, box = xlio.PivotSource("worksheet", name=source), found
        else:
            r1, c1, r2, c2 = area(ref)
            box = (self._workbook[sheet].name, f"{address(r1, c1)}:{address(r2, c2)}")
            at = xlio.PivotSource("worksheet", *box)
        with _reading.shared(state.data) as book:
            box = self._workbook._read_box(box, book, at.name)
        wanted = dataclasses.replace(table, cache=dataclasses.replace(table.cache, source=at))
        return wanted, state.plans([(self._name, wanted)], source=box)

    def change_pivot_table(
        self,
        table: str,
        *,
        source: str | Unchanged = UNCHANGED,
        cell: str | Unchanged = UNCHANGED,
        rows: Sequence[str | PivotField] | Unchanged = UNCHANGED,
        columns: Sequence[str | PivotField] | Unchanged = UNCHANGED,
        values: Sequence[str | tuple[str, str] | PivotValue] | Unchanged = UNCHANGED,
        pages: Sequence[str | PivotField] | Unchanged = UNCHANGED,
        form: Literal["compact", "outline", "tabular"] | Unchanged = UNCHANGED,
        subtotals_at: Literal["top", "bottom"] | Unchanged = UNCHANGED,
        values_axis: Literal["columns", "rows"] | Unchanged = UNCHANGED,
        values_position: int | Unchanged | None = UNCHANGED,
        grand_totals_for_rows: bool | Unchanged = UNCHANGED,
        grand_totals_for_columns: bool | Unchanged = UNCHANGED,
        empty_text: str | Unchanged | None = UNCHANGED,
        show_empty: bool | Unchanged = UNCHANGED,
        error_text: str | Unchanged | None = UNCHANGED,
        merge_labels: bool | Unchanged = UNCHANGED,
        style: str | Unchanged | None = UNCHANGED,
        allow_multiple_filters: bool | Unchanged = UNCHANGED,
        show_values_row: bool | Unchanged = UNCHANGED,
        row_headers: bool | Unchanged = UNCHANGED,
        column_headers: bool | Unchanged = UNCHANGED,
        banded_rows: bool | Unchanged = UNCHANGED,
        banded_columns: bool | Unchanged = UNCHANGED,
        autofit_columns: bool | Unchanged = UNCHANGED,
        preserve_formatting: bool | Unchanged = UNCHANGED,
        compact_indent: int | Unchanged = UNCHANGED,
        pages_order: Literal["down_then_over", "over_then_down"] | Unchanged = UNCHANGED,
        pages_per_line: int | Unchanged = UNCHANGED,
        sort_using_custom_lists: bool | Unchanged = UNCHANGED,
        show_field_headers: bool | Unchanged = UNCHANGED,
        show_expand_buttons: bool | Unchanged = UNCHANGED,
        show_tooltips: bool | Unchanged = UNCHANGED,
        classic_layout: bool | Unchanged = UNCHANGED,
        sort_field_list: bool | Unchanged = UNCHANGED,
        print_expand_buttons: bool | Unchanged = UNCHANGED,
        print_titles: bool | Unchanged = UNCHANGED,
        repeat_labels_on_pages: bool | Unchanged = UNCHANGED,
        enable_show_details: bool | Unchanged = UNCHANGED,
        alt_title: str | Unchanged | None = UNCHANGED,
        alt_text: str | Unchanged | None = UNCHANGED,
        row_header_caption: str | Unchanged | None = UNCHANGED,
        grand_total_caption: str | Unchanged | None = UNCHANGED,
        column_header_caption: str | Unchanged | None = UNCHANGED,
        auto_refresh: bool | Unchanged = UNCHANGED,
        refresh_on_open: bool | Unchanged = UNCHANGED,
        save_source_data: bool | Unchanged = UNCHANGED,
        missing_items_limit: int | Unchanged | None = UNCHANGED,
        name: str | Unchanged = UNCHANGED,
    ) -> str:
        """Change a pivot table: its fields, its values, its options, its source.

        As the object model and the PivotTable tabs change one (xlio's capture ``pivot_changes``,
        both platforms). Every argument means what it means to :meth:`add_pivot_table`; one left out
        (:data:`xlcraft.UNCHANGED`) leaves that as it is. The table is computed from the records its
        cache holds, as Excel computes a change: values changed in the source since the last refresh
        show after :meth:`refresh_pivot`. Every change is made, or none.

        A field or a value field given by its name alone keeps all its settings, and
        ``rows=["Region", "Product"]`` changes none of them. A :class:`PivotField` or a
        :class:`PivotValue` gives them all: ``PivotField("Product", subtotals=False)`` also shows
        Product's hidden items again, and ``PivotField("Date")`` ungroups the dates, in every table
        that shares this one's copy of the source data. :meth:`change_pivot_field` and
        :meth:`change_pivot_value` change some settings of one::

            sheet.change_pivot_table("PT", columns=["Product"])  # moved there from the rows
            sheet.change_pivot_table("PT", rows=["Region"])      # any other row field taken off

        A field keeps its settings, its items' order, names and hidden ones, and its filters
        wherever it goes, off the table too, as in Excel (xlio's capture ``pivot_field_moves``,
        Windows). Its items' order by hand and its hidden, collapsed and renamed items go if the
        table is refreshed while the field is off it. What a change takes with it that the call does
        not name is reported, as Excel does it without a message (notice ``pivot.lost``): the label,
        value and date filters of a field moved to the report filters; the item chosen in a report
        filter
        that moves to the rows or columns, where all its items show; the sorts and filters by a
        value field that leaves; the table's own formats, conditional ones too, that named what
        left, which nothing brings back; and a conditional format of the sheet, off the table's
        values.

        Args:
            table: The pivot table's name, case aside.
            source: Another range with its header row, a table or a defined name (Change Data
                Source): read at once. A table that shares its cache takes one of its own, and
                leaves the slicers that filter others too.
            cell: Where the table goes, its top-left cell below its report filters (``"F5"``, or
                ``"Report!B3"`` on another sheet), as Move PivotTable moves it (xlio's capture
                ``pivot_moved``, both platforms): its report filters and its slicers' connections go
                with it, and the columns keep their widths.
            rows: The row fields, outermost first. A field goes to one area: named here, it leaves
                the columns and the report filters, and an area not given loses only what moved.
                One left out of an area that is given leaves the table (the field list's check box).
            columns: The column fields, likewise.
            values: The value fields in order: one the table has by the name it shows (``"Sum of
                Amount"``), a new one as ``(field, function)`` or a :class:`PivotValue`. One left
                out goes, with its own name and number format, and the other fields' sorts and
                filters by it, as Excel removes them (notice ``pivot.lost``, naming them). A field
                on the rows or the columns may be a value too, and stays there (capture
                ``pivot_add_values``).
            pages: The report filters, top first, likewise. New ones push the table down where they
                need the room.
            form: The Report Layout: every field takes it but those given a form of their own.
            subtotals_at: Where the subtotals go, likewise.
            values_axis: Where Σ Values goes.
            values_position: Its place among that axis's fields; ``None`` for last. Left out, it
                stays last where it was last.
            grand_totals_for_rows: The Grand Total column at the right.
            grand_totals_for_columns: The Grand Total row at the bottom.
            empty_text: The text shown in empty cells; ``None`` for none.
            show_empty: "For empty cells show" on.
            error_text: The text shown for error values; ``None`` shows the errors.
            merge_labels: Merge and center cells with labels. With
                ``show_field_headers=False`` and two values or more, Excel's merges cover captions
                (:doc:`/oddities`).
            style: The PivotTable style; ``None`` for the workbook's default, ``""`` for none.
            allow_multiple_filters: "Allow multiple filters per field".
            show_values_row: "Show the Values row".
            row_headers: Row Headers, of the PivotTable Style Options, as the next three.
            column_headers: Column Headers.
            banded_rows: Banded Rows.
            banded_columns: Banded Columns.
            autofit_columns: "Autofit column widths on update".
            preserve_formatting: "Preserve cell formatting on update"; off, a refresh drops the
                formats given to the table's cells.
            compact_indent: "When in compact form indent row labels", in characters, 0 to 127.
            pages_order: How the report filters are laid out: ``"down_then_over"`` or
                ``"over_then_down"``, as :meth:`set_page_setup` says it of pages.
            pages_per_line: "Report filter fields per column", per row where they go over first;
                0 for all of them in one.
            sort_using_custom_lists: "Use Custom Lists when sorting": days and months in their own
                order, not the alphabet's.
            show_field_headers: "Display field captions and filter drop downs". Off with
                ``merge_labels`` and two values or more, Excel's merges cover captions.
            show_expand_buttons: "Show expand/collapse buttons".
            show_tooltips: "Show contextual tooltips".
            classic_layout: "Classic PivotTable layout (enables dragging of fields in the grid)":
                every field in tabular form, as Excel lays them out with it.
            sort_field_list: The PivotTable Fields pane lists the fields from A to Z, not in the
                source's order.
            print_expand_buttons: "Print expand/collapse buttons when displayed on PivotTable".
            print_titles: "Set print titles": the table's labels are the sheet's print titles.
            repeat_labels_on_pages: "Repeat row labels on each printed page".
            enable_show_details: "Enable show details"; off, :meth:`show_details` is refused, as
                Excel refuses it.
            alt_title: The alternative text's title; ``None`` for none.
            alt_text: Its description; ``None`` for none.
            row_header_caption: The text of the row labels' header in the compact form,
                ``None`` for Excel's own (``Row Labels``): as typing over the cell gives it
                (capture ``overwrites``, both platforms).
            grand_total_caption: The text of the Grand Total row and column, ``None`` for Excel's
                own (``Grand Total``); likewise.
            column_header_caption: The text of the column labels' header in the compact form,
                ``None`` for Excel's own (``Column Labels``); likewise (capture ``overwrites_6``).
            auto_refresh: "Auto Refresh", of the copy of the source data: every pivot table that
                shares it changes with this one, as with the next three.
            refresh_on_open: "Refresh data when opening the file".
            save_source_data: "Save source data with file". Off, the file is smaller, and the table
                cannot be changed again before a refresh: turn it off last.
            missing_items_limit: "Number of items to retain per field": ``None`` for Automatic, 0
                for None, 1,048,576 for Max. It counts at the next refresh.
            name: The table's new name.

        Returns:
            The table's range now; one cell when filled cells are in the way of a table that grows:
            as in Excel, nothing is overwritten, the change is made, and the table shows
            ``#SPILL!`` alone until the cells are cleared and it is refreshed (notice
            ``pivot.blocked``, naming them).

        Raises:
            KeyError: The sheet has no pivot table of that name, or no sheet of ``cell``'s name.
            TypeError: ``None`` for an argument it means nothing to.
            ValueError: A setting that names a field, a value or an item the table has not, or that
                contradicts another; a group's bound or a filter's date with a time zone.
            RefusedError: ``pivot.filter``: a filter Excel refuses. ``pivot.destination``: a
                ``cell`` over a value, a table, another pivot table or merged cells, or without
                room above it for the report filters. ``pivot.calculated``: a field with calculated
                items moved to the report filters. ``protection.sheet``.
            UnsupportedError: ``pivot.change``: a change not written yet; ``pivot.chart``: a table
                with a PivotChart of one of Excel 2016's newer kinds renamed or moved;
                ``pivot.source``: a cache saved without its records; what
                :meth:`refresh_pivot` refuses. Nothing is changed.
        """
        given = {
            k: v for k, v in (
                ("source", source), ("cell", cell), ("rows", rows), ("columns", columns),
                ("values", values), ("pages", pages), ("form", form),
                ("subtotals_at", subtotals_at), ("values_axis", values_axis),
                ("values_position", values_position),
                ("grand_totals_for_rows", grand_totals_for_rows),
                ("grand_totals_for_columns", grand_totals_for_columns),
                ("empty_text", empty_text), ("show_empty", show_empty), ("error_text", error_text),
                ("merge_labels", merge_labels), ("style", style),
                ("allow_multiple_filters", allow_multiple_filters),
                ("show_values_row", show_values_row), ("auto_refresh", auto_refresh),
                ("refresh_on_open", refresh_on_open), ("save_source_data", save_source_data),
                ("missing_items_limit", missing_items_limit),
                ("name", name),
                ("row_headers", row_headers), ("column_headers", column_headers),
                ("banded_rows", banded_rows), ("banded_columns", banded_columns),
                ("autofit_columns", autofit_columns), ("preserve_formatting", preserve_formatting),
                ("compact_indent", compact_indent), ("pages_order", pages_order),
                ("pages_per_line", pages_per_line),
                ("sort_using_custom_lists", sort_using_custom_lists),
                ("show_field_headers", show_field_headers),
                ("show_expand_buttons", show_expand_buttons), ("show_tooltips", show_tooltips),
                ("classic_layout", classic_layout), ("sort_field_list", sort_field_list),
                ("print_expand_buttons", print_expand_buttons), ("print_titles", print_titles),
                ("repeat_labels_on_pages", repeat_labels_on_pages),
                ("enable_show_details", enable_show_details), ("alt_title", alt_title),
                ("alt_text", alt_text), ("row_header_caption", row_header_caption),
                ("grand_total_caption", grand_total_caption),
                ("column_header_caption", column_header_caption),
            ) if v is not UNCHANGED
        }  # fmt: skip
        nullable = {
            "values_position", "empty_text", "error_text", "style", "missing_items_limit",
            "alt_title", "alt_text", "row_header_caption", "grand_total_caption",
            "column_header_caption",
        }  # fmt: skip
        if bad := [k for k, v in given.items() if v is None and k not in nullable]:
            raise TypeError(f"{bad[0]}=None: leave it out to keep it as it is")
        _pivot_change.check_captions(given)
        laid_out = _pivot_change.laid_out(given)
        return self._changed_pivot(table, lambda _: laid_out)

    def change_pivot_field(
        self,
        table: str,
        field: str,
        *,
        caption: str | Unchanged | None = UNCHANGED,
        subtotals: bool | str | Sequence[str] | Unchanged = UNCHANGED,
        subtotals_at: Literal["top", "bottom"] | Unchanged | None = UNCHANGED,
        sort: Literal["ascending", "descending"] | PivotSort | Unchanged | None = UNCHANGED,
        hidden_items: Any = UNCHANGED,
        group: PivotGroup | Unchanged | None = UNCHANGED,
        repeat_labels: bool | Unchanged = UNCHANGED,
        blank_line: bool | Unchanged = UNCHANGED,
        form: Literal["compact", "outline", "tabular"] | Unchanged | None = UNCHANGED,
        show_items_with_no_data: bool | Unchanged = UNCHANGED,
        number_format: str | int | Unchanged | None = UNCHANGED,
        page_items: Any = UNCHANGED,
        filters: Sequence[PivotFilter] | Unchanged = UNCHANGED,
        collapsed_items: Any = UNCHANGED,
        item_captions: Mapping[Item, str] | Unchanged = UNCHANGED,
        item_order: Sequence[Item] | Unchanged = UNCHANGED,
        include_new_items: bool | Unchanged = UNCHANGED,
        page_break: bool | Unchanged = UNCHANGED,
    ) -> str:
        """Change settings of one field of a pivot table (Field Settings, the field's menu).

        Each argument is :class:`PivotField`'s; those left out (:data:`xlcraft.UNCHANGED`) stay. The
        table is computed from the records its cache holds (:meth:`change_pivot_table`)::

            sheet.change_pivot_field("PT", "Region", page_items="East")   # a report filter's item
            sheet.change_pivot_field("PT", "Product", hidden_items=["Pears"])
            sheet.change_pivot_field("PT", "Product", filters=[PivotFilter("label_contains", "a")])

        ``filters`` replaces the field's label, value and date filters, as the object model's
        ``PivotFilters`` sets them (capture ``pivot_set_filters``, both platforms); ``[]`` clears
        them. A field takes a label or a date filter and a value filter beside it. On a field of
        grouped dates, a date filter filters the dates, whichever of their fields it is given to,
        and the dates' own field may be named though it is not on the table.

        Args:
            table: The pivot table's name, case aside.
            field: The field, by its source column's name or the one grouping gave it.
            caption: As :class:`PivotField`'s, like every argument below.
            subtotals: Likewise.
            subtotals_at: Likewise; ``None`` for the table's.
            sort: Likewise; ``None`` leaves the items in the order they are in.
            hidden_items: Likewise: these are hidden, and any other shown.
            group: How its items are grouped (Group Selection), or ``None`` to ungroup them, for a
                field of the source (``"Date"``, though the table shows ``"Months (Date)"``). A
                grouping belongs to the copy of the source data (the pivot cache): **every pivot
                table that shares the copy changes with this one**, as in Excel, and a notice names
                them (``pivot.shared``). This table has the periods of dates in the dates' place,
                and groups made by hand just before their field; another with the dates on its rows
                or columns gets the periods before them, and one with them elsewhere does not show
                them (xlio's capture ``pivot_regroup``, Windows). The other settings given go to the
                finest period. Numbers grouped or ungrouped lose their items' names, the hidden
                items and the table's formats that name them, in every table (notice
                ``pivot.lost``). A slicer on a field of groups leaves with it, and one on numbers
                grouped or ungrouped shows every item again, as in Excel (the same notice). A field
                grouped otherwise is ungrouped first, but for numbers.
            repeat_labels: Likewise.
            blank_line: Likewise.
            form: Likewise; ``None`` for the table's.
            show_items_with_no_data: Likewise.
            number_format: Likewise.
            page_items: Likewise; ``None`` shows all.
            filters: Likewise.
            collapsed_items: Likewise.
            item_captions: Likewise: an item not named goes by its own name again.
            item_order: Likewise; it takes a sort away.
            include_new_items: Likewise.
            page_break: Likewise.

        Returns:
            The table's range now.

        Raises:
            KeyError: The sheet has no pivot table of that name.
            ValueError: A field the table does not show, or an item, a value or a function it has
                not; filters on a report filter, or report filter items elsewhere; a group's bound
                or a filter's date with a time zone.
            RefusedError: ``pivot.filter``: a filter Excel refuses: a second label or date filter,
                or a second value filter; a label filter on a field of dates, or grouped by periods
                or ranges; a date filter on a field without dates. ``protection.sheet``.
            UnsupportedError: ``pivot.filter``: a filter no capture
                settles, a Top 10 sum below 0 (Excel saves a file it does not open), or a date
                filter beside the field's timeline; what :meth:`change_pivot_table` refuses. Nothing
                is changed.
        """
        given = {
            k: v for k, v in (
                ("caption", caption), ("subtotals", subtotals), ("subtotals_at", subtotals_at),
                ("sort", sort), ("hidden_items", hidden_items), ("group", group),
                ("repeat_labels", repeat_labels), ("blank_line", blank_line), ("form", form),
                ("show_items_with_no_data", show_items_with_no_data),
                ("number_format", number_format), ("page_items", page_items),
                ("filters", filters), ("collapsed_items", collapsed_items),
                ("item_captions", item_captions), ("item_order", item_order),
                ("include_new_items", include_new_items), ("page_break", page_break),
            ) if v is not UNCHANGED
        }  # fmt: skip
        if "item_order" in given:
            given.setdefault("sort", None)
        return self._changed_pivot(
            table, lambda view: _pivot_change.field_settings(view, field, given)
        )

    def change_pivot_value(
        self,
        table: str,
        value: str,
        *,
        field: str | Unchanged = UNCHANGED,
        function: pivot.SummaryFunction | Unchanged = UNCHANGED,
        show_as: pivot.ShowAs | Unchanged = UNCHANGED,
        base_field: str | Unchanged | None = UNCHANGED,
        base_item: Any = UNCHANGED,
        name: str | Unchanged | None = UNCHANGED,
        number_format: str | int | Unchanged | None = UNCHANGED,
    ) -> str:
        """Change settings of one value field of a pivot table (Value Field Settings).

        Each argument is :class:`PivotValue`'s; those left out (:data:`xlcraft.UNCHANGED`) stay. As
        in Excel, a name it gave follows the function (``Sum of Amount`` becomes ``Average of
        Amount``), and a value shown as a percentage takes ``0.00%`` (xlio's capture
        ``pivot_changes``). The table is computed from the records its cache holds
        (:meth:`change_pivot_table`)::

            sheet.change_pivot_value("PT", "Sum of Amount", function="average")

        Args:
            table: The pivot table's name, case aside.
            value: The value field, by the name the table shows.
            field: As :class:`PivotValue`'s, like every argument below.
            function: Likewise.
            show_as: Likewise.
            base_field: Likewise.
            base_item: Likewise.
            name: Likewise; ``None`` for the name Excel gives.
            number_format: Likewise; ``None`` for the one Excel gives.

        Returns:
            The table's range now.

        Raises:
            KeyError: The sheet has no pivot table of that name.
            ValueError: A value field the table has not, or a field, an item or a function unknown.
            UnsupportedError: What :meth:`change_pivot_table` refuses. Nothing is changed.
        """
        given = {
            k: v for k, v in (
                ("field", field), ("function", function), ("show_as", show_as),
                ("base_field", base_field), ("base_item", base_item), ("name", name),
                ("number_format", number_format),
            ) if v is not UNCHANGED
        }  # fmt: skip
        return self._changed_pivot(
            table, lambda view: _pivot_change.value_settings(view, value, given)
        )

    def set_calculated_field(
        self, table: str, name: str, formula: str, *, add_to_values: bool = True
    ) -> str:
        """Add a calculated field to a pivot table, or change its formula.

        Route: PivotTable Analyze > Fields, Items, & Sets > Calculated Field, Add or Modify (xlio's
        capture ``pivot_calc_edits``, Windows). The field belongs to the pivot cache: every pivot
        table on it gains it, or is computed anew with the new formula. All are computed over the
        records the cache holds, as of the last refresh, not the source's cells changed since.

        Args:
            table: The pivot table's name.
            name: The field's name; one a calculated field has (case aside) changes that one, in
                its place.
            formula: Its formula over the fields' sums, with or without a leading ``=``
                (``"=Amount/Units"``).
            add_to_values: Put a new field among this table's values too, last (``Sum of Price``),
                as the dialog does; with two values or more Σ Values goes last on the columns,
                unless it is on an axis. A change never adds it again.

        Returns:
            The table's range now.

        Raises:
            KeyError: The sheet has no pivot table of that name (case aside).
            ValueError: No name or no formula, or a name another field has.
            RefusedError: ``pivot.calculated``: a formula that names no field, or the field itself
                (capture ``pivot_solve_order``: Excel refuses it); ``protection.sheet``: the sheet
                of a pivot table on the cache is protected.
            UnsupportedError: What :meth:`refresh_pivot` refuses of a table on the cache; a
                formula xlrecalc does not compute (``pivot.calculated``). Nothing is changed.
        """
        return _pivot_calculated.set_field(
            self._workbook, self._name, table, name, formula, add_to_values
        )

    def delete_calculated_field(self, table: str, name: str) -> str:
        """Delete a calculated field of a pivot table, as the dialog's Delete does.

        It leaves every pivot table on the cache, with the values that summarize it (xlio's capture
        ``pivot_calc_edits``, Windows).

        Returns:
            The table's range now.

        Raises:
            KeyError: The sheet has no pivot table of that name.
            ValueError: The table has no calculated field of that name.
            RefusedError: As :meth:`set_calculated_field`.
            UnsupportedError: ``pivot.calculated``: another calculated field's formula names it
                (Excel rewrites that formula to ``#NAME?``, not written yet), and what no capture
                settles: a table it leaves without values, or one filtered or sorted by values; as
                :meth:`set_calculated_field`.
        """
        return _pivot_calculated.delete_field(self._workbook, self._name, table, name)

    def set_calculated_item(self, table: str, field: str, name: str, formula: str) -> str:
        """Add a calculated item to a pivot table's field, or change its formula.

        Route: PivotTable Analyze > Fields, Items, & Sets > Calculated Item, Add or Modify (xlio's
        capture ``pivot_calc_edits``, Windows). The item belongs to the pivot cache: every pivot
        table on it gains it, after the field's items (where its name sorts, in a sorted field),
        last in the solve order; a slicer on the field that leaves items out leaves it out too.
        The tables are computed over the records the cache holds, as :meth:`set_calculated_field`'s.

        Args:
            table: The pivot table's name.
            field: The row or column field it is an item of, by its source column's name.
            name: The item's name; one a calculated item of the field has (case aside) changes
                that one, in its place.
            formula: Its formula (:class:`CalculatedItem`).

        Returns:
            The table's range now.

        Raises:
            KeyError: The sheet has no pivot table of that name (case aside).
            ValueError: The table has no such field, no name or no formula, or a name another item
                of the field has.
            RefusedError: As :meth:`set_calculated_field`.
            UnsupportedError: ``pivot.calculated``: a table on the cache with what Excel refuses
                beside calculated items (a value by average, standard deviation or variance, two
                values of one field, subtotals by function, the field a report filter), with the
                field on no axis or grouped; a formula naming no item, or one Excel does not open.
                Nothing is changed.
        """
        return _pivot_calculated.set_item(self._workbook, self._name, table, field, name, formula)

    def delete_calculated_item(self, table: str, field: str, name: str) -> str:
        """Delete a calculated item of a pivot table's field, as the dialog's Delete does.

        It leaves every pivot table on the cache (xlio's capture ``pivot_calc_edits``, Windows).

        Returns:
            The table's range now.

        Raises:
            KeyError: The sheet has no pivot table of that name.
            ValueError: The table has no such field, or the field no calculated item of that name.
            RefusedError: As :meth:`set_calculated_field`.
            UnsupportedError: ``pivot.calculated``: another calculated item's formula names it; as
                :meth:`set_calculated_item`.
        """
        return _pivot_calculated.delete_item(self._workbook, self._name, table, field, name)

    def set_solve_order(self, table: str, items: Sequence[tuple[str, str]]) -> str:
        """Set the order in which a pivot table's calculated items are computed.

        Route: PivotTable Analyze > Fields, Items, & Sets > Solve Order. Where the items of two
        fields meet in a cell, the later one's formula gives its value (xlrecalc's captures
        ``pivot_citem`` and ``pivot_citem_build``, both platforms). The order is the pivot cache's,
        and so every table's on it.

        Args:
            table: The pivot table's name.
            items: Every calculated item, as ``(field, name)``, in the new order.

        Returns:
            The table's range now.

        Raises:
            KeyError: The sheet has no pivot table of that name.
            ValueError: A calculated item missing, named twice or unknown.
            RefusedError, UnsupportedError: As :meth:`set_calculated_item`.
        """
        return _pivot_calculated.set_order(self._workbook, self._name, table, items)

    def set_tab_color(self, color: Color | None) -> None:
        """Set the tab's color (``"#RRGGBB"`` or a :class:`ThemeColor`); ``None`` removes it.

        Route: the object model's ``Tab.Color``; the tab's Tab Color menu is not captured apart.
        """
        if isinstance(color, ThemeColor):
            spec: str | xlio.Color | None = xlio.Color(theme=color.index, tint=color.tint)
        elif isinstance(color, str):
            spec = color.removeprefix("#").upper()
        elif color is None:
            spec = None
        else:
            raise TypeError(f"not a color: {color!r}")
        self._xlio().set_tab_color(spec)
        self._workbook._edited()

    # Structure -------------------------------------------------------------------------------

    def insert_rows(self, at: Line, count: int = 1) -> None:
        """Insert ``count`` rows before row ``at`` (``8`` or ``"8"``), as Excel's Insert does.

        Route: Insert > Rows (Edit > Delete... for a deletion) with whole rows selected, and
        the object model's ``Range.Insert``, which give the same results (captures
        ``structure_accept`` and ``structure_ui``, both platforms; on Windows by the Home tab's
        Insert and Delete).

        Every reference Excel moves is moved as Excel moves it: formulas on every sheet,
        defined names, merges, conditional formats, data validation and tables; formulas are
        recomputed at the next read or save. xlcraft's own records of the sheet (typed formulas,
        refits waiting for the save) move with their cells. An inserted row takes the height
        of the row above it, as in Excel.

        Raises:
            RefusedError: Excel refuses it: through a legacy array (``rows.legacy_array``), a
                cell pushed off the sheet (``rows.off_grid``), through a pivot table
                (``rows.pivot_table``).
            UnsupportedError: The workbook holds a part the edit would have to move that xlcraft
                does not move yet (``structure.slicer``, ``structure.query_table``,
                ``structure.custom_views`` and others): nothing is changed.
            ValueError: Not one row, or ``count`` not a whole number from 1.
        """
        self._guard("insert_rows")
        self._edit_lines(True, at, count, insert=True)

    def delete_rows(self, at: Line, count: int = 1) -> None:
        """Delete ``count`` rows from row ``at``, as Excel's Delete does.

        Route: Insert > Rows (Edit > Delete... for a deletion) with whole rows selected, and
        the object model's ``Range.Delete``, which give the same results (captures
        ``structure_accept`` and ``structure_ui``, both platforms; on Windows by the Home tab's
        Insert and Delete).

        Every reference Excel moves is moved as Excel moves it: formulas on every sheet,
        defined names, merges, conditional formats, data validation and tables; formulas are
        recomputed at the next read or save. xlcraft's own records of the sheet (typed formulas,
        refits waiting for the save) move with their cells.

        A formula that reads only cells deleted loses them for good: ``#REF!`` stands there, as in
        Excel, where a person would see it and press Undo. The notice ``references.lost`` counts
        what this call broke, on every sheet: formulas (``cells`` names them, with their sheets),
        defined names, charts whose series read the cells, conditional formats, data validations,
        sparklines, and pivot tables whose whole source went. What already held ``#REF!``
        is not counted, nor what was deleted with the cells.

        A pivot table the deletion takes whole, its report filters too, is removed as Excel removes
        it (capture ``pivot_whole``, both platforms; :meth:`delete_pivot_table`), with the notice
        ``pivot.lost``.

        Raises:
            RefusedError: Excel refuses it or makes no change: through part of a legacy array
                (``rows.legacy_array``; Excel for Windows raises an error there, Excel for Mac
                makes no change and raises none, xlcraft refuses on both), through part of a
                pivot table (``rows.pivot_table``), through a table's header row but not the whole
                table
                (``rows.table_header``; again Excel for Windows raises an error and Excel for Mac
                makes no change and raises none).
            UnsupportedError: The workbook holds a part the edit would have to move that xlcraft
                does not move yet (``structure.slicer``, ``structure.query_table``,
                ``structure.custom_views`` and others): nothing is changed.
            ValueError: Not one row, or ``count`` not a whole number from 1.
        """
        self._guard_lines("delete_rows", at, count)
        self._edit_lines(True, at, count, insert=False)

    def insert_columns(self, at: Line, count: int = 1) -> None:
        """Insert ``count`` columns before column ``at`` (``"C"`` or ``3``), as Excel does.

        Route: Insert > Columns (Edit > Delete... for a deletion) with whole columns selected, and
        the object model's ``Range.Insert``, which give the same results (captures
        ``structure_accept`` and ``structure_ui``, both platforms; on Windows by the Home tab's
        Insert and Delete).

        Every reference Excel moves is moved as Excel moves it: formulas on every sheet,
        defined names, merges, conditional formats, data validation and tables; formulas are
        recomputed at the next read or save. xlcraft's own records of the sheet (typed formulas,
        refits waiting for the save) move with their cells.

        The new columns take the format and the width of the column at their left, and its cells'
        formats; before column A, none (capture ``insert_formats``, both platforms).

        Raises:
            RefusedError: Excel refuses it: ``columns.legacy_array``, ``columns.off_grid``,
                ``columns.pivot_table``, as for :meth:`insert_rows`.
            UnsupportedError: The workbook holds a part the edit would have to move that xlcraft
                does not move yet (``structure.slicer``, ``structure.query_table``,
                ``structure.custom_views`` and others): nothing is changed.
            ValueError: Not one column, or ``count`` not a whole number from 1.
        """
        self._guard("insert_columns")
        self._edit_lines(False, at, count, insert=True)

    def delete_columns(self, at: Line, count: int = 1) -> None:
        """Delete ``count`` columns from column ``at``, as Excel's Delete does.

        Route: Insert > Columns (Edit > Delete... for a deletion) with whole columns selected, and
        the object model's ``Range.Delete``, which give the same results (captures
        ``structure_accept`` and ``structure_ui``, both platforms; on Windows by the Home tab's
        Insert and Delete).

        Every reference Excel moves is moved as Excel moves it: formulas on every sheet,
        defined names, merges, conditional formats, data validation and tables; formulas are
        recomputed at the next read or save. xlcraft's own records of the sheet (typed formulas,
        refits waiting for the save) move with their cells.

        A formula that reads only cells deleted loses them for good: ``#REF!`` stands there, as in
        Excel, where a person would see it and press Undo. The notice ``references.lost`` counts
        what this call broke, on every sheet: formulas (``cells`` names them, with their sheets),
        defined names, charts whose series read the cells, conditional formats, data validations,
        sparklines, and pivot tables whose whole source went. What already held ``#REF!``
        is not counted, nor what was deleted with the cells.

        A pivot table the deletion takes whole, its report filters too, is removed as Excel removes
        it (capture ``pivot_whole``, both platforms; :meth:`delete_pivot_table`), with the notice
        ``pivot.lost``.

        Raises:
            RefusedError: ``columns.legacy_array``, ``columns.pivot_table``, as for
                :meth:`delete_rows`.
            UnsupportedError: The workbook holds a part the edit would have to move that xlcraft
                does not move yet (``structure.slicer``, ``structure.query_table``,
                ``structure.custom_views`` and others): nothing is changed.
            ValueError: Not one column, or ``count`` not a whole number from 1.
        """
        self._guard_lines("delete_columns", at, count)
        self._edit_lines(False, at, count, insert=False)

    def insert_cells(self, range: str, *, shift: Literal["down", "right"]) -> None:
        """Insert cells into ``range``, shifting the cells there ``"down"`` or ``"right"``.

        As the object model's ``Range.Insert`` with a shift makes it, on the range as given
        (captures ``structure_accept`` and ``structure_more``, both platforms): a merge the shift
        cuts is unmerged. A person who selects a merged cell selects the whole merge, and Insert
        Cells then moves it whole, asking nothing (capture ``overwrites_5``): give the merge's
        whole range for that. Whole rows or columns go through :meth:`insert_rows` and
        :meth:`insert_columns`. References move as for :meth:`insert_rows`, and rows whose cells
        moved refit, as in Excel. The new cells take the formats of those above (shifted down) or
        at their left (shifted right), as Excel gives them (capture ``insert_formats``).

        Inside a table, the cells insert table rows (shifted down), as Insert Table Rows Above
        does, or table columns (shifted right), as Insert Table Columns to the Left does on
        Windows, the range's rows or columns giving the count (xlrecalc's captures
        ``structure_tables`` and ``structure_table_commands``); the table's rows move right
        with the columns, the rest of the sheet stays.

        Raises:
            RefusedError: Excel refuses it: ``cells.legacy_array``, ``cells.off_grid``,
                ``cells.table`` (cells starting before a table, or crossing its header or its last
                data row; cells starting inside a table and running past its last column, shifted
                right, insert table columns and the table grows).
            UnsupportedError: The workbook holds a part the edit would have to move that xlcraft
                does not move yet (``structure.slicer``, ``structure.query_table``,
                ``structure.custom_views`` and others): nothing is changed.
            ValueError: Not a range, whole rows or columns, or ``shift`` not one of the two.
        """
        self._guard("sheet", range)
        self._edit_cells(range, shift, insert=True)

    def delete_cells(self, range: str, *, shift: Literal["up", "left"]) -> None:
        """Delete the cells of ``range``, shifting the cells after them ``"up"`` or ``"left"``.

        As the object model's ``Range.Delete`` with a shift makes it, on the range as given
        (captures ``structure_accept`` and ``structure_more``, both platforms): a merge the shift
        cuts is unmerged. A person who selects a merged cell selects the whole merge, and Delete
        Cells then takes it whole, asking nothing (capture ``overwrites_5``): give the merge's
        whole range for that. Whole rows or columns go through :meth:`delete_rows` and
        :meth:`delete_columns`. References to deleted cells become ``#REF!``, and the notice
        ``references.lost`` counts them, as for :meth:`delete_rows`; rows whose cells moved refit.

        Inside a table, the cells delete table rows (shifted up) or table columns (shifted
        left), as Delete Table Rows and Delete Table Columns do, the range giving the count
        (xlrecalc's capture ``structure_tables``).

        A pivot table the cells hold whole is removed, as by :meth:`delete_rows`.

        Raises:
            RefusedError: ``cells.legacy_array`` (as for :meth:`delete_rows`), ``cells.table``
                (cells partly inside a table).
            UnsupportedError: The workbook holds a part the edit would have to move that xlcraft
                does not move yet (``structure.slicer``, ``structure.query_table``,
                ``structure.custom_views`` and others): nothing is changed.
            ValueError: Not a range, whole rows or columns, or ``shift`` not one of the two.
        """
        self._guard("sheet", range)
        self._edit_cells(range, shift, insert=False)

    def copy_range(self, source: str, destination: str) -> None:
        """Copy the cells of ``source`` and paste them at ``destination``, as Excel copies them.

        As the object model's ``Range.Copy`` with a destination makes it, on the ranges as given
        (capture ``copy_accept``, both platforms); Copy and Paste by hand make the same copy of
        the same ranges.

        ``source`` is a range on this sheet (``"A1:D3"``, whole rows ``"3:3"`` or columns
        ``"C:C"``); ``destination`` a cell or a range, on this sheet or another (``"E1"``,
        ``"Other!E1"``, ``"E1:G6"``). A destination a whole multiple of the block's size is
        filled with it; any other size takes it once, at its top-left. A block of several cells
        given one cell as its destination replaces the filled cells it lands on, as Excel's paste
        does without asking (capture ``overwrites_5``), with a notice naming them
        (``copy.replaces_cells``).

        Values, formulas, cell formats, merges, notes, threaded comments, links, conditional
        formats and validation are pasted; formulas' relative references shift as Excel fills
        them (past the grid, ``#REF!``); nothing else moves. Whole rows or columns take the
        source's heights or widths set by hand. The cells written over lose what they held, their
        notes and threads too. A table the block holds whole is copied as a new table, named as
        Excel names the copy, the formulas copied with it naming the copy. Cells pasted onto a
        table's header or body leave the table where it is: a header cell holds the text the
        pasted cell showed, a formula's too, and names its column (``table.header_formula`` for
        a formula), the formulas that name the column following it (captures ``overwrites`` and
        ``overwrites_2``, both platforms). A note or thread goes
        with a new box at its new cell's default place, the source's size kept, as Excel places
        it on the workbook's platform (xlio's captures ``copies`` and ``note_copy``, both
        platforms). A picture, a shape or a chart is copied with the block where the block reaches
        to within one cell of each of its edges, unless it is fixed to the sheet (xlio's captures
        ``drawing_move`` and ``chart_copy_edges``, both platforms). A chart copied reads the cells
        the original reads, copied with it or not (capture ``chart_copy``, both platforms), and
        keeps its name, but for Excel's own (``Chart 1``), numbered anew: two charts of the sheet
        can then have one name, told apart by giving the chart itself, from
        :attr:`Workbook.charts`.

        Raises:
            KeyError: No such destination sheet.
            RefusedError: Excel refuses it: ``range.merged`` (onto part of a merge),
                ``range.legacy_array`` (onto part of an array formula), ``range.pivot_table``
                (onto a pivot table's cells; over a whole one Excel pastes, and the table goes:
                :meth:`delete_pivot_table` first), ``range.off_grid`` (past
                the last row or column), ``copy.table_repeated`` (a block holding a table pasted
                onto several of its sizes: capture ``table_copy_repeat``, both platforms),
                ``table.column_long`` (a text over 255 characters onto a table's header, which
                Excel cuts: capture ``overwrites_7``).
            UnsupportedError: The paste makes a part xlcraft does not write yet: nothing is
                changed. ``copy.table_growth`` (a paste reaching the row below a table or the
                column after it, or its totals row: not captured),
                ``copy.threaded_comments`` (a thread pasted onto its own block),
                ``copy.hyperlink``, ``copy.drawing`` (a slicer or timeline, a chart of
                Excel 2016's newer kinds, one in a group of shapes or with shapes drawn
                in it, or a drawing not spelled as Excel spells it), ``copy.conditional_format``.
            ValueError: Not a range, or several areas.
        """
        self._paste("copy", source, destination)

    def move_range(self, source: str, destination: str, *, replace: bool = False) -> None:
        """Move the cells of ``source`` to ``destination``, as Excel cuts and pastes them.

        As the object model's ``Range.Cut`` with a destination makes it, on the ranges as given
        (capture ``copy_accept``, both platforms): the block lands once, at the destination's
        top-left, and a merge it lands on is unmerged. ``source`` and ``destination`` as for
        :meth:`copy_range`. References to the moved cells follow them, on every sheet, in names
        and in charts; formulas moved keep their targets. The source cells are left empty.
        A picture, a shape or a chart moves with the block where the block reaches to within one
        cell of each of its edges, unless it is fixed to the sheet (captures ``drawing_cut`` and, to
        another sheet, xlio's ``drawing_move``, both platforms).

        Cells that hold a value or a formula where the block lands, its own cells aside, are
        replaced with ``replace=True`` alone. Their values go, and the formulas that read them
        show ``#REF!`` from then on, counted by the notice ``references.lost``
        (:meth:`delete_rows`). Excel asks before it replaces them when the cells are dragged there
        ("There's already data here. Do you want to replace it?", capture ``overwrites``) and not
        at a cut and paste: a script has no Undo, so here the default is to refuse.

        What else is in the way follows Excel, ``replace`` or not (capture ``overwrites``, Windows):
        a cell's note, comment, link and format go, and a merge is unmerged; a validation or a
        conditional format there stays, and applies to the cells moved onto it. A table there stays,
        its header cells naming its columns, as for :meth:`copy_range`; a header cell moved away
        leaves its column named as an emptied one, ``Column1`` or the next number free, the formulas
        that name the column following it (capture ``overwrites_8``, both platforms); a move onto
        the row below it, the column after it or its totals row is not made, and nothing changes
        (``copy.table_growth``: not captured).

        Whole rows or columns moved on their sheet take their heights or widths, hiding, formats and
        outline levels along, replacing the destination's, and the lines they leave go back to the
        sheet's defaults (capture ``line_sizes``, both platforms).

        Raises:
            KeyError: No such destination sheet.
            RefusedError: ``move.replaces_cells``: filled cells where the block lands, without
                ``replace=True`` (``cells`` names them). ``range.legacy_array`` (moving, or onto,
                part of an array formula), ``range.pivot_table`` (moving, or onto, a pivot table's
                cells; :meth:`change_pivot_table` moves one), ``range.merged`` (moving part of a
                merge), ``range.off_grid``.
            UnsupportedError: As for :meth:`copy_range`; ``copy.line_sizes`` (whole rows or
                columns with sizes or formats of their own moved onto lines they overlap, or
                to another sheet: not captured); ``structure.<part>`` for a part
                naming the sheet that xlcraft does not rewrite yet (a form control, a slicer):
                nothing is changed.
            ValueError: Not a range, or several areas.
        """
        self._paste("move", source, destination, replace=replace)

    def _paste(self, kind: str, source: str, destination: str, *, replace: bool = True) -> None:
        for given in (source, destination):
            if not isinstance(given, str):
                raise ValueError(f"not a range: {given!r}")
            if "," in given:
                raise ValueError(f"several areas: {given!r}")
        named, cells = split_sheet(source)
        if named is not None and named.casefold() != self._name.casefold():
            raise ValueError(f"{source!r} is not on the sheet {self._name!r}")
        box = area(cells)
        to_name, to_cells = split_sheet(destination)
        target_sheet = self if to_name is None else self._workbook[to_name]
        target = area(to_cells)
        down, across = box[2] - box[0] + 1, box[3] - box[1] + 1
        tiled = (target[2] - target[0] + 1) % down == 0 and (
            target[3] - target[1] + 1
        ) % across == 0
        if kind == "move" or not tiled:  # the block once
            last = min(target[0] + down - 1, MAX_ROW), min(target[1] + across - 1, MAX_COLUMN)
            target = (*target[:2], *last)
        if kind == "move":
            self._guard_cells(box=box)
        target_sheet._guard_cells(
            box=target, held=kind == "copy" or target_sheet is not self, whole_pivots=True
        )
        if kind == "move" and target_sheet is self:
            target_sheet._refuse_held(target, but=box, whole_pivots=True)
        if not replace:
            target_sheet._refuse_filled(box, target, moved_here=target_sheet is self)
        grown = kind == "copy" and ":" not in to_cells and (down, across) != (1, 1)
        replaced = (
            target_sheet._filled(box, target, moved_here=target_sheet is self) if grown else []
        )
        heads = [at for at in target_sheet._held().headers if _held.meets((*at, *at), target)]
        for head in heads:  # the text of the block's cell landing on a header
            r, c = (head[0] - target[0]) % down + box[0], (head[1] - target[1]) % across + box[1]
            target_sheet._refuse_long_headers([(head, self.texts(address(r, c))[0][0])])
        target_sheet._remove_pivots(target, "the cells pasted over it")  # Excel removes it first
        target_sheet._free_spills(target)
        self._workbook._paste(kind, self._name, box, target_sheet._name, target)
        if replaced:
            at = f"{address(*target[:2])}:{address(*target[2:])}"
            self._workbook._notice(
                Notice(
                    "copy.replaces_cells", "changed",
                    f"the copy given the one cell {to_cells} as its destination took {at}, and "
                    f"replaced {len(replaced)} filled cell(s) there, {address(*replaced[0])} "
                    "first, as Excel's paste does without asking: give the whole destination to "
                    "see it",
                    sheet=target_sheet._name, cells=tuple(address(*c) for c in replaced[:1000]),
                    count=len(replaced), context={"destination": at},
                )
            )  # fmt: skip

    def _filled(
        self,
        box: tuple[int, int, int, int],
        target: tuple[int, int, int, int],
        *,
        moved_here: bool,
    ) -> list[tuple[int, int]]:
        """This sheet's filled cells in ``target``, those of the block ``box`` itself aside."""
        r1, c1, r2, c2 = target
        _, data = self._workbook._engine_snapshot()
        with _reading.shared(data) as book:
            return [
                (c.row, c.column)
                for c in book.sheet(self._name).cells(f"{address(r1, c1)}:{address(r2, c2)}")
                if (c.value is not None or c.formula is not None)
                and not (moved_here and box[0] <= c.row <= box[2] and box[1] <= c.column <= box[3])
            ]

    def _refuse_filled(
        self,
        box: tuple[int, int, int, int],
        target: tuple[int, int, int, int],
        *,
        moved_here: bool,
    ) -> None:
        """Refuse cells of ``box`` moved onto this sheet's filled cells, the block's own aside."""
        filled = self._filled(box, target, moved_here=moved_here)
        if filled:
            raise RefusedError(
                "move.replaces_cells",
                f"the move would replace {len(filled)} filled cell(s), {address(*filled[0])} "
                "first; pass replace=True to move anyway, as Excel does when asked",
                sheet=self._name,
                cells=tuple(address(*at) for at in filled[:1000]),
            )

    def sort_range(
        self,
        range: str,
        keys: Sequence[str | int | SortKey],
        *,
        header: bool = False,
        case_sensitive: bool = False,
        by_columns: bool = False,
    ) -> None:
        """Sort the range's rows (or columns) by keys, as Data > Sort sorts them.

        As the object model's ``Worksheet.Sort`` with these keys makes it, and the Sort dialog
        with the same choices (captures ``sort_order``, xlrecalc's, ``sort_moves``, ``sort_more``
        and ``sort_state``, both platforms). Values order as Excel's sort orders them on the
        workbook's platform: numbers, then text (case aside unless ``case_sensitive``), then
        FALSE and TRUE, then errors, which all tie; blanks last whichever way; tied rows keep
        their order. Each cell goes with its row: its formula re-anchored as a copy re-anchors
        it (a relative row follows the row, an absolute one stays), its format, note, threaded
        comment and a link over cells of its row alone; formulas outside the range, references
        into it, conditional formats, validations and a link over rows the sort parts stay. The
        sheet records the sort (``sortState``), as Excel does. The range is sorted as given: where
        the column (row, with ``by_columns``) just beside it holds data, Excel's Data > Sort asks
        whether to expand the selection (capture ``overwrites_5``), and a notice names that line
        (``sort.neighbor``), which keeps its order.

        Args:
            range: The cells sorted (``"A1:D20"``), the header row included with ``header``.
            keys: The keys, first first: a column letter or number (``"B"``, ``2``), or a
                :class:`SortKey` (descending, a custom list, a color or icon); with
                ``by_columns``, row numbers.
                Columns of the sheet inside the range, never a header's text.
            header: The range's first row (first column with ``by_columns``) is a header,
                which stays where it is. An argument here: Excel's dialog guesses it.
            case_sensitive: Data > Sort's "Case sensitive": lowercase before uppercase among
                texts otherwise equal.
            by_columns: Sort the range's columns left to right by key rows, instead of its rows.

        Raises:
            ValueError: Not a range, no keys, or a key outside the range.
            RefusedError: ``sort.merged`` (the range holds part of a merge), ``sort.array``
                (part of an array formula), as Excel refuses them; ``protection.locked``.
            UnsupportedError: ``sort.color_key`` (a key by a theme color, a color or icon
                key by columns or in a table's body, an icon set xlcraft does not evaluate:
                not captured), ``sort.table``
                (part of a table: Excel sorts a table's whole body, which ``sort_range`` sorts
                as a person's sort of the table does, writing the table's own sort state:
                capture ``table_sort``),
                ``sort.table_partial`` (a range partly inside a table), ``sort.pivot_table`` (a
                range meeting a pivot table): nothing is changed.
        """
        named, cells = split_sheet(range)
        if named is not None and named.casefold() != self._name.casefold():
            raise ValueError(f"{range!r} is not on the sheet {self._name!r}")
        r1, c1, r2, c2 = area(cells)
        given = [k if isinstance(k, SortKey) else SortKey(k) for k in keys]
        if not given:
            raise ValueError("give at least one key")
        lines = [key_line(k, by_columns) for k in given]
        low, high = (r1, r2) if by_columns else (c1, c2)
        for k, line in zip(given, lines, strict=True):
            if not low <= line <= high:
                raise ValueError(f"the key {k.column!r} is outside {range!r}")

        def refuse(why: str) -> UnsupportedError:
            return UnsupportedError("sort.color_key", f"{why}: nothing was changed",
                                    sheet=self._name, cells=(range,))  # fmt: skip

        for k in given:
            if k.by != "values" and by_columns:
                raise refuse("a key by color or icon in a sort by columns is not captured")
            if isinstance(k.color, ThemeColor):
                raise refuse("a theme color as a sort key is not captured")
        self._guard_cells(range_of=cells)
        first = (c1 if by_columns else r1) + (1 if header else 0)
        last = c2 if by_columns else r2
        box = (r1, first, r2, c2) if by_columns else (first, c1, r2, c2)
        count = last - first + 1
        if count < 1:
            raise ValueError(f"{range!r} has no line to sort below its header")
        shows: dict[SortKey, list[bool]] = {}
        for k, line in zip(given, lines, strict=True):
            if k.by != "values" and k not in shows:
                shows[k] = self._sort_marks(first, last, line, k, refuse)

        def value(index: int, key: SortKey) -> CellValue:
            line = key_line(key, by_columns)
            row, column = (line, first + index) if by_columns else (first + index, line)
            return self.value(address(row, column))

        order = sort_order(
            count, given, value, case_sensitive=case_sensitive, viewer=self._workbook._viewer,
            has=lambda index, key: shows[key][index],
        )  # fmt: skip
        data = self._workbook._rebase()  # the dxfs a color key adds go if the sort is refused
        conditions = []
        for k, line in zip(given, lines, strict=True):
            at = address(line, first) if by_columns else address(first, line)
            custom = ",".join(k.custom_list) if k.custom_list is not None else None
            condition = xlio.SortCondition(ref=at, descending=k.descending, custom_list=custom)
            if k.by == "icon":
                assert k.icon is not None
                condition = dataclasses.replace(
                    condition, sort_by="icon", icon_set=k.icon[0], icon_id=k.icon[1] - 1
                )
            elif k.by != "values":
                condition = dataclasses.replace(
                    condition, sort_by="cellColor" if k.by == "cell_color" else "fontColor",
                    dxf_id=self._add_dxf(self._sort_dxf(k)),
                )  # fmt: skip
            conditions.append(condition)
        state = xlio.SortState(
            ref=address(box[0], box[1]) + ":" + address(box[2], box[3]),
            conditions=tuple(conditions),
            column_sort=by_columns,
            case_sensitive=case_sensitive,
        )
        try:
            self._workbook._sort(self._name, box, order, by_columns=by_columns, state=state)
        except (UnsupportedError, RefusedError):
            if any(k.by in ("cell_color", "font_color") for k in given):
                self._workbook._reopen(data)
            raise
        self._note_neighbors(box, by_columns)

    def _note_neighbors(self, box: tuple[int, int, int, int], by_columns: bool) -> None:
        """Name a filled line just beside a sorted range, which Excel would ask to sort with it.

        Excel's Data > Sort over part of a list asks whether to expand the selection (Sort Warning,
        capture ``overwrites_5``); a range given is sorted as given, its neighbors kept.
        """
        r1, c1, r2, c2 = box
        if by_columns:
            lines = [r for r in (r1 - 1, r2 + 1) if 1 <= r <= MAX_ROW]
            filled = [
                str(r) for r in lines
                if any(v is not None for v in self.values(f"{address(r, c1)}:{address(r, c2)}")[0])
            ]  # fmt: skip
            kind = "row"
        else:
            lines = [c for c in (c1 - 1, c2 + 1) if 1 <= c <= MAX_COLUMN]
            filled = [
                address(1, c).rstrip("0123456789") for c in lines
                if any(row[0] is not None
                       for row in self.values(f"{address(r1, c)}:{address(r2, c)}"))
            ]  # fmt: skip
            kind = "column"
        if not filled:
            return
        many = len(filled) > 1
        self._workbook._notice(
            Notice(
                "sort.neighbor", "kept",
                f"{kind}{'s' * many} {' and '.join(filled)} beside the sorted range "
                f"{address(r1, c1)}:{address(r2, c2)} hold{'' if many else 's'} data that was not "
                "sorted with it, where Excel asks whether to expand the selection: give a range "
                "that takes it in to keep its lines together",
                sheet=self._name, cells=(f"{address(r1, c1)}:{address(r2, c2)}",),
                count=len(filled), context={"neighbors": " ".join(filled)},
            )
        )  # fmt: skip

    def _sort_marks(
        self, first: int, last: int, column: int, key: SortKey,
        refuse: Callable[[str], UnsupportedError],
    ) -> list[bool]:  # fmt: skip
        """Whether each cell of ``column`` from ``first`` to ``last`` shows the key's color or icon.

        Colors as a color filter reads them; icons as the column's icon set shows them
        (capture ``sort_color``).
        """
        if key.by == "icon":
            assert key.icon is not None
            engine, data = self._workbook._engine_snapshot()
            ref = address(first, column) + ":" + address(last, column)
            values = [row[0] for row in engine.values(self._ref(ref))]
            with _reading.shared(data) as book:
                found = [
                    (cf, rule)
                    for cf in book.sheet(self._name).conditional_formats
                    for rule in cf.rules
                    if rule.type == "iconSet" and rule.icon_set is not None
                    and any(b[1] <= column <= b[3] and b[0] <= last and first <= b[2]
                            for b in (area(part) for part in cf.sqref.split()))
                ]  # fmt: skip
            if not found:
                return [False] * len(values)
            if len(found) > 1:
                raise refuse("two icon sets over a sort key's column are not evaluated")
            cf, rule = found[0]
            assert rule.icon_set is not None
            boxes = [area(part) for part in cf.sqref.split()]
            over = [
                v
                for b in boxes
                for row in engine.values(self._ref(address(b[0], b[1]) + ":" + address(b[2], b[3])))
                for v in row
            ]
            try:
                shown = icons(values, over, rule.icon_set)
            except ValueError as exc:
                raise refuse(f"{exc} is not evaluated") from exc
            want = (key.icon[0], key.icon[1] - 1)
            return [
                rule.icon_set.icon_set == want[0] and icon == want[1]
                and any(b[0] <= first + i <= b[2] and b[1] <= column <= b[3] for b in boxes)
                for i, icon in enumerate(shown)
            ]  # fmt: skip
        try:
            entries = self._filter_entries(first, last, column, True)
        except UnsupportedError as exc:
            raise refuse(f"a color key over colors xlcraft does not evaluate ({exc})") from exc
        assert isinstance(key.color, str)
        rgb = key.color.lstrip("#").upper()
        return [(e.fill if key.by == "cell_color" else e.font) == rgb for e in entries]

    def _sort_dxf(self, key: SortKey) -> xlio.DifferentialFormat:
        """The format a color key refers to, as Excel writes it (capture ``sort_color``).

        A cell color as a solid fill with the color in front of the default background; a font
        color as the Normal style's font in that color, written whole: every flag off
        (``<b val="0"/>`` and the like), no underline, the baseline.
        """
        assert isinstance(key.color, str)
        color = xlio.Color(rgb="FF" + key.color.lstrip("#").upper())
        if key.by == "cell_color":
            fill = xlio.PatternFill("solid", foreground=color, background=xlio.Color(indexed=65))
            return xlio.DifferentialFormat(fill=fill)
        _, data = self._workbook._engine_snapshot()
        with _reading.shared(data) as book:
            styles = book.styles
            normal = next((s for s in styles.cell_styles if s.builtin_id == 0), None)
            xf = styles.cell_style_formats[normal.xf_id if normal is not None else 0]
            font = xf.font or xlio.Font("Calibri", 11.0)
        # the font whole, each flag given and off, as Excel writes a font color's format
        whole = xlio.Font(
            font.name, font.size, bold=False, italic=False, underline="none", strike=False,
            color=color, vert_align="baseline", scheme=font.scheme, family=font.family,
            charset=font.charset, outline=False, shadow=False, condense=False, extend=False,
        )  # fmt: skip
        return xlio.DifferentialFormat(font=whole)

    def _after_sort(
        self, box: tuple[int, int, int, int], order: Sequence[int], by_columns: bool
    ) -> None:
        """Move this sheet's own records with the sorted lines.

        A formula typed in the range is the file's from now on (its references re-anchored).
        """
        self._cells = None
        self._formulas = None
        first = box[1] if by_columns else box[0]
        landed = {first + old: first + new for new, old in enumerate(order)}

        def inside(at: tuple[int, int]) -> bool:
            return box[0] <= at[0] <= box[2] and box[1] <= at[1] <= box[3]

        def place(at: tuple[int, int]) -> tuple[int, int]:
            if not inside(at):
                return at
            return (at[0], landed[at[1]]) if by_columns else (landed[at[0]], at[1])

        self.edited = {place(at) for at in self.edited}
        self.marked = {place(at) for at in self.marked}
        self.widen_cells = {place(at) for at in self.widen_cells}
        self.entered = {at: text for at, text in self.entered.items() if not inside(at)}
        self._styled = {place(at): style for at, style in self._styled.items()}
        rows = builtins_range(box[0], box[2] + 1)
        self.fit_rows.update(rows)
        self._note_row_fits(rows)

    def _after_paste(
        self,
        made: structure.Edit,
        kind: str,
        box: tuple[int, int, int, int],
        sheet: str,
        to_sheet: str,
        tiles: list[tuple[int, int, int, int]],
        *,
        here: str,
    ) -> None:
        """Move this sheet's own records after a copy or move.

        Cells written over lose theirs, moved cells take theirs along, rows written to refit.
        """
        self._cells = None
        self._formulas = None
        self.entered = {
            at: "=" + structure.move(text[1:], made, host=self._name, legacy=False)
            for at, text in self.entered.items()
        }
        source, dest = here == sheet, here == to_sheet
        if not (source or dest):
            return

        def inside(b: tuple[int, int, int, int], at: tuple[int, int]) -> bool:
            return b[0] <= at[0] <= b[2] and b[1] <= at[1] <= b[3]

        dr, dc = tiles[0][0] - box[0], tiles[0][1] - box[1]

        def place(at: tuple[int, int]) -> tuple[int, int] | None:
            if kind == "move" and source and inside(box, at):
                return (at[0] + dr, at[1] + dc) if dest else None
            if dest and any(inside(t, at) for t in tiles):
                return None
            return at

        def moved(keys: Iterable[tuple[int, int]]) -> dict[tuple[int, int], tuple[int, int]]:
            got = {at: place(at) for at in keys}
            return {at: new for at, new in got.items() if new is not None}

        self.edited = set(moved(self.edited).values())
        self.marked = set(moved(self.marked).values())
        self.widen_cells = set(moved(self.widen_cells).values())
        self.entered = {new: self.entered[at] for at, new in moved(self.entered).items()}
        self._styled = {new: self._styled[at] for at, new in moved(self._styled).items()}
        merged = set()
        for m in self._merged:
            a, b = place((m[0], m[1])), place((m[2], m[3]))
            if a is not None and b is not None:
                merged.add((*a, *b))
        self._merged = merged
        rows: set[int] = set()
        last = self._layout().last_row
        for block in [*(tiles if dest else []), *([box] if source and kind == "move" else [])]:
            rows.update(builtins_range(block[0], min(block[2], last) + 1))
        self.fit_rows.update(rows)
        self._note_row_fits(rows)

    # Notes, links and objects ----------------------------------------------------------------

    def set_note(self, ref: str, text: str, *, author: str | None = None) -> None:
        """Give a cell a note (Excel's Notes; legacy comments), or replace its note's text.

        Route: the object model's ``Range.AddComment``, as Excel for Windows and Excel for Mac
        write it (xlio's capture ``add_parts``): the text exactly as given, one run in the
        platform's note font, with no "Author:" line (the UI's New Note pre-fills one, text a
        person may keep or delete); its box hidden, placed where Excel places a new note's box
        (``xlformat.note_metrics``: beside the cell, a merged cell's from its area's top and
        right edges).

        Args:
            ref: The cell.
            text: The note's text.
            author: The note's author; ``None`` takes the workbook's ``author=`` (given
                to :func:`xlcraft.open` or :func:`xlcraft.new`), as Excel takes its user name.

        Raises:
            ValueError: Not one cell, or one holding a threaded comment (Excel offers no note
                there).

        A cell that has a note keeps it, its author and its box, and takes the new text, as
        Edit Note does (the object model's ``Range.AddComment`` refuses such a cell instead:
        capture ``notes_accept``, both platforms); ``author`` given names the note's author.
        """
        self._guard("edit_objects", ref)
        row, column = cell_position(ref)
        if not isinstance(text, str):
            raise TypeError(f"a note's text is a str: {text!r}")
        notes, threads = self._notes_and_threads()
        if (row, column) in threads:
            raise ValueError(f"{ref!r} holds a threaded comment: no note can be added there")
        found = self._note_of(row, column) if (row, column) in notes else None
        if found is not None:  # Edit Note: the text changes, its author and box stay
            name = found[0] if author is None else author
            box = found[1]
        else:
            name = self._workbook._author if author is None else author
            box = note_box(self._layout(), row, column)
        self._xlio().set_note(row, column, text, author=name, box=box)
        self._workbook._edited()

    def delete_note(self, ref: str) -> None:
        """Remove a cell's note, as Delete Note does (a threaded comment: :meth:`delete_comment`).

        Raises:
            KeyError: The cell has no note.
            ValueError: Not one cell.
        """
        self._guard("edit_objects", ref)
        row, column = cell_position(ref)
        notes, threads = self._notes_and_threads()
        if (row, column) not in notes or (row, column) in threads:
            raise KeyError(f"{ref!r} has no note")
        self._xlio().clear_notes(row, column, row, column)
        self._workbook._edited()

    def add_comment(self, ref: str, text: str, *, author: str | None = None) -> None:
        """Start a threaded comment on a cell (Excel 365's Comments).

        As Excel writes one (xlio's capture ``add_parts``, Windows): the comment, its author
        listed once among the workbook's persons (the name as display name and user id, no
        account provider), and the placeholder note Excel writes beside it for older versions,
        its box placed as :meth:`set_note` places one. Its time is the clock at the save.

        Args:
            ref: The cell.
            text: The comment's text.
            author: Its author; ``None`` takes the workbook's ``author=``.

        Raises:
            ValueError: Not one cell, no author (neither ``author`` nor the workbook's), or a
                cell holding a note or a threaded comment.
        """
        self._guard_cells(range_of=ref)
        row, column = cell_position(ref)
        if not isinstance(text, str):
            raise TypeError(f"a comment's text is a str: {text!r}")
        name = self._workbook._author if author is None else author
        if not name:
            raise ValueError("a threaded comment needs an author: give author= here or on open")
        notes, threads = self._notes_and_threads()
        if (row, column) in notes or (row, column) in threads:
            raise ValueError(f"{ref!r} already holds a note or a threaded comment")
        self._xlio().add_comment(
            row,
            column,
            text,
            author=name,
            box=note_box(self._layout(), row, column),
            when=self._workbook._when(),
        )
        self._workbook._edited()

    def add_reply(self, ref: str, text: str, *, author: str | None = None) -> None:
        """Reply to the threaded comment on a cell, after its last reply, as Excel's Reply does.

        As Excel writes a reply (xlio's capture ``reply_add``, Windows; the object model's
        ``CommentThreaded.AddReply`` writes the same): a threaded comment in the cell's thread,
        its author listed once among the workbook's persons as :meth:`add_comment` lists one,
        and a ``Reply:`` line in the placeholder note Excel keeps for older versions. Its time
        is the clock at the save.

        Args:
            ref: The cell holding the thread.
            text: The reply's text.
            author: Its author; ``None`` takes the workbook's ``author=``.

        Raises:
            ValueError: Not one cell, no author, or the cell has no threaded comment: nothing
                is changed.
        """
        self._guard_cells(range_of=ref)
        row, column = cell_position(ref)
        if not isinstance(text, str):
            raise TypeError(f"a reply's text is a str: {text!r}")
        name = self._workbook._author if author is None else author
        if not name:
            raise ValueError("a reply needs an author: give author= here or on open")
        _, threads = self._notes_and_threads()
        if (row, column) not in threads:
            raise ValueError(f"{ref!r} has no threaded comment to reply to")
        self._xlio().add_reply(row, column, text, author=name, when=self._workbook._when())
        self._workbook._edited()

    def delete_comment(self, ref: str) -> None:
        """Remove a cell's threaded comment, with its replies, as Delete Comment does.

        Raises:
            KeyError: The cell has no threaded comment.
            ValueError: Not one cell.
        """
        self._guard_cells(range_of=ref)
        row, column = cell_position(ref)
        _, threads = self._notes_and_threads()
        if (row, column) not in threads:
            raise KeyError(f"{ref!r} has no threaded comment")
        self._xlio().clear_notes(row, column, row, column)
        self._workbook._edited()

    def _note_of(self, row: int, column: int) -> tuple[str, xlio.edit.NoteBox] | None:
        """A note's author and box, as its comments part and its notes drawing hold them."""
        package = self._workbook._pkg
        part = package.sheet(self._name).part
        with self._workbook._unshared(package.workbook) as book:
            author = next(
                (c.author or "" for c in book.sheet(self._name).comments
                 if cell_position(c.ref) == (row, column)),
                "",
            )  # fmt: skip
        for _, kind, target, external in package.relationships(part):
            if external or not kind.endswith("/vmlDrawing"):
                continue
            vml = package.read(target).decode("utf-8", "replace")
            for shape in re.findall(r"<v:shape\b.*?</v:shape>", vml, re.S):
                r = re.search(r"<x:Row>(\d+)</x:Row>", shape)
                c = re.search(r"<x:Column>(\d+)</x:Column>", shape)
                if not (r and c and (int(r[1]) + 1, int(c[1]) + 1) == (row, column)):
                    continue
                anchor = re.search(r"<x:Anchor>([^<]*)</x:Anchor>", shape)
                style = re.search(r"style=(?:\"([^\"]*)\"|'([^']*)')", shape)
                text = (style[1] or style[2]) if style else ""
                place = dict(re.findall(r"([\w-]+):\s*([\d.]+)pt", text))
                needed = {"margin-left", "margin-top", "width", "height"}
                if anchor is None or not needed <= set(place):
                    return None
                numbers = tuple(int(n) for n in re.sub(r"\s", "", anchor[1]).split(","))
                if len(numbers) != 8:
                    return None
                return author, xlio.edit.NoteBox(
                    numbers,
                    float(place["margin-left"]), float(place["margin-top"]),
                    float(place["width"]), float(place["height"]),
                )  # fmt: skip
        return None

    def _notes_and_threads(self) -> tuple[Cells, Cells]:
        """The cells holding a note (a thread's placeholder among them), and a thread."""
        with self._workbook._unshared(self._workbook._pkg.workbook) as book:
            sheet = book.sheet(self._name)
            notes = {cell_position(c.ref) for c in sheet.comments}
            threads = {cell_position(c.ref) for c in sheet.threaded_comments}
        return notes, threads

    def set_hyperlink(
        self, ref: str, target: str, *, text: str | None = None, tooltip: str | None = None
    ) -> None:
        """Link the cell to ``target``, as the object model's ``Hyperlinks.Add`` does.

        Route: ``Hyperlinks.Add`` with the anchor, address or sub-address, screen tip and text
        to display (capture ``link_accept``, Windows). ``target`` is a URL, an e-mail address
        (``mailto:``) or a file's path, or ``"#Sheet2!A1"`` (or ``"#Name"``) for a place in
        the workbook. The cell takes Excel's Hyperlink cell style. With ``text``, the cell holds
        it. Without, an empty cell takes the target as its text, and a cell with a value keeps
        it, the link's display text the target, as Excel writes them.

        Raises:
            RefusedError: ``range.pivot_table``: a pivot table's cell, which Excel refuses to link;
                ``range.legacy_array``: ``text`` for part of an array formula, where Excel makes
                the link and leaves the text out (capture ``overwrites``).
            ValueError: Not one cell, an empty target, or a text or tooltip that is not a
                ``str``.
            UnsupportedError: ``link.range``: a link over several cells, not captured.
        """
        self._guard("insert_hyperlinks", ref)
        self._guard_cells(range_of=ref, held=text is not None)
        if not isinstance(target, str) or target in ("", "#"):
            raise ValueError(f"a link's target is a non-empty str: {target!r}")
        for value, what in ((text, "text"), (tooltip, "tooltip")):
            if value is not None and not isinstance(value, str):
                raise ValueError(f"a link's {what} is a str: {value!r}")
        r1, c1, r2, c2 = area(ref)
        if (r1, c1) != (r2, c2):
            raise UnsupportedError(
                "link.range", "a link over several cells is not written yet: nothing was changed",
                sheet=self._name, cells=(ref,),
            )  # fmt: skip
        if any(_held.meets(box, (r1, c1, r1, c1)) for _, box in self._held().pivots):
            self._refuse_held((r1, c1, r1, c1))  # Excel links no cell of a pivot table
        place = target[1:] if target.startswith("#") else None
        shown = place if place is not None else target
        current = self.values(address(r1, c1))[0][0]
        display = None
        if text is not None:
            self.set(address(r1, c1), text)
        elif current is None:
            self.set(address(r1, c1), shown)
            display = place  # a place's text is also its display text (Excel's)
        else:
            display = shown
        base = self._cell_info().get((r1, c1), (0, False))[0]
        style = self._workbook._pkg.styles.style_format(base, "Hyperlink")
        self._xlio().set_style(r1, c1, style)
        self._styled[(r1, c1)] = style
        link = xlio.Hyperlink(
            target=None if place is not None else target, location=place, tooltip=tooltip,
            display=display,
        )  # fmt: skip
        self._xlio().set_hyperlink(r1, c1, r1, c1, link)
        self._workbook._edited()

    def add_table(
        self,
        range: str,
        *,
        name: str | None = None,
        style: str | None = None,
        header: bool = True,
        totals: bool = False,
    ) -> str:
        """Make the range a table, as Excel makes one; returns the table's name.

        As Excel's Create Table (Insert > Table) and the object model's ``ListObjects.Add``
        make it (capture ``table_accept``, both platforms): the range's first row is the header
        row; a number becomes its text; a header cell left empty gets ``Column`` and a number, and
        a name a header before it has (in any case) gets a number after it (``Name2``), each
        written into the cell. One count runs along the row for both: each number is one past
        the last given, from 2 after a name, and one no header has (``a``, ``a``, an empty cell
        give ``a``, ``a2``, ``Column3``; captures ``overwrites_3`` and ``overwrites_7``, both
        platforms). A formula there goes and the text it
        shows stays, since a table's header holds texts alone: Excel asks first ("Formulas or rich
        data types in the header row will be removed and converted to static text. Do you want to
        continue?", capture ``overwrites``), and here the notice ``table.header_formula`` names
        the cells. ``name`` defaults to the first
        ``TableN`` the workbook does not hold, ``style`` to the workbook's default table style.

        With ``header=False``, the range has no header row: Excel moves it down one row, through
        the first empty row below it (a value right below moves with it), and writes
        ``Column1``, ``Column2``, ... in the row it leaves.

        With ``totals``, the table gets a total row below the range, as the Total Row checkbox
        and ``ShowTotals`` make it: ``Total`` in its first column and the sum of the last
        column's visible cells (``SUBTOTAL(109, ...)``) in its last.

        Over cells a formula spills into, the table is made, with a header row (capture
        ``overwrites``, Windows) or without (the cells then moved down a row first; capture
        ``overwrites_9``, both platforms), and the formula shows ``#SPILL!``, and those that read
        it, as in Excel.

        Raises:
            ValueError: Not a range, or a range of one row (no data row).
            RefusedError: ``header=False`` with no empty row below the range (``cells.off_grid``);
                ``range.legacy_array``, an array formula over several cells in the range, which
                Excel allows in no table; ``range.pivot_table``, a pivot table's cells there;
                ``table.column_long``, a header text over 255 characters, which Excel cuts
                (capture ``overwrites_7``): refused, a departure from Excel.
            UnsupportedError: With ``totals``, a row below the range that is
                not empty or a last column that is not all numbers (``table.totals``: not captured).
        """
        return self._add_table(range, name=name, style=style, header=header, totals=totals)

    def _add_table(
        self,
        range: str,
        *,
        name: str | None = None,
        style: str | None = None,
        header: bool = True,
        totals: bool = False,
        data_dxfs: Mapping[int, int] | None = None,
        insert_row: bool = False,
    ) -> str:
        """:meth:`add_table`, with the marks Excel writes on some tables.

        Each column's data format (``dataDxfId``) by its place, and ``insertRow`` (a table whose
        only row is empty).
        """
        self._guard("sheet", range)
        r1, c1, r2, c2 = area(range)
        if r2 <= r1:
            raise ValueError(f"a table needs a header row and a data row: {range!r}")
        self._refuse_held((r1, c1, r2, c2))
        self._refuse_arrays((r1, c1, r2, c2), "a table")
        if totals:
            below = self.values(f"{address(r2 + 1, c1)}:{address(r2 + 1, c2)}")[0]
            column = [
                row[0] for row in self.values(f"{address(r1 + header, c2)}:{address(r2, c2)}")
            ]
            numbers = all(isinstance(v, int | float) and not isinstance(v, bool) for v in column)
            if any(v is not None for v in below) or not numbers:
                raise UnsupportedError(
                    "table.totals", "a total row over cells that are not empty, or summing a "
                    "column that is not all numbers, which xlcraft does not make yet: nothing "
                    "was changed", sheet=self._name,
                )  # fmt: skip
        if not header:
            # Excel moves the range down one row, through the first empty row below it, and
            # writes Column1, Column2, ... above (capture table_accept, both platforms)
            empty = r2 + 1
            while empty <= MAX_ROW and any(
                v is not None for v in self.values(f"{address(empty, c1)}:{address(empty, c2)}")[0]
            ):
                empty += 1
            if empty > MAX_ROW:
                raise RefusedError(
                    "cells.off_grid", "no empty row below the range to move it into",
                    sheet=self._name,
                )  # fmt: skip
            self.move_range(f"{address(r1, c1)}:{address(empty - 1, c2)}", address(r1 + 1, c1))
            self.set_values(
                address(r1, c1), [[f"Column{i}" for i in builtins_range(1, c2 - c1 + 2)]]
            )
            r2 += 1
        last = r2 + 1 if totals else r2
        texts = self.texts(f"{address(r1, c1)}:{address(r1, c2)}")[0]
        if len(longest := max(texts, key=len, default="")) > MAX_COLUMN_NAME:
            raise RefusedError(
                "table.column_long",
                f"a header text of {len(longest)} characters, where a column's name has "
                f"{MAX_COLUMN_NAME} at most: Excel would cut it",
                sheet=self._name, cells=(address(r1, c1 + texts.index(longest)),),
            )  # fmt: skip
        names: list[str] = []
        # an empty header, or one another before it has, takes a number: one count runs along
        # the row, each number one past the last given (from 2 after a text) and none any header
        # has (captures overwrites, overwrites_3 and overwrites_7, both platforms)
        count = 0
        for text in texts:
            if text and text.casefold() not in {x.casefold() for x in names}:
                names.append(text)
                continue
            used = {x.casefold() for x in [*texts, *names]}
            n = count + 1 if not text else max(count + 1, 2)
            while f"{text or 'Column'}{n}".casefold() in used:
                n += 1
            names.append(f"{text or 'Column'}{n}")
            count = n
        # texts alone, as Excel writes them (capture overwrites, both platforms)
        formulas = [
            at for at in sorted(self._formula_cells()) if at[0] == r1 and c1 <= at[1] <= c2
        ]  # fmt: skip
        values = self.values(f"{address(r1, c1)}:{address(r1, c2)}")[0]
        spilled = self._held().spills.meeting((r1, c1, r1, c2))
        for i, (value, chosen) in enumerate(zip(values, names, strict=True)):
            if value != chosen or spilled or (r1, c1 + i) in formulas:
                self.set(address(r1, c1 + i), chosen)
        columns = [
            xlio.TableColumn(
                id=i,
                name=chosen,
                totals_row_function="sum" if totals and i == len(names) else None,
                totals_row_label="Total" if totals and i == 1 else None,
                totals_row_formula=None,
                calculated_formula=None,
                data_dxf_id=(data_dxfs or {}).get(i),
                header_row_dxf_id=None,
                totals_row_dxf_id=None,
            )
            for i, chosen in enumerate(names, 1)
        ]
        made = self._xlio().add_table(
            r1, c1, last, c2, columns=columns, name=name,
            style=None if style is None else xlio.TableStyleInfo(style, False, False, True, False),
            header=True, totals=totals, insert_row=insert_row,
        )  # fmt: skip
        if totals:
            self.set(address(last, c1), "Total")
            # computed by the formula engine at the save, as for any formula written
            formula = f"=SUBTOTAL(109,{made}[{names[-1]}])"
            self._put(last, c2, formula, xlrecalc.file_formula(formula, dynamic=False), {},
                      typed=False)  # fmt: skip
            self._formulas = None
        # the table's part goes in now, where a formula entered next finds it (_fill_column)
        self._workbook._rebase()
        self._mark_box((r1, c1, last, c2))
        self._workbook._edited()
        self._note_header_formulas(made, formulas)
        return made

    def _convert_to_range(self, table_name: str) -> None:
        """:meth:`Workbook.convert_to_range` for a table on this sheet."""
        self._workbook._rebase()
        with self._workbook._unshared(self._workbook._pkg.workbook) as book:
            sheet = book.sheet(self._name)
            table = next(
                (t for t in sheet.tables if t.name.casefold() == str(table_name).casefold()), None
            )
            if table is None:
                raise ValueError(f"no table {table_name!r} on sheet {self._name!r}")
            info = table.style
            style = book.styles.table_style(info.name) if info and info.name else None
            styles_of = {(c.row, c.column): c.style for c in sheet.cells() if c.style}
        own = [table.header_row_dxf_id, table.data_dxf_id, table.totals_row_dxf_id]
        # a calculated column's data format is not drawn into its cells by Convert to Range: they
        # keep their own formats (capture table_convert_calc, both platforms)
        own += [d for c in table.columns
                for d in (None if c.calculated_formula else c.data_dxf_id, c.header_row_dxf_id,
                          c.totals_row_dxf_id)]  # fmt: skip
        if table.table_type != "worksheet" or any(d is not None for d in own):
            raise UnsupportedError(
                "table.convert", f"{table.name} has a kind or formats of its own that xlcraft "
                "does not convert yet: nothing was changed", sheet=self._name,
            )  # fmt: skip
        layout = self._layout()
        r1, c1, r2, c2 = area(table.ref)
        hidden_rows = [r for r, i in layout.rows.items() if i.hidden and r1 <= r <= r2]
        hidden_columns = [c for c, i in layout.columns.items() if i.hidden and c1 <= c <= c2]
        formats = (
            table.cell_formats(style, hidden_rows=hidden_rows, hidden_columns=hidden_columns)
            if style is not None
            else {}
        )
        self._workbook._table_edit(
            structure.Edit.convert_to_range(self._name, table.name), self._name, table.name
        )
        self._mark_box((r1, c1, r2, c2))
        styles = self._workbook._pkg.styles
        writer = self._xlio()
        made: dict[tuple[int, xlio.DifferentialFormat], int] = {}
        for (row, column), dxf in formats.items():
            base = styles_of.get((row, column), 0)
            if (base, dxf) not in made:
                made[(base, dxf)] = styles.table_format(base, dxf)
                self._workbook._note_format(made[(base, dxf)], base, None)
            writer.set_style(row, column, made[(base, dxf)])
            self._styled[(row, column)] = made[(base, dxf)]
        self._workbook._edited()

    def _table_named(self, table_name: str) -> str:
        """The name of the sheet's table ``table_name`` (in any case), as the table spells it."""
        self._workbook._rebase()
        with self._workbook._unshared(self._workbook._pkg.workbook) as book:
            for table in book.sheet(self._name).tables:
                if table.name.casefold() == str(table_name).casefold():
                    return table.name
        raise ValueError(f"no table {table_name!r} on sheet {self._name!r}")

    def _rename_table(self, table_name: str, new_name: str) -> None:
        """:meth:`Workbook.rename_table` for a table on this sheet."""
        actual = self._table_named(table_name)
        edit = structure.Edit.rename_table(self._name, actual, new_name)
        self._workbook._table_edit(edit, self._name, actual)

    def _rename_table_column(self, table_name: str, column: str, new_name: str) -> None:
        """:meth:`Workbook.rename_table_column` for a table on this sheet."""
        actual = self._table_named(table_name)
        edit = structure.Edit.rename_table_column(self._name, actual, column, new_name)
        self._workbook._table_edit(edit, self._name, actual, column=True)

    def add_conditional_format(
        self, range: str, rule: Any, *, position: Literal["first", "last"] = "first"
    ) -> None:
        """Format the range's cells by ``rule`` (from :mod:`xlcraft.cf`), as New Rule does.

        Route: Home > Conditional Formatting > New Rule, the rule chosen, OK (capture
        ``cf_dv_dialogs``). ``position="first"`` puts the rule above the sheet's others, as the
        dialog does; ``"last"`` below them, as the object model does. Formulas and values given
        as text are as typed into the dialog, relative to the range's top-left cell.

        Over the values of one pivot table, every cell of the range one of its values (its totals
        included), the rule is the table's, as the dialog makes one for selected cells (xlio's
        capture ``pivot_conditions_selected``): it stays on those values through the table's
        refreshes and changes, here and in Excel. Excel puts a rule over a group's every line and
        its subtotal on the subtotal alone, and with the values on the rows a rule over a subtotal
        on the group's lines of its data field too; so does this, and where the cells the rule
        applies to are not the range given, a notice names both (``pivot.rule_cells``). A rule
        with a cell off the values (a label, a cell beside, two tables) is the sheet's: a refresh
        or change of the table takes it off the values, as Excel's does, with a notice
        (``pivot.lost``).

        Raises:
            ValueError: Not one range; a value, point or setting the dialog refuses.
            TypeError: Not a rule of :mod:`xlcraft.cf`.

        A rule that formats cells takes the format given (``font=``, ``fill=``, ``border=``,
        ``number_format=``); given none, on the Mac the dialog's first, Light Red Fill with Dark
        Red Text, and on Windows none, as each platform's dialog writes it (capture
        ``cf_dv_dialogs``).
        """
        self._guard("sheet", range)
        r1, c1, r2, c2 = area(range)
        made = conditional(
            rule, address(r1, c1), date1904=self._workbook.date1904,
            platform=_platform_name(self._workbook.platform),
            differential=self._workbook._pkg.styles.differential,
        )  # fmt: skip
        applies = self._xlio().add_conditional_format([(r1, c1, r2, c2)], made, position=position)
        self._workbook._edited()
        if [tuple(b) for b in applies] != [(r1, c1, r2, c2)] and _box_cells(applies) != _box_cells(
            [(r1, c1, r2, c2)]
        ):
            given = _box_text((r1, c1, r2, c2))
            cells = tuple(_box_text(b) for b in applies)
            self._workbook._notice(
                Notice(
                    "pivot.rule_cells", "changed",
                    f"the conditional format over {given} applies to {' '.join(cells)}, the cells "
                    "Excel's New Formatting Rule dialog gives a rule over those values of a pivot "
                    "table",
                    sheet=self._name, cells=cells, count=1,
                    context={"given": given, "applies": " ".join(cells)},
                )
            )  # fmt: skip

    def clear_conditional_formats(self, range: str) -> None:
        """Take the range's cells out of every conditional format, as Clear Rules does.

        Route: Home > Conditional Formatting > Clear Rules > from Selected Cells. A format whose
        ranges empty goes with its rules (xlio's captures ``clear_ops`` and ``clear_cuts``).
        """
        self._guard("sheet", range)
        r1, c1, r2, c2 = area(range)
        self._xlio().clear_conditional_formats(r1, c1, r2, c2)
        self._workbook._edited()

    def add_data_validation(self, range: str, rule: dv.Rule) -> None:
        """Validate the range's cells by ``rule`` (from :mod:`xlcraft.dv`), as Excel's dialog does.

        Route: Data > Data Validation, the rule's settings chosen, OK (capture ``cf_dv_dialogs``).
        Formulas and bounds given as text are as typed into the dialog, relative to the range's
        top-left cell; a formula naming another sheet is written in the sheet's Excel 2010
        extension, as Excel writes it.

        Cells already validated take the new rule as the dialog gives it them (captures
        ``dv_overlap``, both platforms): the range is cut from every rule, a rule it empties
        goes, and the new rule follows the sheet's others. Where the range is a rule's whole
        range, Excel keeps the new rule in the old one's place in the file; xlcraft writes it
        after the others, the cells' validation the same (a known deviation of order).

        Raises:
            ValueError: Not one range; a bound or list Excel's dialog refuses (a value that is
                not a whole number where one is needed, a list's value holding a comma, a
                list longer than 255 characters, a title longer than 32 characters, an input
                message longer than 255 or an error message longer than 225); an operator that
                takes another count of values.
            TypeError: Not a rule of :mod:`xlcraft.dv`.
        """
        self._guard("sheet", range)
        box = area(range)
        made = validation(rule, date1904=self._workbook.date1904)
        # as the dialog sets a rule on cells already validated (captures dv_overlap, both
        # platforms): the range is cut from every rule, a rule it empties goes, and the new
        # rule follows the sheet's
        self._xlio().clear_data_validations(*box)
        self._xlio().add_data_validation([box], made)
        self._rules_in = None
        self._workbook._edited()

    def clear_data_validation(self, range: str) -> None:
        """Take the range's cells out of every validation rule, as the dialog's Clear All does.

        Route: Data > Data Validation, Clear All, OK. A rule's ranges lose the range's cells, as
        Excel cuts them, and a rule they empty goes (xlio's captures ``dv_clear``, both
        platforms).

        Raises:
            ValueError: Not one range.
        """
        self._guard("sheet", range)
        self._xlio().clear_data_validations(*area(range))
        self._rules_in = None
        self._workbook._edited()

    def add_sparklines(
        self,
        location: str,
        data: str,
        *,
        kind: Literal["line", "column", "win_loss"] = "line",
        markers: bool = False,
        high_point: bool = False,
        low_point: bool = False,
        first_point: bool = False,
        last_point: bool = False,
        negative_points: bool | None = None,
        show_axis: bool = False,
        empty_cells: Literal["gap", "zero", "span"] = "gap",
        show_hidden: bool = False,
        right_to_left: bool = False,
        color: Color | None = None,
    ) -> None:
        """Add a group of sparklines in ``location``, as Insert > Sparklines does.

        Route: the Create Sparklines dialog, then the Sparkline tab's Show group and Style
        (xlio's capture ``sparkline_add``, both platforms; its defaults are the dialog's).
        ``data`` is a range on this sheet or another (``"Sheet2!B2:D5"``); each row of it gets
        a sparkline in the matching cell of ``location`` when ``location`` is a column (or one
        cell), each column when ``location`` is a row, as the dialog lays them out.

        Args:
            location: The cells the sparklines go in: one row or one column.
            data: The cells they draw.
            kind: Line, column or win/loss sparklines.
            markers: A line's points are marked.
            high_point: The highest point is shown in its own color (Show > High Point).
            low_point: The lowest point is too.
            first_point: The first point is too.
            last_point: The last point is too.
            negative_points: Negative points are too; ``None`` as the dialog does, on for
                win/loss sparklines and off for the others (capture ``sparkline_add``).
            show_axis: The horizontal axis is drawn.
            empty_cells: How an empty cell shows: a gap, zero, or a line across it.
            show_hidden: Data in hidden rows and columns is shown.
            right_to_left: The points run right to left.
            color: The sparklines' color; ``None`` keeps the dialog's.

        Raises:
            ValueError: A location that is not one row or column, or data whose rows (or
                columns) do not match it, as the dialog refuses them; a kind or empty-cells
                choice that is not one of the three.
        """
        self._guard("sheet")
        if kind not in ("line", "column", "win_loss"):
            raise ValueError(f"not a kind of sparkline: {kind!r}")
        if empty_cells not in ("gap", "zero", "span"):
            raise ValueError(f"not a way to show empty cells: {empty_cells!r}")
        l1, m1, l2, m2 = area(location)
        named, cells = split_sheet(data)
        d1, e1, d2, e2 = area(cells)
        if l1 != l2 and m1 != m2:
            raise ValueError(f"sparklines go in one row or one column: {location!r}")
        across = l1 == l2 and m1 != m2  # a row of locations: a sparkline per column of data
        count = (m2 - m1 + 1) if across else (l2 - l1 + 1)
        lines = (e2 - e1 + 1) if across else (d2 - d1 + 1)
        if count == 1 and d1 != d2 and e1 != e2:
            raise ValueError(f"one sparkline draws one row or one column: {data!r}")
        if count != 1 and count != lines:
            raise ValueError(f"{data!r} does not match {location!r}: {lines} against {count}")
        from xlcraft._workbook import _quoted

        sheet_name = _quoted(named if named is not None else self._name)
        made = []
        for k in builtins_range(count):
            if count == 1:
                ref = f"{address(d1, e1)}:{address(d2, e2)}"
                at = address(l1, m1)
            elif across:
                ref = f"{address(d1, e1 + k)}:{address(d2, e1 + k)}"
                at = address(l1, m1 + k)
            else:
                ref = f"{address(d1 + k, e1)}:{address(d1 + k, e2)}"
                at = address(l1 + k, m1)
            made.append((f"{sheet_name}!{ref}", at))
        fields: dict[str, Any] = {
            "sparklines": tuple(made),
            "type": {"line": "line", "column": "column", "win_loss": "stacked"}[kind],
            "markers": bool(markers), "high": bool(high_point), "low": bool(low_point),
            "first": bool(first_point), "last": bool(last_point),
            "negative": kind == "win_loss" if negative_points is None else bool(negative_points),
            "display_x_axis": bool(show_axis),
            "display_empty_cells_as": empty_cells, "display_hidden": bool(show_hidden),
            "right_to_left": bool(right_to_left),
        }  # fmt: skip
        if color is not None:
            from xlcraft._rules import _color_of

            fields["color_series"] = _color_of(color)
        self._xlio().add_sparkline_group(xlio.SparklineGroup(**fields))
        self._workbook._edited()

    def insert_picture(
        self,
        ref: str,
        image: str | PathLike[str] | bytes,
        *,
        width: float | None = None,
        height: float | None = None,
        alt_text: str | None = None,
    ) -> str:
        """Insert a picture over the cells from ``ref``, as Excel's Insert > Pictures does.

        Route: the Insert > Picture dialog (Place over Cells on the Mac).

        Args:
            ref: The cell whose top-left corner the picture's top-left corner is put at.
            image: The picture: a path, or its bytes. PNG, GIF, JPEG, TIFF, EMF or a placeable
                WMF, stored as given.
            width: The width in points; ``None``: as Excel sizes the picture, or, with
                ``height`` alone, the picture's aspect ratio kept.
            height: The height in points, likewise.
            alt_text: The picture's alternative text; ``None`` writes none, as Excel does.

        Returns:
            The picture's name, ``Picture N``, as Excel names it.

        Its size as Excel gives it is a value, and follows the workbook's platform: the
        picture's own resolution (a JPEG's EXIF resolution first), and without one 96 dpi on
        Windows and 144 dpi on the Mac, where each side is floored to whole points; an EMF by
        its frame (capture ``picture_dialog``, both platforms); a placeable WMF by its own
        inches (on Windows Excel's size follows the screen's reported resolution, which differs
        between machines: xlcraft's choice). The picture is anchored to the cells it covers and
        moves with them but keeps its size (``editAs="oneCell"``), with its aspect ratio locked,
        as the dialog inserts it.

        A picture of high resolution is marked for print (``cstate="print"``) as the dialog
        marks it: when its pixels over the size it is shown at come to 220.5 an inch or more,
        across or down. Excel then stores a copy resampled to about 220 ppi (a JPEG or a smaller
        PNG) where that is smaller than the file given; xlcraft keeps the picture's bytes as
        given, a known deviation (resampling needs an image library), its size and place still
        Excel's.

        Raises:
            ValueError: Not one cell; an image of another type (BMP, WebP and SVG among them),
                or cut short (a WMF without its placeable header); a width or height that is not
                a positive number.
        """
        self._guard("edit_objects", ref)
        row, column = cell_position(ref)
        if alt_text is not None and not isinstance(alt_text, str):
            raise TypeError(f"alternative text is a str: {alt_text!r}")
        data = read_image(image)
        cx, cy = fitted(natural_size(data, self._workbook.platform), width, height)
        box = picture_box(self._layout(), row, column, cx, cy)
        mark: Literal["print"] | None = (
            "print" if print_mark(data, self._workbook.platform) else None
        )
        picture_id = self._xlio().add_picture(data, box=box, description=alt_text, cstate=mark)
        self._workbook._edited()
        return f"Picture {picture_id - 1}"

    def add_chart(
        self,
        cell: str,
        kind: str,
        data: str | None = None,
        *,
        series: Sequence[ChartSeries] | None = None,
        series_in: Literal["rows", "columns"] | None = None,
        grouping: str | None = None,
        title: str | None = "auto",
        legend: str | None = "auto",
        width: float | None = None,
        height: float | None = None,
        name: str | None = None,
        category_axis: ChartAxis | None = None,
        value_axis: ChartAxis | None = None,
        secondary_axis: ChartAxis | None = None,
        x_axis: ChartAxis | None = None,
        y_axis: ChartAxis | None = None,
        gap_width: int | None = None,
        overlap: int | None = None,
        vary_colors: bool | None = None,
        markers: bool | None = None,
        smooth: bool | None = None,
        lines: bool | None = None,
        data_labels: DataLabels | None = None,
        hole_size: int | None = None,
    ) -> str:
        """Insert a chart of the range ``data``, as Insert > Chart inserts one, at ``cell``.

        Route: the range selected, then Insert > Chart and the first chart of the kind's gallery
        (xlio's capture ``chart_template``; the data rule, capture ``chart_data_rule``, both
        platforms). Where the series come from (captures ``chart_label_blanks``, ``_more`` and
        ``_corners``, both platforms): the first columns hold labels, the categories, up to the
        last text or date of the range's last row, and the first rows hold the series' names, up
        to the last text or date of its last column. So a blank among the labels is a label
        without a text, but a blank last label makes the column a series; numbers, logicals and
        errors are no labels. Where the top-left cell is blank, the labels and names reach as far
        as the blank cells beside it. The series run down the columns where more rows than
        columns are left, else along the rows (``series_in`` chooses). A scatter chart takes
        numbers in the first column as its x values. The chart's caches hold the cells' values,
        and its parts are Excel's but for the style and colors parts, which a new chart does not
        carry (``docs/differs.md``).

        Args:
            cell: The cell of its top-left corner.
            kind: ``"column"``, ``"bar"``, ``"line"``, ``"pie"``, ``"scatter"``, ``"area"``,
                ``"doughnut"``, ``"radar"`` or ``"stock"`` (high, low and close; xlio's capture
                ``chart_kinds``, Windows' Insert > Chart for each, the first of its gallery).
            data: The range, on this sheet or another (``"Data!A1:C8"``); or ``series``.
            series: The series by their references (:class:`ChartSeries`), in place of
                ``data``. A line
                series in a column chart, on the primary or a secondary axis, makes a
                combination, as Insert > Combo makes one on Windows (xlio's capture
                ``chart_features``, ``combo_line`` and ``combo_secondary``). With
                ``platform="mac"`` it is the one Excel for Mac's object model makes of a column
                chart, whose gap width, overlap and tick marks differ.
            series_in: ``"rows"`` or ``"columns"``, over the rule's choice.
            grouping: ``"clustered"``, ``"stacked"``, ``"percent_stacked"`` (column and bar;
                line and area: ``"standard"``, ``"stacked"``, ``"percent_stacked"``); ``None``: the
                gallery's first (clustered, standard).
            title: ``"auto"`` (Insert > Chart's automatic title), a reference to a cell, written
                with ``=`` and its sheet (``"=Data!B1"``), any other text as it is, or ``None``
                for none. ``=`` only where a value could be either: ranges go without.
            legend: ``"auto"`` (Insert > Chart's: at the bottom with two series or more, or for
                a pie chart or a doughnut, else none; a radar chart's at the top), ``"right"``,
                ``"left"``, ``"top"``, ``"bottom"``, ``"top_right"``, or ``None`` for none.
            width: In points; ``None``: Insert > Chart's 360 (5 inches).
            height: In points; ``None``: Insert > Chart's 216 (3 inches).
            name: The chart's name; ``None``: the next ``Chart N``, as Excel names it.
            category_axis: A column, bar or line chart's category axis: of :class:`ChartAxis`,
                ``title`` (a text), ``deleted``, ``major_gridlines``, ``minor_gridlines``, ``kind``
                and ``reversed`` as Add Chart Element and the Format Axis pane set them (xlio's
                capture ``chart_features``); a field ``None`` is Insert > Chart's. A radar
                chart's ``deleted`` alone (capture ``chart_axis_more``); its number format is
                given by :meth:`change_chart` once the chart is added, as Excel gives it after
                Insert > Chart.
            value_axis: Its value axis, likewise: ``title``, ``deleted``, the gridlines, ``min``,
                ``max``, ``major_unit``, ``minor_unit``, ``number_format``, ``reversed`` and
                ``log_base``.
            secondary_axis: The value axis of a combination's series with ``secondary``, as
                ``value_axis`` but for its gridlines and ``log_base`` (capture ``chart_combo``,
                both platforms).
            x_axis: A scatter chart's x axis, as ``value_axis`` but for ``reversed`` and
                ``log_base``.
            y_axis: A scatter chart's y axis, likewise.
            gap_width: A column or bar chart's gap width, in percent; ``None``: Insert > Chart's
                (150; with a stacked grouping, 150 and an overlap of 100).
            overlap: Its overlap, in percent; ``None``: Insert > Chart's.
            vary_colors: ``True``: each point of a column or bar chart's one series its own
                color; ``None``: Insert > Chart's. Elsewhere refused (``chart.feature``) until a
                capture records it.
            markers: A line or scatter chart's markers (circles, or none); ``None``: the
                gallery's (a line chart none, a scatter chart circles).
            smooth: A scatter chart's smoothed lines; ``None``: the gallery's (none).
            lines: A scatter chart's lines between points; ``None``: the gallery's (none).
            data_labels: Its data labels (:class:`DataLabels`): the values shown at a position,
                as Add Chart Element > Data Labels shows them (an area, radar or stock chart's
                at Excel's own place, ``position=None``); ``None``: none.
            hole_size: A doughnut's hole, in percent of its size; ``None``: Insert > Chart's 75
                (Excel for Windows'; a pie made a doughnut has 50 on both platforms, and Excel
                for Mac's menu makes its doughnut so); 10 to 90.

        Returns:
            The chart's name.

        Raises:
            ValueError: An unknown ``kind``, ``grouping``, ``legend`` or ``series_in``; a
                grouping for a pie or scatter chart; a name a chart of the sheet has (case aside);
                a width or height that is not a positive number; a title or a name that is a
                reference without its sheet; a setting the kind of chart has not.
            KeyError: A reference that names no sheet.
            RefusedError: ``chart.data``: a range of several areas, or of blank cells alone;
                ``protection.edit_objects``.
            UnsupportedError: ``chart.feature``: a setting whose form no capture records yet:
                an axis's title read from a cell, a category axis's bounds, units and number
                format, ``vary_colors`` but for one series of columns or bars, the color of
                another kind's series, and data labels' category, series name, percentage,
                number format and other positions. Nothing is changed.
        """
        from xlcraft import _chart_add

        self._guard("edit_objects", cell)
        size = [_chart_add.WIDTH if width is None else width,
                _chart_add.HEIGHT if height is None else height]  # fmt: skip
        if not all(isinstance(v, int | float) and v > 0 for v in size):
            raise ValueError(
                f"a chart's width and height are positive numbers: {width!r}, {height!r}"
            )
        row, column = cell_position(cell)
        snapshot = self._workbook._engine_snapshot()[1]
        with _reading.shared(snapshot) as book:
            held = [c.frame.name for c in book.sheet(self._name).charts if c.frame is not None]
        if name is not None and name.casefold() in {(n or "").casefold() for n in held}:
            raise ValueError(f"the sheet {self._name!r} has a chart named {name!r}")
        box = _chart_add.box_of(self._layout(), row, column, size[0], size[1])

        def insert(template: bytes) -> xlio.edit.AddedChart:
            return self._xlio().add_chart(template, box=box, name=name)

        return self._insert_chart(insert, kind, data, {
            "series": series,
            "series_in": series_in,
            "grouping": grouping,
            "title": title,
            "legend": legend,
            "category_axis": category_axis,
            "value_axis": value_axis,
            "secondary_axis": secondary_axis,
            "x_axis": x_axis,
            "y_axis": y_axis,
            "gap_width": gap_width,
            "overlap": overlap,
            "vary_colors": vary_colors,
            "markers": markers,
            "smooth": smooth,
            "lines": lines,
            "data_labels": data_labels,
            "hole_size": hole_size,
        }).name  # fmt: skip

    def _insert_chart(
        self,
        insert: Callable[[bytes], xlio.edit.AddedChart],
        kind: str,
        data: str | None,
        options: Mapping[str, Any],
    ) -> xlio.edit.AddedChart:
        """Make a chart as Insert > Chart does, its part added by ``insert``.

        ``options``: :meth:`add_chart`'s, those of its place and name aside.
        """
        given = _ChartOptions(**options)
        series = given.series
        series_in = given.series_in
        grouping = given.grouping
        title = given.title
        legend = given.legend
        category_axis = given.category_axis
        value_axis = given.value_axis
        secondary_axis = given.secondary_axis
        x_axis = given.x_axis
        y_axis = given.y_axis
        gap_width = given.gap_width
        overlap = given.overlap
        vary_colors = given.vary_colors
        markers = given.markers
        smooth = given.smooth
        lines = given.lines
        data_labels = given.data_labels
        hole_size = given.hole_size
        from xlcraft import _chart_add

        if kind not in _chart_add.KINDS:
            raise ValueError(f"kind is one of {', '.join(_chart_add.KINDS)}: {kind!r}")
        if grouping is not None:
            if kind in ("pie", "scatter", "doughnut", "radar", "stock"):
                raise ValueError(f"a {kind} chart has no grouping: {grouping!r}")
            allowed = ("standard", "stacked", "percent_stacked") if kind in ("line", "area") else (
                "clustered", "stacked", "percent_stacked")  # fmt: skip
            if grouping not in allowed:
                raise ValueError(f"grouping is one of {', '.join(allowed)}: {grouping!r}")
        if hole_size is not None:
            if kind != "doughnut":
                raise ValueError(f"a {kind} chart has no hole")
            if isinstance(hole_size, bool) or not isinstance(hole_size, int) or not (
                10 <= hole_size <= 90
            ):  # fmt: skip
                raise ValueError(
                    f"a doughnut's hole is a whole percent from 10 to 90: {hole_size!r}"
                )
        legends = {"auto": "auto", **_chart_change.LEGENDS}
        if legend not in legends:
            raise ValueError(
                f"legend is auto, right, left, top, bottom, top_right or None: {legend!r}"
            )
        axes = _chart_add.axes_of(
            kind, category_axis=category_axis, value_axis=value_axis, x_axis=x_axis,
            y_axis=y_axis, secondary_axis=secondary_axis,
            secondary=any(s.secondary for s in series or ()),
        )  # fmt: skip
        extras = [
            _chart_extras.checked(  # a combination's lines are not stacked with its columns
                s.kind or kind, _chart_extras.given(s),
                stacked=s.kind is None and grouping in ("stacked", "percent_stacked"),
            )
            for s in series or ()
        ]  # fmt: skip
        labels = _chart_add.labels_of(kind, data_labels)
        if (gap_width is not None or overlap is not None) and kind not in ("column", "bar"):
            raise ValueError(f"a {kind} chart has no gap width or overlap")
        if markers is not None and kind == "radar":
            raise UnsupportedError(
                "chart.feature", "a radar chart's markers: how Excel writes them is not recorded "
                "yet: nothing was changed", sheet=self._name,
            )  # fmt: skip
        if markers is not None and kind not in ("line", "scatter"):
            raise ValueError(f"a {kind} chart has no markers")
        if (smooth is not None or lines is not None) and kind != "scatter":
            raise ValueError("smooth and lines are a scatter chart's")
        if kind == "scatter" and markers is False and not lines and any(
            s.color is not None for s in series or ()
        ):  # fmt: skip
            raise ValueError("a color for a series that shows neither a line nor markers")
        if series_in not in (None, "rows", "columns"):
            raise ValueError(f"series_in is rows or columns: {series_in!r}")
        _chart_add.check_spelled(data)
        if (data is None) == (series is None):
            raise ValueError("give data or series, one of them")
        if series is not None and series_in is not None:
            raise ValueError("series_in is for data, not for series")
        if data is not None and "," in data:
            raise RefusedError(
                "chart.data", f"a range of several areas: {data!r}", sheet=self._name
            )
        on, ref = split_sheet(data) if data is not None else (None, "")
        source = self._workbook[on].name if on is not None else self._name
        snapshot = self._workbook._engine_snapshot()[1]
        planned = (
            _chart_add.plan(snapshot, source, ref, kind, series_in) if series is None
            else _chart_add.given(kind, series, self._name, snapshot)
        )  # fmt: skip
        if not planned:
            raise RefusedError("chart.data", f"a range of blank cells: {data!r}", sheet=source)
        if kind == "stock" and len(planned) != 3:
            # Excel refuses the range too (xlio's capture chart_insert_bare, both platforms)
            raise RefusedError(
                "chart.data", f"a stock chart takes three series, the high, low and close prices "
                f"in that order, and this range gives {len(planned)}: a first column of numbers "
                "under a header row is read as a series, as Excel reads it; label the rows with "
                "dates or texts, or give series=", sheet=source,
            )  # fmt: skip
        _chart_add.check_vary_colors(vary_colors, kind, len(planned), self._name)
        if title is not None:  # a reference refused: here, before anything changes
            _chart_add.title_cell(title, self._name, snapshot)
        for asked in extras:  # an error bars' range refused, likewise
            _chart_extras.calls("", asked, None, self._name, snapshot, self._workbook._viewer)
        caches = _chart_add.caches(snapshot, kind, planned, self._workbook._viewer)
        element, bar_dir = _chart_add.KINDS[kind]
        template = xlio.chart_template(element, bar_dir=bar_dir)  # type: ignore[arg-type]
        added = insert(template)
        edited = self._workbook._pkg.chart(added.part)
        group = f"chart/plotArea/{element}"
        scatter = kind == "scatter"
        lines_given = [k for k, s in enumerate(series or ()) if s.kind == "line"]
        for k, (one, (named, categories, values)) in enumerate(zip(planned, caches, strict=True)):
            where = (
                f"{group}/ser" if k == 0
                else f"{group}/ser[{k}]" if kind == "stock"  # the template's three
                else edited.add_series(group)
            )  # fmt: skip
            if one.text is not None:
                edited.set_data(f"{where}/tx", "v", text=one.text)
            elif one.name is None:
                edited.remove_data(f"{where}/tx")
            else:
                edited.set_data(f"{where}/tx", "strRef", reference=one.name, cache=named)
            across = f"{where}/{'xVal' if scatter else 'cat'}"
            if one.categories is None:
                edited.remove_data(across)
            else:
                typed = _chart_add.typed(categories)
                edited.set_data(across, typed, reference=one.categories, cache=categories)
            edited.set_data(f"{where}/{'yVal' if scatter else 'val'}", "numRef",
                            reference=one.values, cache=values)  # fmt: skip
            if one.color is not None and k not in lines_given:  # a line's as one, below
                edited.set_series(where, color=_chart_extras.fill(one.color))
        if title is None:
            edited.set_title()
        elif title != "auto":
            self._set_chart_title(edited, title, snapshot)
        position = legends[legend]
        if position == "auto":  # a pie's legend lists its points (capture chart_data_rule_more)
            position = (  # a radar chart's at the top (capture chart_kinds_insert)
                ("t" if kind == "radar" else "b")
                if len(planned) > 1 or kind in ("pie", "doughnut") else None
            )  # fmt: skip
        if position != ("b" if b"<c:legend>" in template else None):  # the template's own
            edited.set_legend(position)  # type: ignore[arg-type]
        plain = grouping is None or grouping == (
            "standard" if kind in ("line", "area") else "clustered"
        )
        stacked = not plain and kind in ("column", "bar")
        if not plain or gap_width is not None or overlap is not None or vary_colors:
            edited.set_group(
                group, grouping=None if plain else _chart_add.GROUPINGS[str(grouping)],
                gap_width=gap_width if gap_width is not None else 150 if stacked else None,
                overlap=overlap if overlap is not None else 100 if stacked else None,
                vary_colors=vary_colors,
            )  # fmt: skip
        second = "chart/plotArea/valAx[1]" if kind != "scatter" else None
        for where, axis in axes:
            if where != second:  # the secondary axis comes with its group, below
                _chart_add.set_axis(edited, where, axis)
        if labels is not None:
            edited.set_data_labels(group, **labels)
        if hole_size is not None and hole_size != _chart_add.HOLE:
            edited.set_group(group, hole_size=hole_size)
        inserted = _chart_add.INSERTED_AXES.get(kind)
        if inserted is not None and (category_axis is None or category_axis.kind is None):
            # Insert's own, of the first series' categories; a kind given is the Format Axis
            # pane's over it, which xlio would write before Insert's form
            edited.set_inserted_axis(inserted)
        if markers is not None or smooth is not None or lines is not None:
            places = [f"{group}/ser"] + [f"{group}/ser[{k}]" for k in range(1, len(planned))]
            for place in places:
                edited.set_series(
                    place, marker=None if markers is None else "circle" if markers else "none",
                    smooth=smooth, line=lines,
                )  # fmt: skip

        def fit(k: int, place: str) -> None:
            for call in _chart_extras.calls(
                place, extras[k], None, self._name, snapshot, self._workbook._viewer
            ):
                call(edited)

        for k in range(len(extras)):
            if k not in lines_given:  # a line's once it is in its own group, below
                fit(k, f"{group}/ser" if k == 0 else f"{group}/ser[{k}]")
        if lines_given:  # made a combination as Excel makes one (xlio's chart_features)
            primary = [k for k in lines_given if not series[k].secondary]  # type: ignore[index]
            secondary = [k for k in lines_given if series[k].secondary]  # type: ignore[index]
            placed: dict[int, str] = {}
            for ks, on_secondary in ((primary, False), (secondary, True)):
                if not ks:
                    continue
                line = edited.add_group("lineChart", secondary=on_secondary)
                for n, k in enumerate(ks):  # each move renumbers the bar series after it
                    index = k - sum(m < k for m in placed)
                    placed[k] = f"{line}/ser" if n == 0 else f"{line}/ser[{n}]"
                    edited.move_series(
                        f"{group}/ser" if index == 0 else f"{group}/ser[{index}]", line
                    )
            for where, axis in axes:
                if where == second:
                    _chart_add.set_axis(edited, where, axis)
            if _platform_name(self._workbook.platform) != "mac":
                # Insert > Combo's own form (``combo_line``, ``combo_secondary``)
                edited.set_group(group, gap_width=150 if gap_width is None else gap_width)
                for axis_place in ("chart/plotArea/catAx", "chart/plotArea/valAx"):
                    edited.set_axis(axis_place, crosses="auto")
                    if secondary:
                        edited.set_axis(f"{axis_place}[1]", major_tick_mark="none")
            if _platform_name(self._workbook.platform) == "mac":  # Excel for Mac keeps it
                held_overlap = overlap if overlap is not None else 100 if stacked else -27
                edited.set_group(group, overlap=held_overlap)
            for k, place in placed.items():
                if planned[k].color is not None:
                    edited.set_series(place, color=_chart_extras.fill(planned[k].color))
                fit(k, place)

        self._workbook._charts_waiting = True
        self._workbook._edited()
        return added

    def _set_chart_title(self, edited: xlio.edit.Chart, title: str, data: bytes) -> None:
        """Give a chart's title a text, or a reference to a cell with the cell's text cached."""
        from xlcraft import _chart_add

        cell = _chart_add.title_cell(title, self._name, data)
        if cell is None:
            edited.set_title(text=title)
            return
        edited.set_title(reference=cell)
        cached = _chart_caches.compute(
            xlio.ChartData("", "strRef"), cell,
            _chart_caches.Cells(data, None, self._workbook._viewer), visible_only=True, name=True,
        )  # fmt: skip
        if cached is not None:
            edited.set_cache("chart/title/tx", cached)

    def _change_chart(
        self,
        name: str | ChartView,
        plan: Callable[[xlio.Chart, ChartView, bytes], list[Callable[[xlio.edit.Chart], None]]],
    ) -> None:
        """Make the setter calls ``plan`` gives for a chart of the sheet, all of them or none."""
        self._guard("edit_objects")
        book = self._workbook
        snapshot = book._engine_snapshot()[1]
        chart, view = _chart_change.find(snapshot, self._name, name, book._viewer)
        calls = plan(chart, view, snapshot)
        if not calls:
            return
        data = book._rebase()

        def change(edited: xlio.edit.Chart) -> None:
            for call in calls:
                call(edited)

        _chart_change.written(book._pkg, data, book._reopen, change, chart.part, self._name)
        book._edited()

    def change_chart(
        self,
        chart: str | ChartView,
        /,
        *,
        title: str | Unchanged | None = UNCHANGED,
        legend: str | Unchanged | None = UNCHANGED,
        grouping: str | Unchanged = UNCHANGED,
        category_axis: ChartAxis | Unchanged = UNCHANGED,
        value_axis: ChartAxis | Unchanged = UNCHANGED,
        secondary_axis: ChartAxis | Unchanged = UNCHANGED,
        x_axis: ChartAxis | Unchanged = UNCHANGED,
        y_axis: ChartAxis | Unchanged = UNCHANGED,
        gap_width: int | Unchanged | None = UNCHANGED,
        overlap: int | Unchanged | None = UNCHANGED,
        vary_colors: bool | Unchanged | None = UNCHANGED,
        markers: bool | Unchanged | None = UNCHANGED,
        smooth: bool | Unchanged | None = UNCHANGED,
        data_labels: DataLabels | Unchanged | None = UNCHANGED,
    ) -> None:
        """Change settings of a chart of the sheet, its formatting kept.

        Each as Excel makes the change on a chart with formatting of its own (capture
        ``chart_change``). A setting left out (:data:`xlcraft.UNCHANGED`) stays as the chart has
        it, and so does a field left out of a :class:`ChartAxis` or a :class:`DataLabels`, whose
        ``None`` is a reset to Excel's default. A change whose form Excel was not recorded
        writing, or that xlcraft does not write yet, is refused with ``chart.feature`` before
        anything changes.

        What is added to a chart without a style part (every chart :meth:`add_chart` made) has no
        look of its own, as in Excel.

        Args:
            chart: The chart's name (case aside), or the chart itself, from
                :attr:`Workbook.charts`, where two of the sheet's have the name.
            title: A reference to a cell, written with ``=`` and its sheet (``"=Data!B1"``), any
                other text as it is, or ``None`` for none; its look stays. ``=`` only where a
                value could be either: ranges go without.
            legend: ``"right"``, ``"left"``, ``"top"``, ``"bottom"``, ``"top_right"``, or
                ``None`` for none.
            grouping: ``"stacked"`` or ``"percent_stacked"`` for a clustered column or bar chart,
                which gives it an overlap of 100 and keeps its gap width.
            category_axis: ``kind``, ``reversed``, ``deleted``, the gridlines, and a ``title``
                where it has none (a text); a date axis's ``number_format`` too, written as given
                (Excel stores ``d-mmm`` with its hyphen escaped by a backslash: given so, the part
                is Excel's; capture ``chart_axis_more``, both platforms). A radar chart's category
                and value axes take ``deleted`` (``True``).
            value_axis: ``min``, ``max``, ``major_unit``, ``minor_unit``, ``number_format``,
                ``log_base``, ``reversed`` (``True``), ``deleted``, the gridlines, and a ``title``
                likewise.
            secondary_axis: A combination's secondary value axis, as ``value_axis`` but
                ``log_base``.
            x_axis: A scatter chart's x axis, as ``value_axis`` but ``reversed`` and ``log_base``.
            y_axis: Its y axis, likewise.
            gap_width: A column or bar chart's gap width, in percent.
            overlap: Its overlap, in percent.
            vary_colors: ``True``: each point of a column or bar chart's one series its own color.
            markers: ``False``: a line or scatter chart's markers hidden; ``True``: a line
                chart's shown.
            smooth: ``True``: a scatter chart's lines smoothed.
            data_labels: The values shown at a position, the labels moved, or ``None`` for none.

        Raises:
            KeyError: No chart of that name on the sheet, or a reference that names no sheet.
            ValueError: A setting the chart's kind has not, or an unknown value.
            RefusedError: ``protection.edit_objects``.
            UnsupportedError: ``chart.feature`` (above); ``chart.not_modeled``: a chart that
                holds what xlcraft does not change (its view's ``reasons``);
                ``chart.name_ambiguous``: two charts of the sheet have the name. Nothing is
                changed.
        """
        given = {
            k: v for k, v in {
                "title": title, "legend": legend, "grouping": grouping,
                "category_axis": category_axis, "value_axis": value_axis,
                "secondary_axis": secondary_axis, "x_axis": x_axis,
                "y_axis": y_axis, "gap_width": gap_width, "overlap": overlap,
                "vary_colors": vary_colors, "markers": markers, "smooth": smooth,
                "data_labels": data_labels,
            }.items() if not isinstance(v, Unchanged)
        }  # fmt: skip
        self._change_chart(chart, lambda held, view, data: _chart_change.settings(
            held, view, given, data, lambda edited, text: self._set_chart_title(edited, text, data),
        ))  # fmt: skip

    def set_chart_data(
        self,
        chart: str | ChartView,
        /,
        data: str,
        *,
        series_in: Literal["rows", "columns"] | None = None,
    ) -> None:
        """Give a chart of the sheet another range, as Select Data's chart data range does.

        The series come from ``data`` by the rule :meth:`add_chart` follows, each in place of the
        chart's series of the same position, its formatting kept where the two share cells (as
        :meth:`change_chart_series`); those past the new range's go (capture ``chart_change``).
        They run as the chart's own do, down the columns or along the rows, whatever the range's
        shape (capture ``chart_label_blanks_more``).

        Args:
            chart: The chart's name (case aside), or the chart itself, from
                :attr:`Workbook.charts`.
            data: The range, on this sheet or another (``"Data!A1:C8"``).
            series_in: ``"rows"`` or ``"columns"``, over the chart's own direction.

        Raises:
            KeyError: No chart of that name on the sheet, or a reference that names no sheet.
            ValueError: An unknown ``series_in``.
            RefusedError: ``chart.data``: a range of several areas, or of blank cells alone;
                ``protection.edit_objects``.
            UnsupportedError: ``chart.feature``: a range that gives more series, but for a
                column or bar chart, or that moves a series the chart has to another place; a
                combination; ``chart.not_modeled`` and ``chart.name_ambiguous``, as
                :meth:`change_chart`. Nothing is changed.
        """
        from xlcraft import _chart_add

        if series_in not in (None, "rows", "columns"):
            raise ValueError(f"series_in is rows or columns: {series_in!r}")
        _chart_add.check_spelled(data)
        if "," in data:
            raise RefusedError(
                "chart.data", f"a range of several areas: {data!r}", sheet=self._name
            )
        on, ref = split_sheet(data)
        source = self._workbook[on].name if on is not None else self._name
        self._change_chart(chart, lambda held, view, snapshot: _chart_change.data(
            held, view, snapshot, source, ref, series_in, self._workbook._viewer,
        ))  # fmt: skip

    def add_chart_series(self, chart: str | ChartView, series: ChartSeries, /) -> None:
        """Add a series to a column or bar chart of the sheet, after its own.

        As Excel adds one for a wider data range (capture ``chart_change``, ``data_wider``):
        numbered after the last, without formatting of its own in a chart without a style part,
        which Excel draws in the next color.

        Args:
            chart: The chart's name (case aside), or the chart itself, from
                :attr:`Workbook.charts`.
            series: Its references (:class:`ChartSeries`); ``categories`` left out: the chart's,
                which every series of a chart has.

        Raises:
            KeyError: No chart of that name on the sheet, or a reference that names no sheet.
            ValueError: A reference that is not a range, or ``x_values``.
            RefusedError: ``protection.edit_objects``.
            UnsupportedError: ``chart.feature``: another kind of chart or series, or categories
                other than the chart's; ``chart.not_modeled`` and ``chart.name_ambiguous``, as
                :meth:`change_chart`. Nothing is changed.
        """
        self._change_chart(chart, lambda held, view, snapshot: _chart_change.add(
            held, view, snapshot, series, self._workbook._viewer,
        ))  # fmt: skip

    def change_chart_series(
        self,
        chart: str | ChartView,
        position: int,
        /,
        *,
        values: str | Unchanged = UNCHANGED,
        categories: str | Unchanged | None = UNCHANGED,
        x_values: str | Unchanged | None = UNCHANGED,
        name: str | Unchanged | None = UNCHANGED,
        markers: bool | Unchanged = UNCHANGED,
        color: Color | Gradient | Unchanged | None = UNCHANGED,
        trendlines: Sequence[Trendline] | Unchanged | None = UNCHANGED,
        error_bars: ErrorBars | Unchanged | None = UNCHANGED,
        y_error_bars: ErrorBars | Unchanged | None = UNCHANGED,
        x_error_bars: ErrorBars | Unchanged | None = UNCHANGED,
    ) -> None:
        """Change a series of a chart of the sheet: its cells, name, look, trendlines, error bars.

        As Excel makes the change (capture ``chart_change``): the references and their caches
        are written. The series keeps its formatting where its new values share cells of one row
        or column with the old; given other cells, it loses its fill, its outline and its points'
        own (xlio's capture ``chart_format``, both platforms), and keeps its markers and labels.

        Args:
            chart: The chart's name (case aside), or the chart itself, from
                :attr:`Workbook.charts`.
            position: The series' place in plot order, from 1, as Excel's
                ``SeriesCollection(i)`` and :class:`ChartSeriesView` number it.
            values: The range of its values (a scatter chart's y values).
            categories: The range of its categories, or ``None`` for none. They become every
                series' of the chart, as in Excel.
            x_values: A scatter chart's x values, likewise for this series alone.
            name: Its name: a reference to a cell, written with ``=`` and its sheet
                (``"=Data!B1"``), any other text as it is, or ``None`` for none. ``=`` only
                where a value could be either: ranges go without.
            markers: ``False``: a line or scatter series' markers hidden; ``True``: a line
                series' shown.
            color: Its color, where Excel's automatic one would be: a column or bar series' fill,
                ``"RRGGBB"``, a theme color without a tint or a :class:`Gradient`; a line or
                scatter series' line, its markers' fill and border, or both where it shows both, a
                color alone. ``None``: Excel's automatic one, which a chart with a style part gets
                written out, as a theme color. ``"other"``, which a view gives for what these do
                not describe, is refused (``chart.feature``): left out, ``color`` keeps the look
                as stored.
            trendlines: Every trendline the series has from then on (:class:`Trendline`), ``None``
                for none. One that takes the place of another keeps its look, as Excel's pane
                does (xlio's capture ``chart_additions``, both platforms).
            error_bars: Error bars (:class:`ErrorBars`) as Excel's Error Bars menu gives them:
                along the value axis, and on a scatter chart along the x axis too; ``None``
                removes whatever the series has. Not with either of the next two.
            y_error_bars: Error bars along the value axis, on every kind that has them (a bar
                chart draws them horizontally, as its value axis runs); ``None`` for none.
            x_error_bars: Error bars along a scatter chart's x axis, likewise.

        Raises:
            KeyError: No chart of that name on the sheet, or a reference that names no sheet.
            IndexError: No series at ``position``.
            ValueError: A reference that is not a range; categories of a scatter chart or x
                values of another; markers of another kind; a trendline or error bars the chart
                does not take, or a setting their kind does not; ``error_bars`` with
                ``y_error_bars`` or ``x_error_bars``.
            RefusedError: ``protection.edit_objects``.
            UnsupportedError: ``chart.feature``: what xlcraft does not write yet;
                ``chart.not_modeled`` and ``chart.name_ambiguous``, as :meth:`change_chart`.
                Nothing is changed.
        """
        given = {
            k: v for k, v in {"values": values, "categories": categories, "x_values": x_values,
                              "name": name, "markers": markers, "color": color,
                              "trendlines": trendlines, "error_bars": error_bars,
                              "y_error_bars": y_error_bars, "x_error_bars": x_error_bars}.items()
            if not isinstance(v, Unchanged)
        }  # fmt: skip

        def change(**settings: Any) -> None:
            self._change_chart(chart, lambda held, view, snapshot: _chart_change.series(
                held, view, snapshot, position, settings, self._workbook._viewer,
            ))  # fmt: skip

        if "color" not in given or len(given) == 1:
            change(**given)
            return
        # the color after the rest: other cells take the series' own formatting off first
        data = self._workbook._rebase()
        fill = given.pop("color")
        change(**given)
        try:
            change(color=fill)
        except BaseException:
            self._workbook._reopen(data)
            self._workbook._edited()
            raise

    def remove_chart_series(self, chart: str | ChartView, position: int, /) -> None:
        """Remove a series from a chart of the sheet, as Delete does on the series selected.

        The others keep their colors, the automatic ones too, and take the places left
        (capture ``chart_change``).

        Args:
            chart: The chart's name (case aside), or the chart itself, from
                :attr:`Workbook.charts`.
            position: The series' place in plot order, from 1.

        Raises:
            KeyError: No chart of that name on the sheet.
            IndexError: No series at ``position``.
            RefusedError: ``protection.edit_objects``.
            UnsupportedError: ``chart.feature``: a chart's only series, or a combination's;
                ``chart.not_modeled`` and ``chart.name_ambiguous``, as :meth:`change_chart`.
                Nothing is changed.
        """
        self._change_chart(
            chart, lambda held, view, _: [_chart_change.remove(held, view, position)]
        )

    def delete_chart(self, chart: str | ChartView, /) -> None:
        """Delete a chart of the sheet with its parts, as Delete does on the chart selected.

        Any chart, those xlcraft does not change too; a PivotChart's table stays, and the other
        charts keep their names (capture ``chart_change``).

        Args:
            chart: The chart's name (case aside), or the chart itself, from
                :attr:`Workbook.charts`.

        Raises:
            KeyError: No chart of that name on the sheet.
            RefusedError: ``protection.edit_objects``.
            UnsupportedError: ``chart.name_ambiguous``: two charts of the sheet have the name
                (give the chart itself); ``chart.feature``: a chart in a group of shapes. Nothing
                is changed.
        """
        self._guard("edit_objects")
        book = self._workbook
        snapshot = book._engine_snapshot()[1]
        held, _ = _chart_change.find(snapshot, self._name, chart, book._viewer, changed=False)
        data = book._rebase()
        _chart_change.saved(
            book._pkg, data, book._reopen,
            lambda package: package.sheet(self._name).remove_chart(part=held.part), self._name,
        )  # fmt: skip
        book._edited()

    def add_slicer(
        self,
        table: str,
        field: str,
        cell: str,
        *,
        table_sheet: str | None = None,
        name: str | None = None,
        caption: str | None = None,
        columns: int = 1,
        style: str | None = None,
        width: float | None = None,
        height: float | None = None,
        show_header: bool = True,
        button_height: float | None = None,
        sort: Literal["ascending", "descending"] = "ascending",
        sort_using_custom_lists: bool | None = None,
        hide_items_with_no_data: bool = False,
        mark_items_with_no_data: bool = True,
        items_with_no_data_last: bool = True,
        show_deleted_items: bool = True,
    ) -> str:
        """Put a slicer of a pivot table's field on this sheet, at ``cell``.

        Route: the object model's ``SlicerCaches.Add2`` and ``Slicers.Add`` (xlio's capture
        ``pivot_slicer_edits``, Windows), as Insert Slicer makes it. It comes with the items the
        table shows chosen (all, or those not hidden) and changes no cell. Connect it to other
        tables on the cache with :meth:`Workbook.connect_slicer`; change its settings, the defaults
        here Excel's, with :meth:`Workbook.change_slicer`.

        Args:
            table: The pivot table's name.
            field: The field, by its source column's name, on the table's rows, columns or
                report filters or on none of them; a grouped one's groups by the name they go by
                (``"Months (Date)"``).
            cell: The cell whose top-left corner is the slicer's.
            table_sheet: The pivot table's sheet; ``None`` for this one.
            name: The slicer's name; ``None`` for Excel's (the field's, numbered where taken).
            caption: Its header's text; ``None`` for the field's name.
            columns: Its buttons' columns.
            style: Its slicer style (``"SlicerStyleLight2"``); ``None`` for the workbook's default.
            width: Its width in points; ``None`` for Excel's, 144.
            height: Its height in points; ``None`` for Excel's, 198.75.
            show_header: Show its header.
            button_height: Its buttons' height in points; ``None`` for Excel's, 19.
            sort: The order of its items.
            sort_using_custom_lists: Order them by the workbook's custom lists; ``None`` for the
                pivot table's setting of that name, as Excel does.
            hide_items_with_no_data: Leave out the items no record shown by the other filters has.
                Excel drops this setting where those items are not marked, so it is refused with
                ``mark_items_with_no_data=False``, and with ``items_with_no_data_last=False``.
            mark_items_with_no_data: Show those items paler.
            items_with_no_data_last: Put those items after the others; it counts only where they
                are marked.
            show_deleted_items: List the items gone from the source.

        Returns:
            The slicer's name, by which the :class:`Workbook`'s methods take it.

        Raises:
            KeyError: No such sheet or pivot table.
            ValueError: A field the table lacks, a name taken by another slicer or timeline, a
                size or a number of columns that is not positive, or items without data hidden but
                not marked.
            RefusedError: ``pivot.slicer``: what Excel refuses: a second slicer on the field, or
                one on a calculated field. ``protection.edit_objects``, ``protection.sheet``.
            UnsupportedError: What :meth:`refresh_pivot` refuses of the table. Nothing is changed.
        """
        if isinstance(columns, bool) or not isinstance(columns, int) or columns < 1:
            raise ValueError(f"a slicer has one column of buttons or more: {columns!r}")
        then = {setting: value for setting, value, usual in (
            ("show_header", show_header, True), ("sort", sort, "ascending"),
            ("sort_using_custom_lists", sort_using_custom_lists, None),
            ("hide_items_with_no_data", hide_items_with_no_data, False),
            ("mark_items_with_no_data", mark_items_with_no_data, True),
            ("items_with_no_data_last", items_with_no_data_last or not mark_items_with_no_data,
             True),
            ("show_deleted_items", show_deleted_items, True),
            ("button_height", button_height, None),
        ) if value != usual}  # fmt: skip
        return self._add_view("slicer", table, field, cell, width, height, table_sheet, then,
                              name=name, caption=caption, style=style,
                              column_count=columns)  # fmt: skip

    def add_timeline(
        self,
        table: str,
        field: str,
        cell: str,
        *,
        table_sheet: str | None = None,
        level: Literal["years", "quarters", "months", "days"] = "months",
        name: str | None = None,
        caption: str | None = None,
        style: str | None = None,
        width: float | None = None,
        height: float | None = None,
        show_header: bool = True,
        show_selection_label: bool = True,
        show_time_level: bool = True,
        show_scrollbar: bool = True,
    ) -> str:
        """Put a timeline of a pivot table's date field on this sheet, at ``cell``.

        As :meth:`add_slicer` puts a slicer, with every date chosen:
        :meth:`Workbook.set_timeline_range` chooses others, :meth:`Workbook.change_timeline`
        changes its settings.

        Args:
            table: The pivot table's name.
            field: The field, which holds dates alone, by its source column's name.
            cell: The cell whose top-left corner is the timeline's.
            table_sheet: The pivot table's sheet; ``None`` for this one.
            level: The periods it shows.
            name: The timeline's name; ``None`` for Excel's.
            caption: Its header's text; ``None`` for the field's name.
            style: Its timeline style; ``None`` for the workbook's default.
            width: Its width in points; ``None`` for Excel's, 262.5.
            height: Its height in points; ``None`` for Excel's, 108.
            show_header: Show its header.
            show_selection_label: Write the dates chosen.
            show_time_level: Show the choice of periods.
            show_scrollbar: Show its scrollbar.

        Returns:
            The timeline's name.

        Raises:
            KeyError, ValueError, RefusedError, UnsupportedError: As :meth:`add_slicer`; a field
                without dates, or with other values too, is refused (``pivot.slicer``).
        """
        from xlcraft._slicer_edits import level_number

        boxes = {"show_header": show_header, "show_selection_label": show_selection_label,
                 "show_time_level": show_time_level, "show_scrollbar": show_scrollbar}  # fmt: skip
        return self._add_view("timeline", table, field, cell, width, height, table_sheet,
                              {k: v for k, v in boxes.items() if not v}, name=name,
                              caption=caption, style=style, level=level_number(level))  # fmt: skip

    def _add_view(
        self, kind: Literal["slicer", "timeline"], table: str, field: str, cell: str,
        width: float | None, height: float | None, table_sheet: str | None,
        then: Mapping[str, Any], **settings: Any,
    ) -> str:  # fmt: skip
        from xlcraft import _slicer_edits

        self._guard("edit_objects", cell)
        row, column = cell_position(cell)
        cx, cy = _slicer_edits.SIZES[kind]
        for size in (width, height):
            if size is not None and not _slicer_edits.is_length(size):
                raise ValueError(f"a {kind}'s size in points is a positive number: {size!r}")
        cx = cx if width is None else round(width * 12700)
        cy = cy if height is None else round(height * 12700)
        box = picture_box(self._layout(), row, column, cx, cy)
        return _slicer_edits.add(
            self._workbook, kind, self._name, table, field,
            table_sheet=self._name if table_sheet is None else self._workbook[table_sheet].name,
            box=box, then=then, **settings,
        )  # fmt: skip

    # pandas and other frames -----------------------------------------------------------------

    def write_dataframe(
        self,
        frame: Any,
        top_left: str = "A1",
        *,
        index: bool = True,
        header: bool = True,
        na_rep: str = "",
        inf_rep: str = "inf",
        index_label: str | None = None,
        columns: Sequence[Any] | None = None,
        freeze_panes: tuple[int, int] | None = None,
        autofilter: bool = False,
    ) -> None:
        """Write a data frame's cells from ``top_left``, as ``DataFrame.to_excel`` lays them out.

        Route: the object model's ``Range.Value``, as :meth:`set_values`; the cells are those
        pandas 3.1 writes, through either of its engines: the header row unstyled (the index's
        name over the index, then the column labels), then each row (its index value, then its
        values). A missing value (``None``, ``NaN``, ``NaT``, ``NA``) is ``na_rep`` (empty by
        default: the cell is left empty), an infinity ``inf_rep`` or ``-`` and it, a date takes
        the format ``YYYY-MM-DD``, a date and time ``YYYY-MM-DD HH:MM:SS``, a duration is its
        days under the format ``0``, and a time or any other value is its text. ``index_label``
        heads the index in place of its name; ``columns`` picks the columns written, in its
        order. Cells the frame does not cover are left as they are. ``freeze_panes``, as
        ``to_excel`` takes it, is the last row and column frozen, counted from 1 and from A1
        whatever ``top_left`` (``(1, 1)``: row 1 and column A): :meth:`freeze_panes` at the cell
        after them; ``(0, 0)`` freezes nothing, as pandas' writers do. ``autofilter=True`` turns
        on a filter over the range pandas gives it (:meth:`add_autofilter`): the header row and
        the data rows, every written column, the index included.

        A text is always a text, one starting with ``=`` included, as :meth:`set` stores it.
        pandas' own writers store such a text as a formula, so a frame's data can turn into
        live formulas (formula injection); xlcraft does not do that. To write formulas, use
        :meth:`set_formula`.

        A pandas or Polars frame is read through its own public methods; neither package is
        imported. A Polars frame has no index: ``index`` has no effect on it.

        Raises:
            KeyError: A name in ``columns`` the frame does not have, as pandas raises.
            TypeError: Not a pandas or Polars frame.
            RefusedError: As for :meth:`set_values`.
            ValueError: The block reaches past the sheet's last cell, or a date and time has a
                time zone (pandas refuses it too); nothing is written.
            UnsupportedError: ``frame.multi_index``: several levels of columns or index, which
                pandas writes with merged cells: nothing is written. ``filter.table``: with
                ``autofilter``, the range overlaps a table.
            ValueError: With ``autofilter``, the sheet has a filter already (``filter.exists``).
        """
        frozen = _frozen(freeze_panes)
        top, left = cell_position(top_left)
        height, width, rows = frame_cells(
            frame, index=index, header=header, na_rep=na_rep, inf_rep=inf_rep,
            index_label=index_label, columns=columns, sheet=self._name,
        )  # fmt: skip
        if top + height - 1 > MAX_ROW or left + width - 1 > MAX_COLUMN:
            raise ValueError(f"the frame reaches past the sheet's last cell from {top_left}")
        block = list(rows)  # converted in full first: a refused value writes nothing
        self._guard_cells(box=(top, left, top + height - 1, left + width - 1))
        if autofilter:
            self._guard("sheet")
            existing, _ = self._filter_state()
            if existing is not None:
                raise ValueError(f"filter.exists: the sheet {self._name!r} has a filter")
        for r, line in enumerate(block):
            for c, (value, number_format) in enumerate(line):
                self._write(top + r, left + c, value, number_format)
        self._settle_headers()
        if frozen is not None:
            self._xlio().freeze(*frozen)
        if autofilter:
            # pandas' range: the header row to one row per data row below it, whether or not
            # a header is written (``ExcelFormatter.write``'s arithmetic)
            data_rows = height - 1 if header else height
            self._add_filter(top, left, top + data_rows, left + max(width, 1) - 1)
        self._workbook._edited()

    def __repr__(self) -> str:
        return f"<xlcraft.Sheet {self._name!r}>"
