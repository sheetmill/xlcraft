"""Columns and rows as Excel lays them out: widths, heights, fitting (private module).

The edits go to xlio's writers (``xlio.edit.Sheet.set_columns``, ``set_rows``); the units and
the fitting come from xlformat, in the workbook's Normal font for the workbook's platform.
"""

from __future__ import annotations

import math
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import dataclass
from decimal import ROUND_FLOOR, ROUND_HALF_UP, Decimal

import xlformat
import xlio

from xlcraft import _reading
from xlcraft._measure import Estimates, Measure
from xlcraft._refs import Line, PlatformName, area, column_number, row_number

__all__ = ["Layout", "LineSizes", "column_span", "font_spec", "row_span"]

MAX_WIDTH = 255.0  # Column Width dialog units
MAX_HEIGHT = 409.5  # points


def column_span(columns: Line | tuple[Line, Line]) -> tuple[int, int]:
    """First and last column of ``"B"``, ``"B:D"``, ``3`` or ``(2, 4)``."""
    if isinstance(columns, tuple):
        first, last = column_number(columns[0]), column_number(columns[1])
    elif isinstance(columns, str) and ":" in columns:
        a, _, b = columns.partition(":")
        first, last = column_number(a), column_number(b)
    else:
        first = last = column_number(columns)
    return min(first, last), max(first, last)


def row_span(rows: Line | tuple[Line, Line]) -> tuple[int, int]:
    """First and last row of ``3``, ``"3"``, ``"3:5"`` or ``(3, 5)``."""
    if isinstance(rows, tuple):
        first, last = row_number(rows[0]), row_number(rows[1])
    elif isinstance(rows, str) and ":" in rows:
        a, _, b = rows.partition(":")
        first, last = row_number(a), row_number(b)
    else:
        first = last = row_number(rows)
    return min(first, last), max(first, last)


def font_spec(font: xlio.Font | None) -> xlformat.Font | None:
    """The font xlformat measures for xlio's ``font``; ``None`` for none."""
    if font is None or font.name is None:
        return None
    return xlformat.Font(font.name, font.size or 11.0, bool(font.bold), bool(font.italic))


def merged_estimates(*given: Estimates) -> Estimates:
    out: Estimates = {}
    for each in given:
        for code, fonts in each.items():
            out.setdefault(code, {}).update(fonts)
    return out


def _platform_name(platform: PlatformName) -> str:
    name = str(getattr(platform, "name", platform or "windows")).lower()
    return "mac" if name == "mac" else "windows"


def _quarter_pixels(twips: int) -> int:
    """Excel for Windows' unit for a row's height at 96 dpi: whole quarter pixels (3/16 point)."""
    return round(twips / 3.75)  # never a tie: whole twips, and 3.75 (k + 1/2) is never whole


def _twips(points: float, rounding: str) -> int:
    return int((Decimal(repr(points)) * 20).quantize(Decimal(1), rounding))


def _quarter_points(twips: int) -> int:
    """Excel for Mac's unit for a row's height: whole quarter points (5 twips), ties up."""
    return int((Decimal(twips) / 5).quantize(Decimal(1), ROUND_HALF_UP))


def stored_height(height: float, platform: PlatformName) -> float:
    """The ``ht`` Excel saves for a height set to ``height`` points.

    The height is rounded half up to twips, then to the platform's unit (captures
    ``windows/row_heights_set.tsv`` and ``row_heights_mac_set.tsv``). On Windows the unit is a
    quarter pixel (3/16 point at 96 dpi), saved rounded up to a whole twip: 22.3 is saved as
    22.35. On the Mac it is a quarter point, saved as it is: 22.3 is saved as 22.25.
    """
    twips = _twips(height, ROUND_HALF_UP)
    if _platform_name(platform) == "mac":
        return _quarter_points(twips) / 4
    return math.ceil(_quarter_pixels(twips) * 3.75) / 20


def file_height(ht: float, platform: PlatformName) -> float:
    """The height Excel holds for a row whose file says ``ht``, in points.

    A stored ``ht`` is truncated to twips and taken to the platform's unit (captures
    ``windows/row_heights_file.tsv`` and ``row_heights_mac_file.tsv``): on Windows a file's
    10.04 is held as 9.9375 points and saved again as 9.95; on the Mac as 10. A value Excel
    saved is held as itself.
    """
    twips = _twips(ht, ROUND_FLOOR)
    if _platform_name(platform) == "mac":
        return _quarter_points(twips) / 4
    return _quarter_pixels(twips) * 3 / 16


@dataclass(frozen=True, slots=True)
class _Column:
    file_width: float | None  # None: the sheet's default
    custom: bool
    best_fit: bool
    hidden: bool


class Layout:
    """A sheet's columns, rows, merges and defaults as the edited package holds them."""

    def __init__(
        self, data: bytes, sheet: str, platform: PlatformName, *, strict: bool = False
    ) -> None:
        """``strict``: a fit asked for, which a font without a measured face stops (_measure)."""
        self.platform = platform
        self.measure = Measure(platform, strict=strict)
        with _reading.shared(data) as book:
            styles = book.styles
            normal = next((s for s in styles.cell_styles if s.builtin_id == 0), None)
            xf = normal.xf_id if normal is not None else 0
            style_formats = styles.cell_style_formats
            font = style_formats[xf].font if xf < len(style_formats) else None
            named = font_spec(font) or xlformat.Font("Calibri", 11.0)
            self.normal = self.measure.width_font(named) or named  # the face Excel draws for it
            self._normal_estimate = self.measure.taken()
            s = book.sheet(sheet)
            fmt = s.format
            self.base_width = float(fmt.base_col_width)
            self.default_width = fmt.default_col_width
            self.default_height = fmt.default_row_height
            self.columns: dict[int, _Column] = {}
            for span in s.columns:
                for c in range(span.min, min(span.max, 16_384) + 1):
                    self.columns[c] = _Column(
                        None if span.raw_width is None else span.width,
                        span.custom_width, span.best_fit, span.hidden,
                    )  # fmt: skip
            self.rows = dict(s.rows)
            formats = styles.cell_formats
            # the fonts of rows and columns with a style of their own (xlformat's CAPTURING
            # items 118, 119)
            self.row_fonts = {
                r: f
                for r, info in self.rows.items()
                if info.custom_format and info.style is not None and info.style < len(formats)
                and (f := font_spec(formats[info.style].font)) is not None
            }  # fmt: skip
            self.column_formats: dict[int, xlio.CellFormat] = {}
            for span in s.columns:
                if span.style and span.style < len(formats) and formats[span.style].font:
                    for c in range(span.min, min(span.max, 16_384) + 1):
                        self.column_formats[c] = formats[span.style]
            self.merges = [area(ref) for ref in s.merges]
            self.records = {(c.row, c.column) for c in _reading.cells(book, sheet)}
            self.last_row = max((r for r, _ in self.records), default=0)
            self.last_column = max((c for _, c in self.records), default=0)

    def estimates(self) -> Estimates:
        """The fonts not their own the widths fitted since the last call rest on.

        The Normal font's among them, whose digits every stored width counts.
        """
        found = self.measure.taken()
        return merged_estimates(self._normal_estimate, found)

    def stored_width(self, column: int) -> float | None:
        """The column's own stored width; ``None``: the sheet's default."""
        found = self.columns.get(column)
        return None if found is None else found.file_width

    def column_dialog_width(self, column: int) -> float:
        """The column's width in Column Width dialog units (0 for a hidden column)."""
        found = self.columns.get(column)
        if found is not None and found.hidden:
            return 0.0
        return self._metrics(column).width

    def column_points(self, column: int) -> float:
        found = self.columns.get(column)
        if found is not None and found.hidden:
            return 0.0
        return self._metrics(column).points

    def _metrics(self, column: int) -> xlformat.ColumnMetrics:
        found = self.columns.get(column)
        return xlformat.file_column_metrics(
            None if found is None else found.file_width,
            base_col_width=self.base_width,
            default_col_width=self.default_width,
            normal_font=self.normal,
            platform=self.platform,
        )

    def device_unit(self) -> float:
        """A device unit in points: a pixel on Windows, a point on the Mac."""
        return self.measure.unit

    def label_width(
        self, text: str, fmt: xlio.CellFormat, level: int, *, subtotal: bool = False,
        indent: int = 1, buttons: bool = True,
    ) -> float:  # fmt: skip
        """The points Excel fits a column to for a pivot table's label ``level`` levels down.

        With the room beside it; ``subtotal``: a subtotal's at the bottom of its group. ``indent``:
        the table's, in characters a level; ``buttons``: its expand buttons shown (capture
        ``pivot_display_widths``, both platforms): without them a label has its spaces alone, and
        an indent of none or several has no half button a level beside its spaces.
        """
        font = font_spec(fmt.font)
        if subtotal or not buttons:
            return self.measure.label(text, font, self.normal, level * indent, True)
        if indent == 1:
            return self.measure.label(text, font, self.normal, level, False)
        outer, plain, spaced = (
            self.measure.label(text, font, self.normal, n, own)
            for n, own in ((0, False), (0, True), (level * indent, True))
        )
        return outer + spaced - plain

    def details_widths(
        self,
        headers: Sequence[str],
        values: Sequence[Sequence[tuple[object, str]]],
        default: float,
        regional_settings: xlformat.RegionalSettings,
    ) -> xlformat.ShowDetailsWidths:
        """What Show Details makes of its table's columns, in points (``Measure.details``)."""
        return self.measure.details(headers, values, self.normal, default, regional_settings)

    def typed_width(
        self,
        value: object,
        text: str,
        code: str,
        fmt: xlio.CellFormat,
        column: int,
        regional_settings: xlformat.RegionalSettings,
    ) -> float | None:
        """The points a number typed in ``column`` widens it to; ``None``: it stays.

        ``text``: what AutoFit measures of it.
        """
        points = self.column_points(column)
        return self.measure.typed(
            value, text, code, font_spec(fmt.font), self.normal, points, regional_settings
        )

    def sized_by_hand(self, column: int) -> bool:
        """A width set by hand (``customWidth`` without ``bestFit``), which typing never widens."""
        found = self.columns.get(column)
        return found is not None and found.custom and not found.best_fit

    def file_width(self, dialog_width: float) -> float:
        """The ``<col width>`` Excel stores for ``dialog_width`` dialog units."""
        return xlformat.column_metrics(
            dialog_width,
            self.normal,
            platform=self.platform,
        ).file_width

    def file_width_from_points(self, points: float) -> float:
        return xlformat.column_metrics_from_points(
            points,
            self.normal,
            platform=self.platform,
        ).file_width

    def merge_of(self, row: int, column: int) -> tuple[int, int, int, int] | None:
        for r1, c1, r2, c2 in self.merges:
            if r1 <= row <= r2 and c1 <= column <= c2:
                return (r1, c1, r2, c2)
        return None

    def row_is_custom(self, row: int) -> bool:
        found = self.rows.get(row)
        return found is not None and found.custom_height

    def current_height(self, row: int) -> float:
        found = self.rows.get(row)
        if found is not None and found.height is not None:
            return file_height(found.height, self.platform)
        if self.default_height is not None:
            return self.default_height
        return self.fit_height([])

    def dialog_width_of(self, file_width: float | None) -> float:
        """A stored column width (``None``: the sheet's default) in Column Width dialog units."""
        return xlformat.file_column_metrics(
            file_width,
            base_col_width=self.base_width,
            default_col_width=self.default_width,
            normal_font=self.normal,
            platform=self.platform,
        ).width

    def fit_width(
        self,
        cells: Iterable[tuple[str, xlio.CellFormat, float | None, bool]],
        *,
        drop_down: bool = False,
    ) -> float | None:
        """The points autofit gives a column holding ``cells``; ``None``: nothing to show.

        Each cell is its text, its format, for a wrapped cell the width in dialog units its
        lines are laid out at (``None``: the text is one line, whatever the format), and whether
        it is a number under the plain General format, whose point counts as a digit. A wrapped
        cell gives its widest line; any other the whole text on one line, line breaks and all.
        ``drop_down``: the cells draw a drop-down button, whose width xlformat adds.
        """
        widest: float | None = None
        for text, fmt, wrap_width, general in cells:
            if not text:
                continue
            font = font_spec(fmt.font)
            alignment = fmt.alignment
            if wrap_width is not None and alignment is not None and alignment.wrap_text:
                width = self.measure.wrapped(
                    text,
                    wrap_width,
                    font,
                    self.normal,
                    general_number=general,
                    drop_down=drop_down,
                )
            else:
                width = self.measure.autofit(
                    text, font, self.normal, drop_down=drop_down, general_number=general
                )
            if width is not None:
                widest = width if widest is None else max(widest, width)
        return widest

    def fit_descent(
        self,
        cells: Iterable[tuple[int, str, xlio.CellFormat]],
        *,
        row_font: xlformat.Font | None = None,
        thick_top: bool = False,
        thick_bottom: bool = False,
    ) -> float:
        """The ``x14ac:dyDescent`` Excel writes on a row holding ``cells`` (xlformat).

        ``row_font``: the font of the row's own style; the marks: as :meth:`fit_height`'s
        (xlformat's CAPTURING item 118: a ``thickBot`` mark's device unit goes into the descent).
        """
        fonts = [f for _, _, fmt in cells if (f := font_spec(fmt.font)) is not None]
        return self.measure.row(
            self.normal, fonts, row_font=row_font, thick_top=thick_top, thick_bottom=thick_bottom
        )[1]

    def fit_height(
        self,
        cells: Iterable[tuple[int, str, xlio.CellFormat]],
        widths: Mapping[int, float] | None = None,
        *,
        thick_top: bool = False,
        thick_bottom: bool = False,
        row_font: xlformat.Font | None = None,
    ) -> float:
        """The height autofit gives a row holding ``cells`` (column, text, format), in points.

        ``row_font``: the font of the row's own style, in the Normal font's place (xlformat's
        CAPTURING items 117 and 118).

        ``widths`` gives columns' widths in dialog units where they are not the current ones
        (a row Excel fitted before its column's width changed). ``thick_top`` and
        ``thick_bottom``: the row's marks in the file, a device unit each (xlformat).
        """
        row_cells = []
        for column, text, fmt in cells:
            alignment = fmt.alignment
            wrap = bool(alignment and alignment.wrap_text)
            rotation = float(alignment.text_rotation or 0) if alignment else 0.0
            if rotation > 90:  # a file's 91 to 180 are -1 to -90
                rotation = 90 - rotation
            row_cells.append(
                xlformat.RowCell(
                    text,
                    font_spec(fmt.font),
                    wrap=wrap,
                    rotation=rotation if -90 <= rotation <= 90 else 0.0,
                    column_width=max(
                        widths[column]
                        if widths is not None and column in widths
                        else self.column_dialog_width(column),
                        0.01,
                    )
                    if wrap
                    else None,
                )
            )
        return self.measure.height(
            row_cells, self.normal, thick_top=thick_top, thick_bottom=thick_bottom,
            row_font=row_font,
        )  # fmt: skip

    def drawn_row_height(self) -> float:
        """The height of a row without one of its own, in points."""
        if self.default_height is not None:
            return self.default_height
        return self.measure.row(self.normal)[0]


def sheet_format(layout: Layout) -> xlio.edit.SheetFormat:
    """A new sheet's defaults, as Excel writes them from the Normal font on its platform.

    The row height and descent of a row in the Normal font alone (xlformat's ``row_metrics``),
    and on the Mac a base width of 10 (captures ``book_ops`` in xlio and ``new_workbook``).
    """
    height, descent = layout.measure.row(layout.normal)
    mac = _platform_name(layout.platform) == "mac"
    return xlio.edit.SheetFormat(
        base_column_width=10 if mac else None,
        default_row_height=height,
        descent=descent,
    )


def note_box(layout: Layout, row: int, column: int) -> xlio.edit.NoteBox:
    """Where Excel draws the box of a note it adds to a cell.

    ``xlformat.note_metrics`` on the sheet's columns and rows. A merged cell's box is measured
    from its area's first row and last column, as Excel measures it.
    """
    for r1, c1, r2, c2 in layout.merges:
        if r1 <= row <= r2 and c1 <= column <= c2:
            row, column = r1, c2
            break
    widths = {c: col.file_width for c, col in layout.columns.items() if col.file_width is not None}
    hidden_columns = [c for c, col in layout.columns.items() if col.hidden]
    heights = {r: info.height for r, info in layout.rows.items() if info.height is not None}
    hidden_rows = [r for r, info in layout.rows.items() if info.hidden]
    metrics = xlformat.note_metrics(
        row,
        column,
        column_widths=widths,
        row_heights=heights,
        hidden_columns=hidden_columns,
        hidden_rows=hidden_rows,
        base_col_width=layout.base_width,
        default_col_width=layout.default_width,
        default_row_height=layout.drawn_row_height(),
        normal_font=layout.normal,
        platform=layout.platform,
    )
    return xlio.edit.NoteBox(
        metrics.anchor, metrics.left, metrics.top, metrics.width, metrics.height
    )


def sheet_grid(layout: Layout) -> xlformat.SheetGrid:
    """The sheet's columns and rows as Excel walks them to place a drawing (xlformat's grid)."""
    widths = {c: col.file_width for c, col in layout.columns.items() if col.file_width is not None}
    return xlformat.SheetGrid(
        column_widths=widths,
        row_heights={r: info.height for r, info in layout.rows.items() if info.height is not None},
        hidden_columns=[c for c, col in layout.columns.items() if col.hidden],
        hidden_rows=[r for r, info in layout.rows.items() if info.hidden],
        base_col_width=layout.base_width,
        default_col_width=layout.default_width,
        default_row_height=layout.drawn_row_height(),
        normal_font=layout.normal,
        platform=layout.platform,
    )


class LineSizes:
    """Each sheet's column widths and row heights in points, as xlio's copies measure them.

    ``column_width(sheet, column)`` and ``row_height(sheet, row)`` (1-based; a hidden line is
    0), from ``data`` on ``platform``, each sheet's grid built once when first asked for.
    """

    def __init__(self, data: bytes, platform: PlatformName) -> None:
        self._data, self._platform = data, platform
        self._grids: dict[str, xlformat.SheetGrid] = {}

    def _grid(self, sheet: str) -> xlformat.SheetGrid:
        if sheet not in self._grids:
            self._grids[sheet] = sheet_grid(Layout(self._data, sheet, self._platform))
        return self._grids[sheet]

    def column_width(self, sheet: str, column: int) -> float:
        grid = self._grid(sheet)
        return grid.column_left(column + 1) - grid.column_left(column)

    def row_height(self, sheet: str, row: int) -> float:
        grid = self._grid(sheet)
        return grid.row_top(row + 1) - grid.row_top(row)


def drawn_box(layout: Layout, anchor: xlio.Anchor) -> tuple[int, int, int, int] | None:
    """The left, top, width and height, in EMUs, of a drawing the file anchors so.

    ``None`` for an anchor that lacks what its kind has.
    """
    grid = sheet_grid(layout)

    def corner(m: xlio.Marker) -> tuple[int, int]:
        return (
            round(grid.column_left(m.column + 1) * 12700) + m.column_offset,
            round(grid.row_top(m.row + 1) * 12700) + m.row_offset,
        )

    start = anchor.pos if anchor.from_ is None else corner(anchor.from_)
    if start is None:
        return None
    if anchor.to is not None:
        end = corner(anchor.to)
        return *start, max(end[0] - start[0], 0), max(end[1] - start[1], 0)
    return None if anchor.ext is None else (*start, *anchor.ext)


def picture_box(
    layout: Layout, row: int, column: int, width: int, height: int, offset: tuple[int, int] = (0, 0)
) -> xlio.edit.DrawingBox:
    """Where Excel puts a picture it inserts at a cell, ``width`` by ``height`` EMUs.

    ``offset``: how far right of the cell's corner and below it, in EMUs.

    A two-cell anchor, ``edit_as="oneCell"``, from the cell's top-left corner (captures
    ``picture_add`` in xlio and ``picture_dialog``, both platforms); its far corner and the
    picture's position from the sheet's columns and rows on the platform, through
    ``xlformat.SheetGrid.anchor``.
    """
    found = sheet_grid(layout).anchor(
        row, column, width / 12700, height / 12700,
        column_offset=offset[0] / 12700, row_offset=offset[1] / 12700,
    )  # fmt: skip
    anchor = xlio.Anchor(
        "twoCell", from_=xlio.Marker(*found.from_), to=xlio.Marker(*found.to), edit_as="oneCell"
    )
    return xlio.edit.DrawingBox(anchor, found.left, found.top, found.width, found.height)
