"""Columns and rows as Excel lays them out: widths, heights, fitting (private module).

The edits go to xlio's writers (``xlio.edit.Sheet.set_columns``, ``set_rows``); the units and
the fitting come from xlformat, in the workbook's Normal font for the workbook's platform.
"""

from __future__ import annotations

import io
import math
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from decimal import ROUND_FLOOR, ROUND_HALF_UP, Decimal

import xlformat
import xlio

from xlcraft._measure import Measure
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


# The room Excel leaves on the left of a pivot table's label, by the Normal font, in device units:
# a label's at the outermost level and the next three, and a subtotal's at the second (its indent).
# Capture pivot_label_widths; a font not in it takes Calibri 11's, by its size.
_ROOMS: dict[str, dict[tuple[str, float], tuple[tuple[int, int, int, int], int]]] = {
    "windows": {
        ("Calibri", 11): ((13, 26, 39, 52), 10), ("Arial", 10): ((14, 31, 48, 66), 12),
        ("Calibri", 14): ((18, 36, 54, 72), 12), ("Aptos Narrow", 11): ((13, 26, 39, 52), 10),
        ("Aptos Narrow", 12): ((13, 26, 39, 52), 9), ("Arial", 12): ((16, 33, 50, 68), 13),
        ("Times New Roman", 11): ((14, 31, 48, 66), 12), ("Verdana", 10): ((14, 34, 54, 75), 16),
    },
    "mac": {
        ("Calibri", 11): ((12, 22, 33, 43), 7), ("Arial", 10): ((11, 23, 36, 48), 10),
        ("Calibri", 14): ((14, 28, 43, 57), 9), ("Aptos Narrow", 11): ((12, 22, 33, 43), 7),
        ("Aptos Narrow", 12): ((12, 22, 33, 43), 7), ("Arial", 12): ((13, 26, 40, 53), 10),
        ("Times New Roman", 11): ((12, 25, 39, 52), 10), ("Verdana", 10): ((12, 29, 45, 61), 13),
    },
}  # fmt: skip


class Layout:
    """A sheet's columns, rows, merges and defaults as the edited package holds them."""

    def __init__(
        self, data: bytes, sheet: str, platform: PlatformName, *, strict: bool = False
    ) -> None:
        """``strict``: a fit asked for, which a font without a measured face stops (_measure)."""
        self.platform = platform
        self.measure = Measure(platform, strict=strict)
        with xlio.open(io.BytesIO(data)) as book:
            styles = book.styles
            normal = next((s for s in styles.cell_styles if s.builtin_id == 0), None)
            xf = normal.xf_id if normal is not None else 0
            style_formats = styles.cell_style_formats
            font = style_formats[xf].font if xf < len(style_formats) else None
            named = font_spec(font) or xlformat.Font("Calibri", 11.0)
            self.normal = self.measure.font(named) or named  # the face Excel draws for it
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
            # the fonts of rows and columns with a style of their own (xlformat's items 118, 119)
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
            self.records = {(c.row, c.column) for c in s.cells()}
            self.last_row = max((r for r, _ in self.records), default=0)
            self.last_column = max((c for _, c in self.records), default=0)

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
        return 0.75 if _platform_name(self.platform) == "windows" else 1.0

    def label_room(self, level: int, *, subtotal: bool = False) -> float:
        """The points Excel leaves beside a pivot table's label ``level`` levels down.

        With ``subtotal``, beside a subtotal at the bottom of its group: the indent alone.
        """
        known = _ROOMS[_platform_name(self.platform)]
        size = float(self.normal.size)
        found = known.get((self.normal.name, size))
        scale = 1.0
        if found is None:
            found, scale = known["Calibri", 11], size / 11
        levels, indent = found
        if subtotal:
            units = float(indent * level)
        elif level < len(levels):
            units = levels[level]
        else:
            units = levels[-1] + (levels[-1] - levels[0]) / 3 * (level - 3)
        return math.floor(units * scale) * self.device_unit()

    def general_width(self, characters: int) -> float:
        """The points Excel widens a column to for a General number ``characters`` long.

        Every character counts as a digit of the Normal font, with autofit's padding
        (``2 * ceil(d / 4) + 3`` device units): captures ``layout_accept`` (Mac: 10 characters
        11.16 wide, ``1.23457E+11`` 12.16) and ``enter_accept`` (Windows: 12).
        """
        unit = self.device_unit()
        digit = round(self._metrics(1).digit_width / unit)
        return (characters * digit + 2 * math.ceil(digit / 4) + 3) * unit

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
        cells: Iterable[tuple[str, xlio.CellFormat, float | None]],
        *,
        drop_down: bool = False,
    ) -> float | None:
        """The points autofit gives a column holding ``cells``; ``None``: nothing to show.

        Each cell is its text, its format and, for a wrapped cell, the width in dialog units its
        lines are laid out at (``None`` measures each line of the text whole). A wrapped cell
        gives its widest line as xlformat's ``wrap_lines`` lays it out for AutoFit.
        ``drop_down``: the cells draw a drop-down button, which xlformat adds to each line.
        """
        widest: float | None = None
        for text, fmt, wrap_width in cells:
            if not text:
                continue
            font = font_spec(fmt.font)
            alignment = fmt.alignment
            if wrap_width is not None and alignment is not None and alignment.wrap_text:
                width = self.measure.wrapped(text, wrap_width, font, self.normal)
            else:
                widths = [
                    xlformat.autofit_width(
                        line,
                        font,
                        normal_font=self.normal,
                        platform=self.platform,
                        drop_down=drop_down,
                    )
                    for line in text.split("\n")
                    if line
                ]
            for width in widths:
                widest = width if widest is None else max(widest, width)
        return widest

    def text_points(self, text: str, fmt: xlio.CellFormat) -> float:
        """A text's own width in points, its widest line, without the cell's padding.

        As xlformat's ``text_width`` measures it.
        """
        font = font_spec(fmt.font)
        return max(
            (xlformat.text_width(line, font, platform=self.platform) for line in text.split("\n")),
            default=0.0,
        )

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
        (xlformat's item 118: a ``thickBot`` mark's device unit goes into the descent).
        """
        fonts = [f for _, _, fmt in cells if (f := font_spec(fmt.font)) is not None]
        return xlformat.row_metrics(
            self.normal, cell_fonts=fonts, platform=self.platform, row_font=row_font,
            thick_top=thick_top, thick_bottom=thick_bottom,
        ).file_descent  # fmt: skip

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
        items 117 and 118).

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
        return xlformat.autofit_height(
            row_cells,
            normal_font=self.normal,
            platform=self.platform,
            thick_top=thick_top,
            thick_bottom=thick_bottom,
            row_font=row_font,
        )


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


def picture_box(
    layout: Layout, row: int, column: int, width: int, height: int
) -> xlio.edit.PictureBox:
    """Where Excel puts a picture it inserts at a cell, ``width`` by ``height`` EMUs.

    A two-cell anchor, ``edit_as="oneCell"``, from the cell's top-left corner (captures
    ``picture_add`` in xlio and ``picture_dialog``, both platforms); its far corner and the
    picture's position from the sheet's columns and rows on the platform, through
    ``xlformat.SheetGrid.anchor``.
    """
    found = sheet_grid(layout).anchor(row, column, width / 12700, height / 12700)
    anchor = xlio.Anchor(
        "twoCell", from_=xlio.Marker(*found.from_), to=xlio.Marker(*found.to), edit_as="oneCell"
    )
    return xlio.edit.PictureBox(anchor, found.left, found.top, found.width, found.height)
