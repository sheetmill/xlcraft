"""Charts' caches written again where an edit or a recalculation changed what they show (private).

A chart part keeps, beside each reference, the values it last read (``numCache``, ``strCache``,
``multiLvlStrCache``). At a save, each series whose reference an edit moved, or whose cells read
otherwise now than in the file as opened (values, number formats, hidden lines), is given the cache
Excel writes from those cells (capture ``chart_caches``, both platforms):

- a value cache's ``formatCode`` is its cells' number format; a cell of another format gives its
  point a ``formatCode`` of its own; a blank cell writes no point; ``#N/A`` is written as ``#N/A``,
  any other error and a text as ``0``, a logical as ``1`` or ``0``;
- a text cache holds each cell's text as shown;
- a multi-level cache holds one level a column, the innermost first, each with the labels written;
- with ``plotVisOnly``, a hidden row's or column's point leaves the cache, the points after it
  numbered on, and ``ptCount`` counts the cells shown.

A pivot chart's caches are left as stored: its table's refresh writes them otherwise (capture
``pivot_chart_refresh``: references over the grand total row, caches without it, the name
``Total``), which xlcraft does not write yet. A series the file gives no cache (a file another
program wrote) is given none, unless an edit moved its reference. Every other cache is kept as
stored: a save without edits keeps them all, a stale one included (Excel rewrites those on its own
save: a listed difference), and so does a reference this workbook's cells cannot give (another
workbook's, ``#REF!``, a literal, a defined name), reported as ``chart.cache_kept`` where it may
read what an edit changed.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Iterator
from dataclasses import dataclass
from typing import Any

import xlformat
import xlio
import xlrecalc

from xlcraft import _chart_refs, _reading
from xlcraft._refs import area

Cache = xlio.NumCache | xlio.StrCache | xlio.MultiLevelStrCache
# Built-in number formats a cache writes otherwise than the styles' table spells them: the short
# date as the system's (m/d/yyyy on Windows); the rest
# as spelled, then escaped as every code is (cache_format).
_CACHED_BUILTINS = {14: "m/d/yyyy"}
_ESCAPED = frozenset("-() ")
_AREA = re.compile(
    r"(?:'((?:[^']|'')+)'|([^'!(),\s]+))!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)"
)


@dataclass(frozen=True, slots=True)
class _Cell:
    value: Any  # a float, str, bool, error text (``#N/A``) as ``_Error``, or None (blank)
    format: str
    shown: bool


@dataclass(frozen=True, slots=True)
class _Error:
    text: str


class Cells:
    """A workbook's cells as a chart reads them: values, number formats, hidden lines.

    ``engine``: the values as computed now; without it, the values the file holds.
    """

    def __init__(self, data: bytes, engine: xlrecalc.Workbook | None = None) -> None:
        self.book = _reading.book(data)
        self._engine = engine
        self._formats = self.book.styles.cell_formats
        self._custom = dict(self.book.styles.number_formats)
        self.date1904 = bool(getattr(self.book, "date1904", False))
        self._sheets: dict[str, tuple[set[int], set[int]] | None] = {}

    def _sheet(self, name: str) -> tuple[set[int], set[int]] | None:
        """A worksheet's hidden rows and columns; ``None`` for another kind of sheet, or none."""
        if name not in self._sheets:
            try:
                sheet = self.book.sheet(name)
            except KeyError:
                sheet = None
            if sheet is None:
                self._sheets[name] = None
            else:
                if sheet.kind != "worksheet":
                    self._sheets[name] = None
                else:
                    rows = {r for r, f in sheet.rows.items() if f.hidden}
                    columns = {
                        c for span in sheet.columns if span.hidden
                        for c in range(span.min, span.max + 1)
                    }  # fmt: skip
                    self._sheets[name] = (rows, columns)
        return self._sheets[name]

    def area(self, sheet: str, ref: str) -> list[list[_Cell]] | None:
        """The cells of one area, row by row; ``None`` where the sheet is not a worksheet."""
        held = self._sheet(sheet)
        if held is None:
            return None
        hidden_rows, hidden_columns = held
        plain = ref.replace("$", "")
        r1, c1, r2, c2 = area(plain)
        stored = {(c.row, c.column): c for c in _reading.cells(self.book, sheet, plain)}
        computed = None
        if self._engine is not None:
            quoted = sheet.replace("'", "''")
            computed = self._engine.values(f"'{quoted}'!{plain}")
        out = []
        for r in range(r1, r2 + 1):
            line = []
            for c in range(c1, c2 + 1):
                cell = stored.get((r, c))
                value: Any = cell.value if cell is not None else None
                if computed is not None:
                    value = computed[r - r1][c - c1]
                line.append(_Cell(
                    _plain(value),
                    cache_format(self._format(cell.style if cell is not None else None)),
                    r not in hidden_rows and c not in hidden_columns,
                ))  # fmt: skip
            out.append(line)
        return out

    def _format(self, style: int | None) -> str:
        """A cell's number format as the styles give it."""
        if style is None or not 0 <= style < len(self._formats):
            return "General"
        f = self._formats[style]
        if f.number_format is not None:
            return str(f.number_format)
        code = f.number_format_id or 0
        if code in self._custom:
            return self._custom[code]
        return _CACHED_BUILTINS.get(code) or xlformat.BUILTIN_FORMATS.get(code, "General")


def cache_format(code: str) -> str:
    r"""A number format as a cache writes it, its literal characters escaped.

    ``-``, ``(``, ``)`` and a space are escaped where they stand for themselves (``mmm\-yy``,
    ``#,##0_);\(#,##0\)``), as Excel writes them (capture ``chart_caches``: ``# ?/?`` as
    ``#\ ?/?``); quoted texts, ``[...]`` sections, and a character after ``_``, ``*``
    or ``\`` are kept as they are.
    """
    out, i = [], 0
    while i < len(code):
        ch = code[i]
        if ch == '"':
            end = code.find('"', i + 1)
            end = len(code) - 1 if end < 0 else end
            out.append(code[i : end + 1])
            i = end + 1
        elif ch == "[":
            end = code.find("]", i + 1)
            end = len(code) - 1 if end < 0 else end
            out.append(code[i : end + 1])
            i = end + 1
        elif ch in "_*\\" and i + 1 < len(code):
            out.append(code[i : i + 2])
            i += 2
        else:
            out.append("\\" + ch if ch in _ESCAPED else ch)
            i += 1
    return "".join(out)


def _plain(value: Any) -> Any:
    if isinstance(value, xlrecalc.ErrorValue | xlio.ErrorCode):
        return _Error(str(value.text if isinstance(value, xlrecalc.ErrorValue) else value))
    if isinstance(value, int) and not isinstance(value, bool):
        return float(value)
    return value


def _areas(reference: str) -> list[tuple[str, str]] | None:
    """A reference's areas as (sheet, range); ``None`` where this workbook's cells can't give it."""
    text = reference.strip()
    if text.startswith("(") and text.endswith(")"):
        text = text[1:-1]
    if "[" in text or "#REF!" in text:
        return None
    out = []
    pos = 0
    for m in _AREA.finditer(text):
        if text[pos : m.start()].strip(", ") or (pos and "," not in text[pos : m.start()]):
            return None
        sheet = m[1].replace("''", "'") if m[1] is not None else m[2]
        out.append((sheet, m[3]))
        pos = m.end()
    if not out or text[pos:].strip():
        return None
    return out


def number_text(value: float) -> str:
    """A number as a cache writes it, from the value alone.

    Seventeen significant digits (``.17g``), in Excel's exponent form below 0.1
    (``3.5000000000000003E-2``); a whole number as one.

    Excel writes a cache's number as its cell stores it, and keeps how the value came in, so no
    rule from the value gives it every time (constants are stored at 17 digits too): the number is
    the same, its spelling a known deviation.
    """
    if value.is_integer() and abs(value) < 1e15:
        return str(int(value))
    text = format(value, ".17g")
    if value != 0 and abs(value) < 0.1 and "e" not in text:
        mantissa, exponent = format(value, ".16e").split("e")
        return f"{mantissa.rstrip('0').rstrip('.')}E{int(exponent)}"
    mantissa, _, exponent = text.partition("e")
    return mantissa if not exponent else f"{mantissa}E{int(exponent):+d}"


def compute(
    source: xlio.ChartData,
    reference: str,
    cells: Cells,
    *,
    visible_only: bool,
    x_values: bool = False,
    name: bool = False,
) -> Cache | None:
    """The cache Excel writes for ``source`` reading ``reference``; ``None``: not computable.

    ``x_values``: the data is a scatter chart's x values, which a text among them turns into a
    text cache (capture ``chart_caches``, ``set_text``). ``name``: it is a series' name, written
    though its cell is hidden.
    """
    areas = _areas(reference)
    if areas is None or source.type not in ("numRef", "strRef", "multiLvlStrRef"):
        return None
    grids = []
    for sheet, ref in areas:
        grid = cells.area(sheet, ref)
        if grid is None:
            return None
        grids.append(grid)
    if source.type == "multiLvlStrRef":
        return _multi_level(grids, cells, visible_only)
    if name and len(grids) == 1:  # one point: the texts of the cells, by a space (chart_shapes)
        shown = [_shown(c, cells) for row in grids[0] for c in row if c.value is not None]
        return xlio.StrCache(1, (xlio.CachePoint(0, " ".join(shown)),) if shown else ())
    if not _captured_shape(grids, name=name):
        return None
    line = [cell for grid in grids for cell in _line(grid)]
    if visible_only and not name:  # a series' name is written though its cell is hidden
        line = [cell for cell in line if cell.shown]
    texts = x_values and any(isinstance(cell.value, str) for cell in line)
    if source.type == "strRef" or texts:
        points = tuple(
            xlio.CachePoint(i, _shown(cell, cells)) for i, cell in enumerate(line)
            if cell.value is not None
        )  # fmt: skip
        return xlio.StrCache(len(line), points)
    return _numbers(line)


def _captured_shape(grids: list[list[list[_Cell]]], *, name: bool) -> bool:
    """Whether a reference's shape is one the captures settle: areas each a line of cells.

    A name is any (written by :func:`compute` as one point). Data over rows and columns at once
    in a single-level reference (``strRef``, ``numRef``) is written in a form no capture shows:
    Excel's own save turns such categories into a multi-level reference (``chart_shapes``).
    """
    if name:
        return True
    return all(len(grid) == 1 or all(len(row) == 1 for row in grid) for grid in grids)


def _line(grid: list[list[_Cell]]) -> Iterator[_Cell]:
    """A grid's cells in a series' order: down a column, or along a row, row by row."""
    for row in grid:
        yield from row


def _numbers(line: list[_Cell]) -> xlio.NumCache:
    """A value cache, its ``formatCode`` the second cell's format, whatever the others'.

    Capture ``chart_shapes``: the most common format and the first cell's lose to it; so in
    ``chart_caches``' column of a format a cell.
    """
    code = line[1].format if len(line) > 1 else line[0].format if line else "General"
    points = []
    for i, cell in enumerate(line):
        value = cell.value
        if value is None:
            continue
        if isinstance(value, bool):
            text, number = ("1", 1.0) if value else ("0", 0.0)
        elif isinstance(value, float):
            text, number = number_text(value), value
        elif isinstance(value, _Error) and value.text == "#N/A":
            text, number = "#N/A", None
        else:  # another error, or a text
            text, number = "0", 0.0
        own = cell.format if cell.format != code else None
        points.append(xlio.CachePoint(i, text, number, own))
    return xlio.NumCache(code, len(line), tuple(points))


def _shown(cell: _Cell, cells: Cells) -> str:
    value = cell.value
    if isinstance(value, str):
        return value
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, _Error):
        return value.text
    return xlformat.format_value(value, cell.format, date1904=cells.date1904)


def _multi_level(grids: list[list[list[_Cell]]], cells: Cells, visible_only: bool) -> Cache | None:
    """A multi-level cache: a level a line along the shorter side, the innermost first.

    The points go along the longer side (capture ``chart_shapes``: three columns by five rows,
    five by three, two rows of labels); ``None`` for a square or several areas, which no
    capture shows.
    """
    if len(grids) != 1 or not grids[0] or len(grids[0]) == len(grids[0][0]):
        return None
    grid = grids[0]
    if len(grid) < len(grid[0]):  # levels by rows: the points along the columns
        grid = [list(column) for column in zip(*grid, strict=True)]
    rows = [row for row in grid if row and (row[0].shown or not visible_only)]
    columns = len(grid[0]) if grid else 0
    levels = [  # the innermost labels first
        tuple(
            xlio.CachePoint(i, _shown(row[c], cells)) for i, row in enumerate(rows)
            if row[c].value is not None
        )
        for c in reversed(range(columns))
    ]  # fmt: skip
    return xlio.MultiLevelStrCache(len(rows), tuple(levels))


def same(one: Cache | None, other: Cache | None) -> bool:
    """Whether two caches write the same: counts, formats, and each point's index and text."""
    if one is None or other is None or type(one) is not type(other):
        return one is other
    if (
        isinstance(one, xlio.NumCache) and isinstance(other, xlio.NumCache)
        and one.format_code != other.format_code
    ):  # fmt: skip
        return False
    if one.count != other.count:
        return False
    levels = one.levels if isinstance(one, xlio.MultiLevelStrCache) else (one.points,)
    others = other.levels if isinstance(other, xlio.MultiLevelStrCache) else (other.points,)
    return [[(p.idx, p.text, p.format_code) for p in lv] for lv in levels] == [
        [(p.idx, p.text, p.format_code) for p in lv] for lv in others
    ]


def _sources(chart: xlio.Chart) -> Iterator[xlio.ChartData]:
    for series in chart.series:
        for source in (series.tx, series.cat, series.val, series.x_val, series.y_val,
                       series.bubble_size):  # fmt: skip
            if source is not None and source.reference is not None:
                yield source


def rewrite(
    package: xlio.edit.Package,
    now: bytes,
    engine: xlrecalc.Workbook | None,
    opened: bytes | None,
    kept: Callable[[str, list[str]], None],
) -> None:
    """Give each series an edit or a recalculation reached the cache Excel writes (module doc).

    ``now``: the package as it is saved, ``engine`` its values; ``opened``: the file as opened.
    ``kept`` is told each chart whose references this workbook's cells cannot give, by its sheet.
    """
    if not _chart_refs.chart_parts(_reading.book(now).parts):
        return
    charts = _chart_refs.shown(now)
    before_charts = _chart_refs.shown(opened) if opened is not None else {}
    before_sources = {
        (c.part, s.where): s for held in before_charts.values() for c in held for s in _sources(c)
    }  # fmt: skip
    current = Cells(now, engine)
    then = Cells(opened) if opened is not None else None
    for sheet, held in charts.items():
        unknown: list[str] = []
        for chart in held:
            if chart.pivot_source is not None:
                continue  # its table writes it: references with the grand total, a name "Total"
            visible = chart.plot_vis_only is not False
            x_values = {s.x_val.where for s in chart.series if s.x_val is not None}
            for source in _sources(chart):
                assert source.reference is not None
                xs = source.where in x_values
                named_data = source.where.rsplit("/", 1)[-1] == "tx"
                made = compute(source, source.reference, current, visible_only=visible,
                               x_values=xs, name=named_data)  # fmt: skip
                if made is None:
                    areas = _areas(source.reference)
                    reached = (
                        _named(source.reference) if areas is None
                        else then is None or any(
                            current.area(*a) != then.area(*a) for a in areas
                        )
                    )  # fmt: skip
                    if reached and source.cache is not None:
                        named = chart.frame.name if chart.frame is not None else None
                        unknown.append(named or chart.part)
                    continue
                old = before_sources.get((chart.part, source.where))
                moved = old is None or old.reference != source.reference
                if source.cache is None and not moved:
                    continue  # a series the file gives no cache keeps none
                if not moved and old is not None and then is not None:
                    was = compute(old, source.reference, then, visible_only=visible,
                                  x_values=xs, name=named_data)  # fmt: skip
                    if same(was, made):
                        continue  # nothing this session changed reaches it
                if isinstance(made, xlio.StrCache) and source.type == "numRef":
                    package.chart(chart.part).set_data(
                        source.where, "strRef", reference=source.reference, cache=made
                    )
                elif not same(made, source.cache):
                    package.chart(chart.part).set_cache(source.where, made)
        if unknown:
            kept(sheet, sorted(set(unknown)))


def _named(reference: str) -> bool:
    """Whether a reference may be a defined name's: neither another workbook's nor ``#REF!``."""
    return "[" not in reference and "#REF!" not in reference
