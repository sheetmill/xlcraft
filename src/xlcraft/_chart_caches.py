"""Charts' caches written again where an edit or a recalculation changed what they show (private).

A chart part keeps, beside each reference, the values it last read (``numCache``, ``strCache``,
``multiLvlStrCache``). At a save, each series whose reference an edit moved, or whose cells read
otherwise now than in the file as opened (values, number formats, hidden lines), is given the cache
Excel writes from those cells (capture ``chart_caches``, both platforms):

- a value cache's ``formatCode`` is its cells' number format; a cell of another format gives its
  point a ``formatCode`` of its own; a blank cell writes no point; ``#N/A`` is written as ``#N/A``,
  any other error and a text as ``0``, a logical as ``1`` or ``0``;
- a text cache holds each cell's text as its format shows it, and no point where it shows none;
- a multi-level cache holds one level a column, the innermost first, each with the labels written;
- with ``plotVisOnly``, a hidden row's or column's point leaves the cache, the points after it
  numbered on, and ``ptCount`` counts the cells shown.

A pivot chart (``pivotSource``) is written from its table, where an edit or a refresh changed the
table's place or cells (captures ``pivot_chart_refresh`` and ``pivot_chart_shapes``, both
platforms): for a table of one row field, a series a value column (``_pivot_form``) reads the item
rows and the grand total row where there is one (``P!$A$4:$A$8`` for four items), its caches hold
the items alone, in the table's order, and its name is cached as ``Total`` (one value), as its
header's text (several values) or as its column item (a column field); a chart of fewer series
gains them as Excel adds them. A pivot chart whose table an edit removed is a plain chart
holding its last values as literals, or, where it had no caches, its references without any (xlio's
capture ``pivot_chart_unlink``), and is left so. A pivot chart of
a table laid out otherwise (two row or column fields, a column field beside several values, several
values or a column field without the grand totals, values on the rows), or of more series than
its table gives, keeps its caches, reported as ``chart.cache_kept``. A series the file gives no
cache (a file another program wrote) is given none, unless an edit moved its reference. Every
other cache is kept as stored: a save without edits keeps them all, a stale one included (Excel
rewrites those on its own save: a listed difference), and so does a reference this workbook's
cells cannot give (another workbook's, ``#REF!``, a literal, a defined name), reported as
``chart.cache_kept`` where it may read what an edit changed.
"""

from __future__ import annotations

import html
import re
from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass
from typing import Any

import xlformat
import xlio
import xlrecalc

from xlcraft import _chart_refs, _reading
from xlcraft._chart_reach import Reach
from xlcraft._lost import quoted
from xlcraft._refs import address, area
from xlcraft._viewer import EN_US, Viewer

Cache = xlio.NumCache | xlio.StrCache | xlio.MultiLevelStrCache
# Built-in number formats a cache writes otherwise than the styles' table spells them: the short
# date, alone or with a time, as the system's (m/d/yyyy on Windows); the rest as spelled, then
# escaped as every code is (cache_format).
_CACHED_BUILTINS = (14, 22)  # as xlformat spells them on the platform: m/d/yy on the Mac (captures
# chart_data_rule, the Mac's dates_first cases, and chart_cache_formats)
_ESCAPED = frozenset("-() ")
_AREA = re.compile(
    r"(?:'((?:[^']|'')+)'|([^'!(),\s]+))!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)"
)


@dataclass(frozen=True, slots=True)
class _Cell:
    value: Any  # a float, str, bool, error text (``#N/A``) as ``_Error``, or None (blank)
    format: str  # as the cell shows it
    code: str  # as a cache holds it
    shown: bool


@dataclass(frozen=True, slots=True)
class _Error:
    text: str


class Cells:
    """A workbook's cells as a chart reads them: values, number formats, hidden lines.

    ``engine``: the values as computed now; without it, the values the file holds.
    ``references``, ``areas``: those that will be read, so that each sheet is read once for all.
    """

    def __init__(
        self,
        data: bytes,
        engine: xlrecalc.Workbook | None = None,
        viewer: Viewer = EN_US,
        references: Iterable[str] = (),
        areas: Iterable[tuple[str, str]] = (),
    ) -> None:
        self._wanted: dict[str, set[str]] = {}
        for sheet, ref in areas:
            self._wanted.setdefault(sheet, set()).add(ref.replace("$", ""))
        for reference in references:
            for sheet, ref in _areas(reference) or ():
                self._wanted.setdefault(sheet, set()).add(ref.replace("$", ""))
        self._held: dict[str, dict[tuple[int, int], xlio.Cell]] = {}
        self._areas_read: dict[tuple[str, str], list[list[_Cell]]] = {}
        self.book = _reading.book(data)
        self._engine = engine
        self.viewer = viewer
        self._builtins = _builtins(viewer)
        self._formats = self.book.styles.cell_formats
        self._custom = dict(self.book.styles.number_formats)
        self.date1904 = bool(self.book.properties.date1904)
        self._sheets: dict[str, tuple[set[int], set[int]] | None] = {}
        self._line_styles: dict[str, tuple[dict[int, int], list[xlio.ColumnRange]]] = {}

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

    def _worksheet(self, name: str) -> bool:
        try:
            return self.book.sheet(name).kind == "worksheet"
        except KeyError:
            return False

    def _line_style(self, sheet: str, row: int, column: int) -> int | None:
        """The format of a cell the file does not hold: its row's, else its column's."""
        if sheet not in self._line_styles:
            held = self.book.sheet(sheet)
            rows = {r: f.style for r, f in held.rows.items()
                    if f.custom_format and f.style is not None}  # fmt: skip
            self._line_styles[sheet] = rows, [c for c in held.columns if c.style]
        rows, columns = self._line_styles[sheet]
        if row in rows:
            return rows[row]
        return next((c.style for c in columns if c.min <= column <= c.max), None)

    def _stored(self, sheet: str, plain: str) -> dict[tuple[int, int], xlio.Cell]:
        """The cells the file holds in one area, the sheet read once for every area expected."""
        wanted = self._wanted.get(sheet, set())
        r1, c1, r2, c2 = area(plain)
        if not any(
            t <= r1 and left <= c1 and r2 <= b and c2 <= right
            for t, left, b, right in map(area, wanted)
        ):
            return {(c.row, c.column): c for c in _reading.cells(self.book, sheet, plain)}
        if sheet not in self._held:
            rows: dict[int, list[tuple[int, int]]] = {}  # each column's, by the areas over it
            for r1, c1, r2, c2 in {area(ref) for ref in wanted}:
                for column in range(c1, c2 + 1):
                    rows.setdefault(column, []).append((r1, r2))
            self._held[sheet] = {
                (c.row, c.column): c
                for c in _reading.cells(self.book, sheet)
                if c.column in rows and any(r1 <= c.row <= r2 for r1, r2 in rows[c.column])
            }
        return self._held[sheet]

    def area(self, sheet: str, ref: str) -> list[list[_Cell]] | None:
        """The cells of one area, row by row; ``None`` where the sheet is not a worksheet."""
        plain = ref.replace("$", "")
        if sheet in self._wanted and sheet not in self._sheets and self._worksheet(sheet):
            self._stored(sheet, plain)  # first: the rows are read in the same pass
        held = self._sheet(sheet)
        if held is None:
            return None
        hidden_rows, hidden_columns = held
        if (sheet, plain) in self._areas_read:
            return self._areas_read[sheet, plain]
        r1, c1, r2, c2 = area(plain)
        stored = self._stored(sheet, plain)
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
                style = cell.style if cell is not None else self._line_style(sheet, r, c)
                code = self._format(style)
                line.append(_Cell(
                    _plain(value),
                    cache_format(code),
                    cache_format(self.viewer.file_code(self._builtin(style), code)),
                    r not in hidden_rows and c not in hidden_columns,
                ))  # fmt: skip
            out.append(line)
        self._areas_read[sheet, plain] = out
        return out

    def _builtin(self, style: int | None) -> int | None:
        """The built-in format a cell names by its id alone; ``None`` for a code of the file's."""
        if style is None or not 0 <= style < len(self._formats):
            return 0
        f = self._formats[style]
        code = f.number_format_id or 0
        return None if f.number_format is not None or code in self._custom else code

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
        return self._builtins.get(code) or xlformat.BUILTIN_FORMATS.get(code, "General")


def _builtins(viewer: Viewer) -> dict[int, str]:
    """The built-in formats as the viewer shows them, where they are not the en-US table's."""
    out = {c: viewer.builtin_format(c) for c in _CACHED_BUILTINS}
    if not viewer.usual:
        for c, usual in xlformat.BUILTIN_FORMATS.items():
            if (own := viewer.builtin_format(c)) != xlformat.builtin_format(
                c, platform=viewer.platform
            ) and own != usual:
                out[c] = own
    return out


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
    labels: bool = False,
    name: bool = False,
    points_down: bool | None = None,
) -> Cache | None:
    """The cache Excel writes for ``source`` reading ``reference``; ``None``: not computable.

    ``x_values``: the data is a scatter chart's x values, which a text among them turns into a
    text cache (capture ``chart_caches``, ``set_text``). ``labels``: it is a series' categories,
    which a text among them turns into one too, whatever reference another program gave them
    (openpyxl's are ``numRef``; capture ``chart_cache_formats``). ``name``: it is a series' name,
    written though its cell is hidden. ``points_down``: whether the points of several levels of
    labels go down the rows, where that is known; by the labels' shape otherwise.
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
        return _multi_level(grids, cells, visible_only, points_down)
    if name and len(grids) == 1:  # one point: the texts of the cells, by a space (chart_shapes)
        shown = [t for row in grids[0] for c in row if (t := _shown(c, cells))]
        return xlio.StrCache(1, (xlio.CachePoint(0, " ".join(shown)),) if shown else ())
    if not _captured_shape(grids, name=name):
        return None
    line = [cell for grid in grids for cell in _line(grid)]
    if visible_only and not name:  # a series' name is written though its cell is hidden
        line = [cell for cell in line if cell.shown]
    texts = (x_values or labels) and any(isinstance(cell.value, str) for cell in line)
    if source.type == "strRef" or texts:
        points = tuple(
            xlio.CachePoint(i, text) for i, cell in enumerate(line)
            if (text := _shown(cell, cells))
        )  # fmt: skip
        # labels end at the last that shows a text (captures chart_change, series_longer, and
        # chart_cache_formats), values at the last cell, blank or not
        count = points[-1].idx + 1 if points else len(line)
        return xlio.StrCache(count, points)
    return _numbers(line)


def name_inserted(reference: str, cells: Cells) -> xlio.StrCache | None:
    """A series' name as Excel caches it in a chart it inserts: a point a cell.

    Captures ``chart_label_blanks_more`` and ``_corners``, both platforms. Excel joins the cells'
    texts in one point where it writes the chart of a file again (:func:`compute`, ``name``).
    """
    areas = _areas(reference)
    grid = cells.area(*areas[0]) if areas is not None and len(areas) == 1 else None
    if grid is None:
        made = compute(xlio.ChartData("", "strRef"), reference, cells, visible_only=True, name=True)
        return made if isinstance(made, xlio.StrCache) else None
    shown = [_shown(cell, cells) for cell in _line(grid)]
    points = tuple(xlio.CachePoint(i, text) for i, text in enumerate(shown) if text)
    return xlio.StrCache(len(shown), points)


def _same_name(made: Cache, held: Cache | None) -> bool:
    """Whether a name's cache says what ``made`` does, a point a cell too."""
    if not isinstance(made, xlio.StrCache) or not isinstance(held, xlio.StrCache):
        return False
    return " ".join(p.text for p in made.points) == " ".join(p.text for p in held.points)


def one_line(reference: str) -> bool:
    """Whether a reference's areas are each cells of one row or one column."""
    for _, ref in _areas(reference) or ():
        r1, c1, r2, c2 = area(ref.replace("$", ""))
        if r1 != r2 and c1 != c2:
            return False
    return True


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
    ``chart_caches``' column of a format a cell. A blank second cell gives it too, by its own
    format, its row's or its column's (capture ``chart_cache_formats``).
    """
    code = line[1].code if len(line) > 1 else line[0].code if line else "General"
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
        own = cell.code if cell.code != code else None
        points.append(xlio.CachePoint(i, text, number, own))
    return xlio.NumCache(code, len(line), tuple(points))


def _shown(cell: _Cell, cells: Cells) -> str:
    """A cell's text as its format shows it: ``_(@_)`` puts a space on each side of a text.

    Empty for a blank cell, or a text its format hides (``;;;``): neither writes a point
    (capture ``chart_cache_formats``, both platforms).
    """
    value = cell.value
    if value is None:
        return ""
    if isinstance(value, _Error):
        return value.text
    return xlformat.format_value(
        value, cell.format, date1904=cells.date1904, **cells.viewer.options
    )


def _multi_level(
    grids: list[list[list[_Cell]]],
    cells: Cells,
    visible_only: bool,
    points_down: bool | None = None,
) -> Cache | None:
    """A multi-level cache: a level a line along the shorter side, the innermost first.

    The points go along the longer side (capture ``chart_shapes``: three columns by five rows,
    five by three, two rows of labels), or down the rows as ``points_down`` says (a chart inserted
    on three columns by three rows of labels, capture ``chart_label_blanks_corners``); ``None``
    for a square where it does not say, or for several areas, which no capture shows.
    """
    if len(grids) != 1 or not grids[0]:
        return None
    grid = grids[0]
    if points_down is None and len(grid) == len(grid[0]):
        return None
    if (
        not points_down if points_down is not None else len(grid) < len(grid[0])
    ):  # levels by rows: the points along the columns
        grid = [list(column) for column in zip(*grid, strict=True)]
    rows = [row for row in grid if row and (row[0].shown or not visible_only)]
    columns = len(grid[0]) if grid else 0
    levels = [  # the innermost labels first
        tuple(
            xlio.CachePoint(i, text) for i, row in enumerate(rows)
            if (text := _shown(row[c], cells))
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
        for bars in series.error_bars:  # custom amounts read from cells
            for source in (bars.plus, bars.minus):
                if source is not None and source.reference is not None:
                    yield source
        for source in (series.tx, series.cat, series.val, series.x_val, series.y_val,
                       series.bubble_size):  # fmt: skip
            if source is not None and source.reference is not None:
                yield source


def rewrite(
    settled: Callable[[], xlio.edit.Package],
    now: bytes,
    engine: xlrecalc.Workbook | None,
    opened: bytes | None,
    kept: Callable[[str, list[str]], None],
    viewer: Viewer = EN_US,
    updates: xlrecalc.CachedUpdates | None = None,
) -> set[str]:
    """Give each series an edit or a recalculation reached the cache Excel writes (module doc).

    ``now``: the package as it is saved, ``engine`` its values, ``updates`` what it writes;
    ``opened``: the file as opened. ``kept`` is told each chart whose references this workbook's
    cells cannot give, by its sheet. Returns the chart parts written.

    ``settled``: the package to write in, asked for before each change. xlio takes one change of
    an element until the package is written, so no earlier change of a chart may wait in it.

    The work follows what was reached: a series whose cells :class:`~xlcraft._chart_reach.Reach`
    finds as they were is passed over, and the sheets are read for the others alone, each once.
    """
    written: set[str] = set()
    book = _reading.book(now)
    if not _chart_refs.chart_parts(book.parts):
        return written
    first = _reading.book(opened) if opened is not None else None
    drawn = _chart_refs.drawn(book)
    # a chart whose part is as it was, reading cells alone: its references, from the part's bytes
    plain: dict[str, list[tuple[str, str]]] = {}
    for part in (p for parts in drawn.values() for p in parts):
        if first is not None and part in first.parts:
            data = book.parts.read(part)
            if data == first.parts.read(part) and (areas := _plain_areas(data)) is not None:
                plain[part] = areas
    reach: Reach | None = None
    if first is not None and opened is not None:
        asked = [a for areas in plain.values() for a in areas]
        reach = Reach(book, now, first, opened, engine, updates, asked)
        drawn = {
            s: [p for p in parts if p not in plain or any(reach(*a) for a in plain[p])]
            for s, parts in drawn.items()
        }  # fmt: skip
    if not any(drawn.values()):
        return written
    charts = {s: [book.chart(p) for p in parts] for s, parts in drawn.items()}
    before: dict[str, xlio.Chart] = {}
    if first is not None:
        left_now = {p for parts in drawn.values() for p in parts}
        for parts in _chart_refs.drawn(first).values():
            before.update((p, first.chart(p)) for p in parts if p in left_now)
    before_sources = {(p, s.where): s for p, c in before.items() for s in _sources(c)}
    linked = {p for p, c in before.items() if c.pivot_source}

    def unmoved(chart: xlio.Chart, source: xlio.ChartData) -> bool:
        """Whether a source is as opened, its cache too.

        One whose cache this session wrote is not, though the cells may be set back since.
        """
        return _as_held(source, before_sources.get((chart.part, source.where)))

    if first is not None and opened is not None:
        asked = [
            a for held in charts.values() for c in held for s in _sources(c)
            if c.pivot_source is not None or unmoved(c, s)
            for a in _areas(s.reference or "") or ()
        ]  # fmt: skip
        asked += [
            box for held in charts.values() for c in held
            if c.pivot_source is not None and (box := _table_box(c, book, first)) is not None
        ]  # fmt: skip
        reach = Reach(book, now, first, opened, engine, updates, asked)

    def as_it_was(chart: xlio.Chart, source: xlio.ChartData) -> bool:
        """Whether nothing this session changed reaches a source: it keeps its cache."""
        areas = _areas(source.reference or "")
        return (
            reach is not None and areas is not None and unmoved(chart, source)
            and not any(reach(*a) for a in areas)
        )  # fmt: skip

    left: dict[str, list[tuple[xlio.Chart, list[xlio.ChartData]]]] = {}
    for sheet, held in charts.items():
        for chart in held:
            if chart.pivot_source is None and chart.part in linked:
                continue  # unlinked from its removed table: written as Excel leaves it
            sources = list(_sources(chart))
            if chart.pivot_source is not None:
                box = _table_box(chart, book, first)
                if (
                    reach is not None and box is not None and not reach(*box)
                    and all(unmoved(chart, s) for s in sources)
                    and all(_areas(s.reference or "") is not None for s in sources)
                    and not any(reach(*a) for s in sources for a in _areas(s.reference or "") or ())
                ):  # fmt: skip
                    continue
            else:
                sources = [s for s in sources if not as_it_was(chart, s)]
            if sources or chart.pivot_source is not None:
                left.setdefault(sheet, []).append((chart, sources))
    if not left:
        return written
    read = {s.reference for held in left.values() for _, ss in held for s in ss if s.reference}
    boxes = [_table_box(c, book, None) for held in left.values() for c, _ in held
             if c.pivot_source is not None]  # fmt: skip
    current = Cells(now, engine, viewer, read, [b for b in boxes if b is not None])
    then = None
    if opened is not None:
        compared = {
            s.reference for held in left.values() for c, ss in held for s in ss
            if s.reference and (c.pivot_source is not None or unmoved(c, s))
        }  # fmt: skip
        boxes = [_table_box(c, first, None) for held in left.values() for c, _ in held
                 if c.pivot_source is not None]  # fmt: skip
        then = Cells(opened, None, viewer, compared, [b for b in boxes if b is not None])
    unknown: dict[str, set[str]] = {}  # by sheet, the parts of the charts kept as they were
    for sheet, charted in left.items():
        for chart, sources in charted:
            if chart.pivot_source is not None:
                as_opened = all(unmoved(chart, s) for s in _sources(chart))
                done = _pivot_chart(settled, chart, current, then if as_opened else None)
                if done is None and source_reached(chart, current, then):
                    unknown.setdefault(sheet, set()).add(chart.part)
                elif done:
                    written.add(chart.part)
                continue
            visible = chart.plot_vis_only is not False
            x_values = {s.x_val.where for s in chart.series if s.x_val is not None}
            for source in sources:
                assert source.reference is not None
                xs = source.where in x_values
                labels = source.where.rsplit("/", 1)[-1] == "cat"
                named_data = source.where.rsplit("/", 1)[-1] == "tx"
                made = compute(source, source.reference, current, visible_only=visible,
                               x_values=xs, labels=labels, name=named_data)  # fmt: skip
                if made is None:
                    areas = _areas(source.reference)
                    reached = (
                        _named(source.reference) if areas is None
                        else then is None or not unmoved(chart, source) or any(
                            current.area(*a) != then.area(*a) for a in areas
                        )
                    )  # fmt: skip
                    if reached and source.cache is not None:
                        unknown.setdefault(sheet, set()).add(chart.part)
                    continue
                old = before_sources.get((chart.part, source.where))
                moved = old is None or old.reference != source.reference
                if source.cache is None and not moved:
                    continue  # a series the file gives no cache keeps none
                if old is not None and then is not None and unmoved(chart, source):
                    was = compute(old, source.reference, then, visible_only=visible,
                                  x_values=xs, labels=labels, name=named_data)  # fmt: skip
                    if same(was, made):
                        continue  # nothing this session changed reaches it
                if isinstance(made, xlio.StrCache) and source.type == "numRef":
                    settled().chart(chart.part).set_data(
                        source.where, "strRef", reference=source.reference, cache=made
                    )
                    written.add(chart.part)
                elif not same(made, source.cache) and not (
                    named_data and _same_name(made, source.cache)
                ):
                    settled().chart(chart.part).set_cache(source.where, made)
                    written.add(chart.part)
    if unknown:
        names = _chart_refs.names(book, unknown)
        for sheet, missed in unknown.items():
            kept(sheet, sorted({names.get(part) or part for part in missed}))
    return written


_F = re.compile(rb"<(?:\w+:)?f>([^<]*)</(?:\w+:)?f>")


def _plain_areas(part: bytes) -> list[tuple[str, str]] | None:
    """Every area a chart part names, its titles' too; ``None`` for one to be read in full.

    That is a pivot chart's, one naming anything but cells of this workbook, and one in which
    no reference is found (another encoding than UTF-8, say).
    """
    found = dict.fromkeys(_F.findall(part))
    if not found or b"pivotSource" in part or b"<!" in part:
        return None
    out = []
    for reference in found:
        try:
            areas = _areas(html.unescape(reference.decode()))
        except UnicodeDecodeError:
            return None
        if areas is None:
            return None
        out += areas
    return out


def _table_box(
    chart: xlio.Chart, book: xlio.Workbook | None, other: xlio.Workbook | None
) -> tuple[str, str] | None:
    """The sheet and range of a pivot chart's table; given ``other``, only one it holds alike."""
    if chart.pivot_source is None or book is None:
        return None
    sheet_name, table_name = _chart_refs.pivot_table(chart.pivot_source)

    def table(of: xlio.Workbook) -> tuple[str, xlio.PivotTable] | None:
        for sheet in of:
            if sheet.name.casefold() == sheet_name and sheet.kind == "worksheet":
                for t in sheet.pivot_tables:
                    if t.name.casefold() == table_name:
                        return sheet.name, t
        return None

    found = table(book)
    if found is None or (other is not None and table(other) != found):
        return None
    return found[0], found[1].location.ref


def source_reached(chart: xlio.Chart, current: Cells, then: Cells | None) -> bool:
    """Whether the cells a chart's series read differ between the file as opened and now."""
    for source in _sources(chart):
        assert source.reference is not None
        areas = _areas(source.reference)
        if areas is None:
            if _named(source.reference):
                return True
            continue
        if then is None or any(current.area(*a) != then.area(*a) for a in areas):
            return True
    return False


@dataclass(frozen=True, slots=True)
class _PivotSeries:
    """What one series of a pivot chart reads, and its caches, as Excel writes them."""

    name: str
    name_cache: Cache
    categories: str
    values: str
    category_cache: Cache
    value_cache: Cache


_A1 = re.compile(r"[A-Za-z]{1,3}\d+")
_R1C1 = re.compile(r"(?:R\d*C?\d*|C\d*)", re.IGNORECASE)


def _sheet(name: str) -> str:
    """A sheet's name as a pivot chart's reference spells it: quoted where it reads as a cell.

    Excel quotes ``C`` and ``P1`` there, and not ``P``, ``V`` or ``N`` (captures
    ``pivot_chart_shapes``, ``pivot_whole``).
    """
    if _A1.fullmatch(name) or _R1C1.fullmatch(name):
        return "'" + name.replace("'", "''") + "'"
    return quoted(name)


def _pivot_form(chart: xlio.Chart, cells: Cells) -> tuple[_PivotSeries, ...] | None:
    """Excel's form of a pivot chart from its table in ``cells``; ``None``: not a captured shape.

    The shapes captured, each a table on a worksheet with one row field (``pivot_chart_refresh``,
    ``pivot_chart_shapes``): one value field, the grand total row shown or not, one series named
    ``Total``; several value fields on the columns, a series a value named by its header; one
    column field and one value field, the grand totals shown, a series a column item named by the
    column labels' header and the item, cached as the item. Each series reads the item rows and
    the grand total row where there is one; its caches hold the items alone.
    """
    assert chart.pivot_source is not None
    sheet_name, table_name = _chart_refs.pivot_table(chart.pivot_source)
    sheet = next((s for s in cells.book if s.name.casefold() == sheet_name), None)
    if sheet is None or sheet.kind != "worksheet":
        return None
    table = next((t for t in sheet.pivot_tables if t.name.casefold() == table_name), None)
    if table is None or len(table.row_fields) != 1 or table.row_fields[0] < 0:
        return None
    values, columns = len(table.data_fields), [f for f in table.column_fields if f >= 0]
    r1, c1, r2, c2 = area(table.location.ref)
    first = r1 + table.location.first_data_row
    left = c1 + table.location.first_data_column
    if columns:  # a column field: a series a column item, the grand total column aside
        if len(columns) != 1 or values != 1 or not table.column_grand_totals:
            return None
        if not table.row_grand_totals or len(table.column_fields) != 1:
            return None
        series = range(left, c2)  # c2: the grand total column
    elif values > 1:
        if not table.row_grand_totals or table.data_on_rows:
            return None
        series = range(left, left + values)
    else:
        series = range(left, left + 1)
    last = r2 - 1 if table.row_grand_totals else r2  # the last item's row
    if first > last or not series or series[-1] > c2:
        return None
    named = _sheet(sheet.name)
    visible = chart.plot_vis_only is not False

    def ref(column: int, top: int, bottom: int) -> str:
        letters = address(1, column)[:-1]
        if top == bottom:
            return f"{named}!${letters}${top}"
        return f"{named}!${letters}${top}:${letters}${bottom}"

    def cache(kind: str, reference: str, name: bool = False) -> Cache | None:
        return compute(xlio.ChartData("", kind), reference, cells, visible_only=visible, name=name)

    out = []
    categories = ref(c1, first, r2)
    category_cache = cache("strRef", ref(c1, first, last))
    for column in series:
        value_cache = cache("numRef", ref(column, first, last))
        name = ref(column, r1 if columns else first - 1, first - 1)
        if columns:  # the item's text, without the header's (capture pivot_chart_shapes)
            name_cache = cache("strRef", ref(column, first - 1, first - 1), name=True)
        elif values > 1:
            name_cache = cache("strRef", name, name=True)
        else:
            name_cache = _TOTAL
        if category_cache is None or value_cache is None or name_cache is None:
            return None
        out.append(_PivotSeries(
            name, name_cache, categories, ref(column, first, r2), category_cache, value_cache
        ))  # fmt: skip
    return tuple(out)


_TOTAL = xlio.StrCache(1, (xlio.CachePoint(0, "Total"),))


def _as_held(source: xlio.ChartData, old: xlio.ChartData | None) -> bool:
    """Whether a source reads the cells ``old`` read, and holds the cache it held."""
    return old is not None and (old.reference, old.type, old.cache) == (
        source.reference, source.type, source.cache
    )  # fmt: skip


def pivot_chart_as_opened(chart: xlio.Chart, opened: bytes) -> bool:
    """Whether a pivot chart's series are those of the file as opened, their caches too."""
    book = _reading.book(opened)
    if chart.part not in book.parts:
        return False
    old = {s.where: s for s in _sources(book.chart(chart.part))}
    return all(_as_held(s, old.get(s.where)) for s in _sources(chart))


def _pivot_chart(
    settled: Callable[[], xlio.edit.Package],
    chart: xlio.Chart,
    current: Cells,
    then: Cells | None,
) -> bool | None:
    """Write a pivot chart from its table where it changed since ``then``, where that is given.

    A series for each the table gives, added as Excel formats a series it adds (xlio's
    ``add_series``). Returns whether it was written; ``None`` for a table of a shape no capture
    shows, or a chart of more series or groups than the table gives.
    """
    made = _pivot_form(chart, current)
    if made is None or len(chart.groups) != 1 or len(chart.series) > len(made):
        return None
    if then is not None and _pivot_form(chart, then) == made:
        return False  # nothing this session changed reaches it
    edited = settled().chart(chart.part)
    held: list[xlio.ChartSeries | str] = list(chart.series)
    while len(held) < len(made):
        held.append(edited.add_series(chart.groups[0].where))
    for series, form in zip(held, made, strict=True):
        for name, kind, reference, cache in (
            ("tx", "strRef", form.name, form.name_cache),
            ("cat", "strRef", form.categories, form.category_cache),
            ("val", "numRef", form.values, form.value_cache),
        ):
            source = getattr(series, name) if not isinstance(series, str) else None
            if source is None:
                where = f"{series}/{name}" if isinstance(series, str) else None
                if where is not None:
                    edited.set_data(where, kind, reference=reference, cache=cache)
                continue
            if source.type != kind or source.reference is None:
                edited.set_data(source.where, kind, reference=reference, cache=cache)
                continue
            if source.reference != reference:
                edited.set_reference(f"{source.where}/{kind}/f", reference)
            if not same(cache, source.cache):
                edited.set_cache(source.where, cache)
    return True


def _named(reference: str) -> bool:
    """Whether a reference may be a defined name's: neither another workbook's nor ``#REF!``."""
    return "[" not in reference and "#REF!" not in reference
