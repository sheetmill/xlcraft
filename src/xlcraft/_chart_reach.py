"""Whether an edit or a recalculation reached the cells a chart reads (private module).

Read from the sheets' parts as bytes: the rows a range covers, in the file as opened and as it is
saved, up to the last one named, and no further. A cell is as it was where its bytes and its row's
format and hiding are the same, and where the value the engine gives it is the one the file holds.
That is far less work than reading the sheet, whose cells a chart mostly names a few of.

The answer errs on one side: what is not read plainly here (a part spelled otherwise, a shared
text written over by an array) counts as reached, and :mod:`xlcraft._chart_caches` then reads the
cells in full and compares what the chart shows. Nothing is left out for being unusual.
"""

from __future__ import annotations

import bisect
import io
import re
import zipfile
from collections.abc import Iterable, Iterator
from typing import IO, Any, NamedTuple

import xlio
import xlrecalc

from xlcraft._refs import area

_CHUNK = 1 << 18
_ROW_NUMBER = re.compile(rb'\sr="(\d+)"')
_ROW_FORMAT = re.compile(rb'\s(hidden|s|customFormat)="([^"]*)"')
_CELL = re.compile(rb"<c(?=[ />])([^>]*?)(?:/>|>(.*?)</c>)", re.DOTALL)
_CELL_AT = re.compile(rb'\sr="([A-Z]{1,3})\d+"')
_CELL_TYPE = re.compile(rb'\st="(\w+)"')
_VALUE = re.compile(rb"<v(?: [^>]*)?>([^<]*)</v>")
_COLUMNS = re.compile(rb"<cols>.*?</cols>", re.DOTALL)

Box = tuple[int, int, int, int]


class _UnplainError(Exception):
    """A part this module does not read: its cells count as reached."""


class _Row(NamedTuple):
    """A row as a chart reads it: its format and hiding, and the bytes of the cells asked for."""

    format: tuple[tuple[bytes, bytes], ...]
    cells: dict[int, bytes]


class _Wanted:
    """The rows and columns of some areas, for a scan down a sheet."""

    def __init__(self, boxes: Iterable[Box]) -> None:
        self.boxes = sorted(set(boxes))
        spans: list[list[int]] = []
        for r1, _, r2, _ in self.boxes:
            if spans and r1 <= spans[-1][1] + 1:
                spans[-1][1] = max(spans[-1][1], r2)
            else:
                spans.append([r1, r2])
        self._starts = [s[0] for s in spans]
        self._ends = [s[1] for s in spans]
        self.last = self._ends[-1]

    def row(self, row: int) -> bool:
        k = bisect.bisect_right(self._starts, row) - 1
        return k >= 0 and row <= self._ends[k]

    def columns(self, row: int) -> list[tuple[int, int]]:
        return [(c1, c2) for r1, c1, r2, c2 in self.boxes if r1 <= row <= r2]


def _column(letters: bytes) -> int:
    out = 0
    for ch in letters:
        out = out * 26 + ch - 64
    return out


def _cells(row: bytes, columns: list[tuple[int, int]]) -> dict[int, bytes]:
    """The bytes of the cells of a row that stand in ``columns``, by column."""
    out = {}
    for m in _CELL.finditer(row):
        at = _CELL_AT.search(m[1])
        if at is None:
            raise _UnplainError
        column = _column(at[1])
        if any(c1 <= column <= c2 for c1, c2 in columns):
            out[column] = m[0]
    return out


def _scan(stream: IO[bytes], wanted: _Wanted) -> tuple[bytes, dict[int, _Row]]:
    """A worksheet part's ``<cols>``, and its rows that ``wanted`` names, read no further.

    Raises:
        _UnplainError: A part whose elements are prefixed or whose rows are not numbered.
    """
    data = b""
    while (start := data.find(b"<sheetData")) < 0:
        more = stream.read(_CHUNK)
        if not more:
            raise _UnplainError
        data += more
    head = _COLUMNS.search(data, 0, start)
    out: dict[int, _Row] = {}
    at = start + len(b"<sheetData")
    ended = False

    def more_from(kept: int) -> bool:
        """Read on, letting go of what stands before ``kept``."""
        nonlocal data, at, ended
        more = b"" if ended else stream.read(_CHUNK)
        ended = not more
        data = data[kept:] + more
        at -= kept
        return not ended

    while True:
        begin = data.find(b"<row", at)
        if begin < 0:
            if data.find(b"</sheetData>", at) >= 0 or not more_from(max(at, len(data) - 16)):
                break
            at = 0
            continue
        close = data.find(b">", begin)
        if close < 0:
            at = begin
            if not more_from(begin):
                raise _UnplainError
            continue
        tag = data[begin : close + 1]
        if tag.startswith(b"<rowBreaks"):  # past the cells
            break
        number = _ROW_NUMBER.search(tag)
        if number is None:
            raise _UnplainError
        row = int(number[1])
        if row > wanted.last:
            break
        if not wanted.row(row):
            at = close + 1
            continue
        held = b""
        end = close + 1
        if not tag.endswith(b"/>"):
            end = data.find(b"</row>", close)
            if end < 0:
                at = begin
                if not more_from(begin):
                    raise _UnplainError
                continue
            held = data[close + 1 : end]
        if b"<!" in held:  # a comment or CDATA may hold what reads as a cell
            raise _UnplainError
        said = tuple(sorted((m[1], m[2]) for m in _ROW_FORMAT.finditer(tag)))
        out[row] = _Row(said, _cells(held, wanted.columns(row)))
        at = end
    return head[0] if head is not None else b"", out


def _value(cell: bytes) -> tuple[str, Any]:
    """What a cell's bytes hold: the kind of value, and the value as the engine gives one.

    The kinds: ``""`` for none, ``s`` for a text kept elsewhere or with its runs, else ``v``.
    """
    open_tag = cell[: cell.index(b">")]
    kind = _CELL_TYPE.search(open_tag)
    said = kind[1] if kind is not None else b"n"
    if said in (b"s", b"inlineStr"):
        return "s", None
    found = _VALUE.search(cell)
    if found is None or (not found[1] and said != b"str"):
        return "", None
    text = found[1]
    if said == b"b":
        return "v", text == b"1"
    if said == b"n":
        return "v", float(text)
    if b"&" in text or b"\r" in text or b"_x" in text:
        raise _UnplainError
    return ("e" if said == b"e" else "v"), text.decode()


def _agrees(cell: bytes | None, value: Any, written: bool) -> bool:
    """Whether the engine's ``value`` of a cell is the one its bytes hold.

    ``written``: an array may have written the cell, so that a text kept elsewhere tells nothing.
    """
    kind, held = ("", None) if cell is None else _value(cell)
    if kind == "s":
        return not written and isinstance(value, str)
    if kind == "e":
        return isinstance(value, xlrecalc.ErrorValue | xlio.ErrorCode) and held == str(
            value.text if isinstance(value, xlrecalc.ErrorValue) else value
        )
    if kind == "":
        return value is None
    if isinstance(held, bool) or isinstance(value, bool):
        return held is value
    if isinstance(held, float):
        return isinstance(value, int | float) and float(value) == held
    return isinstance(value, str) and value == held


class Reach:
    """Which of the cells charts read are other now than in the file as opened.

    ``areas``: every (sheet, range) that will be asked about, so that each sheet is read once.
    ``updates``: what the recalculation writes; with it and ``engine``, the values as computed now.
    """

    def __init__(
        self,
        now: xlio.Workbook,
        data: bytes,
        then: xlio.Workbook,
        opened: bytes,
        engine: xlrecalc.Workbook | None,
        updates: xlrecalc.CachedUpdates | None,
        areas: Iterable[tuple[str, str]],
    ) -> None:
        self._now, self._then = now, then
        self._engine, self._updates = engine, updates
        self._zips = [zipfile.ZipFile(io.BytesIO(b)) for b in (data, opened)]
        self._wanted: dict[str, set[Box]] = {}
        for sheet, ref in areas:
            self._wanted.setdefault(sheet, set()).add(area(ref.replace("$", "")))
        self._read: dict[str, tuple[dict[int, _Row], dict[int, _Row]] | None] = {}
        self._said: dict[tuple[str, str], bool] = {}
        self._texts: bool | None = None
        self._formats = self._same_formats()

    def _same_formats(self) -> bool:
        """Whether a cell format of the file as opened has the same number and meaning now."""
        was, now = self._then.styles, self._now.styles
        codes = dict(now.number_formats)
        return now.cell_formats[: len(was.cell_formats)] == was.cell_formats and all(
            codes.get(k) == v for k, v in dict(was.number_formats).items()
        )

    def _same(self, one: str, other: str) -> bool:
        """Whether a part now and one of the file as opened hold the same bytes."""
        now, then = self._zips
        a, b = now.getinfo(one), then.getinfo(other)
        return (a.CRC, a.file_size) == (b.CRC, b.file_size)

    def _same_texts(self) -> bool:
        """Whether a shared text has the number it had: the table the same, or only longer."""
        if self._texts is None:
            parts = []
            for book, held in zip((self._now, self._then), self._zips, strict=True):
                kinds = ((n, book.parts.content_type(n) or "") for n in held.namelist())
                found = [n for n, kind in kinds if kind.endswith("sharedStrings+xml")]
                parts.append(found[0] if found else None)
            (now, then) = parts
            if now is None or then is None:
                self._texts = then is None
            else:
                self._texts = self._same(now, then) or self._longer(now, then)
        return self._texts

    def _longer(self, one: str, other: str) -> bool:
        """Whether the shared texts of ``other`` begin those of ``one``, byte for byte."""
        now, then = self._zips
        with now.open(one) as a, then.open(other) as b:
            ours, theirs = a.read(_CHUNK), b.read(_CHUNK)
            first = [t.find(b"<si") for t in (ours, theirs)]
            if min(first) < 0:
                return False
            ours, theirs = ours[first[0] :], theirs[first[1] :]
            while True:
                count = min(len(ours), len(theirs))
                if ours[:count] != theirs[:count]:
                    end = next(k for k in range(count) if ours[k] != theirs[k])
                    left = theirs[end:] + b.read(_CHUNK)  # the two share the ``<`` of their tags
                    return left.strip() == b"/sst>"
                ours, theirs = ours[count:] or a.read(_CHUNK), theirs[count:] or b.read(_CHUNK)
                if not theirs:
                    return True
                if not ours:
                    return False

    def _rows(self, sheet: str) -> tuple[dict[int, _Row], dict[int, _Row]] | None:
        """The rows asked for, now and as opened; ``None`` where they cannot be compared."""
        if sheet in self._read:
            return self._read[sheet]
        self._read[sheet] = None
        try:
            now, then = self._now.sheet(sheet), self._then.sheet(sheet)
        except KeyError:
            return None
        if now.kind != "worksheet" or then.kind != "worksheet" or not self._formats:
            return None
        wanted = _Wanted(self._wanted[sheet])
        try:
            with self._zips[0].open(now.part.lstrip("/")) as part:
                columns, ours = _scan(part, wanted)
            if self._same(now.part.lstrip("/"), then.part.lstrip("/")):
                theirs = ours
            else:
                with self._zips[1].open(then.part.lstrip("/")) as part:
                    were, theirs = _scan(part, wanted)
                if were != columns:
                    return None
        except _UnplainError:
            return None
        self._read[sheet] = ours, theirs
        return self._read[sheet]

    def _written(self, sheet: str, box: Box) -> bool:
        """Whether an array formula's result may stand in some cell of ``box``."""
        if self._updates is None:
            return False
        r1, c1, r2, c2 = box
        return any(
            f.r1 <= r2 and r1 <= f.r2 and f.c1 <= c2 and c1 <= f.c2
            for f in self._updates.fills.get(sheet, ())
        ) or any(
            r1 <= r <= r2 and c1 <= c <= c2 for r, c in self._updates.cells.get(sheet, ())
        )  # fmt: skip

    def __call__(self, sheet: str, ref: str) -> bool:
        """Whether some cell of an area may read otherwise now than in the file as opened."""
        key = (sheet, ref.replace("$", ""))
        if key not in self._said:
            try:
                self._said[key] = not self._as_it_was(sheet, key[1])
            except (_UnplainError, ValueError):
                self._said[key] = True
        return self._said[key]

    def _as_it_was(self, sheet: str, ref: str) -> bool:
        rows = self._rows(sheet)
        if rows is None:
            return False
        ours, theirs = rows
        box = r1, c1, r2, c2 = area(ref)
        blank = _Row((), {})
        texts = False
        for r in _named(ours, theirs, r1, r2) if ours is not theirs else ():
            now, then = ours.get(r, blank), theirs.get(r, blank)
            if now.format != then.format:
                return False
            for c in {*now.cells, *then.cells}:
                if c1 <= c <= c2:
                    cell = now.cells.get(c)
                    if cell != then.cells.get(c):
                        return False
        for r in _named(ours, ours, r1, r2):
            texts = texts or any(
                c1 <= c <= c2 and b't="s"' in cell[: cell.index(b">")]
                for c, cell in ours[r].cells.items()
            )
        if texts and not self._same_texts():
            return False
        if self._engine is None:
            return True
        written = self._written(sheet, box)
        quoted = sheet.replace("'", "''")
        values = self._engine.values(f"'{quoted}'!{ref}")
        return all(
            _agrees(ours.get(r, blank).cells.get(c), value, written)
            for r, line in enumerate(values, start=r1)
            for c, value in enumerate(line, start=c1)
        )


def _named(one: dict[int, _Row], other: dict[int, _Row], r1: int, r2: int) -> Iterator[int]:
    """The rows from ``r1`` to ``r2`` that either holds."""
    if r2 - r1 < len(one) + len(other):
        return (r for r in range(r1, r2 + 1) if r in one or r in other)
    return (r for r in {*one, *other} if r1 <= r <= r2)
