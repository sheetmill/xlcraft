"""Which pivot tables show values from before the caller changed their source (private module).

A table shows what its cache read, and neither an edit of the source nor opening the file in Excel
refreshes it (capture ``pivot_auto_refresh``, both platforms). What the caller changed is told from
what the clock changes by computing the source twice, as it was when the table read it (or when the
workbook was opened) and as it is now, with the clock's functions standing still: the two differ
only where an edit, the caller's, reaches.
"""

from __future__ import annotations

import datetime as dt
import io
from collections.abc import Sequence
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any

import xlio
import xlrecalc

from xlcraft import _pivots
from xlcraft._refs import area

if TYPE_CHECKING:
    from xlcraft._workbook import Workbook

__all__ = ["Stale", "Values", "has_pivots", "matches", "sources", "stale", "still"]

Box = tuple[str, str]
"""A sheet's name and a range of it."""
Values = tuple[tuple[Any, ...], ...]
"""A source's cells, its header row first, as the formula engine gives them."""

_STILL = dt.datetime(2000, 1, 1)


def _number(value: Any, default: float) -> float:
    return float(value) if isinstance(value, int | float) else default


def _array(*given: Any) -> list[list[float]]:
    """``RANDARRAY`` standing still: its shape, with its least and largest value counted."""
    given = (*given, *(None,) * (5 - len(given)))
    rows, columns = (max(int(_number(v, 1)), 1) for v in given[:2])
    value = (_number(given[2], 0) + _number(given[3], 1)) / 2
    return [[value] * columns for _ in range(rows)]


def still() -> dict[str, Any]:
    """What ``xlrecalc.load`` takes for the clock, and chance, to stand still."""
    functions = xlrecalc.Functions()
    functions.override("RAND", lambda: 0.5)
    functions.override("RANDBETWEEN", lambda low, high: _number(low, 0) + _number(high, 0) / 2)
    functions.override("RANDARRAY", _array)
    return {"functions": functions, "now": _STILL}


def has_pivots(package: xlio.edit.Package) -> bool:
    """Whether the workbook holds a pivot cache."""
    return any(
        kind.endswith("/pivotCacheDefinition")
        for _, kind, _, _ in package.relationships(package.workbook_part)
    )


def _computed(book: xlio.Workbook, box: Box) -> bool:
    """Whether a source holds a formula."""
    r1, c1, r2, c2 = area(box[1])
    return any(
        r1 <= f.row <= r2 and c1 <= f.column <= c2 for f in book.sheet(box[0]).formulas()
    )  # fmt: skip


def _stored(book: xlio.Workbook, box: Box) -> Values:
    """A source's cells as the file holds them, for one without formulas."""
    r1, c1, r2, c2 = area(box[1])
    held = {
        (c.row, c.column): _pivots._engine(c.value) for c in book.sheet(box[0]).cells(box[1])
    }  # fmt: skip
    return tuple(
        tuple(held.get((r, c)) for c in range(c1, c2 + 1)) for r in range(r1, r2 + 1)
    )  # fmt: skip


class _File:
    """A workbook's bytes, its sources read as an edit of them would show."""

    def __init__(self, data: bytes, workbook: Workbook, *, edited: bool) -> None:
        self._data, self._workbook, self._edited = data, workbook, edited
        self._engine: xlrecalc.Workbook | None = None
        self.book = xlio.open(io.BytesIO(data))
        # formulas as typed, which the package holds only once they are computed
        self._entered = {
            name: sheet.entered for name, sheet in workbook._sheets.items() if edited
        }  # fmt: skip

    def computed(self, box: Box) -> bool:
        r1, c1, r2, c2 = area(box[1])
        typed = self._entered.get(box[0], {})
        return any(r1 <= r <= r2 and c1 <= c <= c2 for r, c in typed) or _computed(self.book, box)

    def values(self, box: Box, *, computed: bool) -> Values:
        if not computed:
            return _stored(self.book, box)
        if self._engine is None:
            if self._edited:
                self._engine, _ = self._workbook._engine("excel", **still())
            else:
                self._engine = xlrecalc.load(
                    io.BytesIO(self._data), limits=self._workbook._limits,
                    quirks=self._workbook._quirks, recalc_on_load="excel",
                    platform=self._workbook.platform, **still(),
                )  # fmt: skip
        sheet = box[0].replace("'", "''")
        return tuple(tuple(row) for row in self._engine.values(f"'{sheet}'!{box[1]}"))


@dataclass(frozen=True, slots=True)
class Read:
    """A source as a table read it in this session: its cells, and whether some are computed."""

    values: Values
    computed: bool


def sources(workbook: Workbook, data: bytes, boxes: Sequence[Box]) -> dict[Box, Read]:
    """The sources in ``boxes`` as the workbook, of the bytes ``data``, holds them now."""
    file = _File(data, workbook, edited=True)
    with file.book:
        out = {}
        for box in boxes:
            computed = file.computed(box)
            out[box] = Read(file.values(box, computed=computed), computed)
        return out


@dataclass(frozen=True, slots=True)
class Stale:
    """A pivot table whose source the caller changed since it was read."""

    sheet: str
    table: xlio.PivotTable
    source: str


def _same(one: Any, other: Any) -> bool:
    """Whether a source's value is the one a record holds."""
    if isinstance(one, bool) != isinstance(other, bool):
        return False
    if isinstance(one, dt.datetime) and isinstance(other, dt.datetime):
        return abs(one - other) < dt.timedelta(milliseconds=1)
    return bool(one == other)


def _differences(
    workbook: Workbook, table: xlio.PivotTable, box: Box, engine: Any, data: bytes
) -> set[tuple[int, int]] | None:
    """Where a source is not what the cache's records hold, by row (the header 0) and column.

    ``None``: not comparable cell by cell, another shape; a cache saved without its records differs
    nowhere that can be said, so everywhere.
    """
    values, codes = workbook[box[0]]._pivot_source(box[1], engine, data)
    names = [f.name for f in table.cache.fields if f.database_field]
    records = list(table.cache.records())
    try:
        header = _pivots.field_names(values[0])
    except ValueError:
        return None
    if header != names or len(records) != len(values) - 1:
        return None
    out = set()
    for r, (row, record) in enumerate(zip(values[1:], records, strict=True), start=1):
        for c, (value, held) in enumerate(zip(row, record, strict=True)):
            code = codes.get((r, c), ("General", 0))[0]
            now = _pivots._value(value, code, workbook.date1904)
            if not _same(now, _pivots._engine(held)):
                out.add((r, c))
    return out


def _changed(before: Values, now: Values) -> set[tuple[int, int]] | None:
    """Where the caller changed a source; ``None``: to another shape."""
    if len(before) != len(now) or any(len(a) != len(b) for a, b in zip(before, now, strict=True)):
        return None
    return {
        (r, c) for r, (one, other) in enumerate(zip(before, now, strict=True))
        for c, (a, b) in enumerate(zip(one, other, strict=True)) if not _same(a, b)
    }  # fmt: skip


def stale(workbook: Workbook, engine: Any, data: bytes) -> list[Stale]:
    """The pivot tables whose source the caller changed since the table, or the file, was read.

    ``engine``: the workbook's values as they are saved, ``data`` its bytes. A source set back to
    what the table holds is not among them, nor one only the clock changed, nor a table that was old
    when the workbook was opened and whose source nobody touched.
    """
    now = _File(data, workbook, edited=True)
    opened = workbook._opened
    before = None if opened is None else _File(opened, workbook, edited=False)
    out: list[Stale] = []
    with now.book:
        first: dict[str, xlio.PivotTable] = {}
        if before is not None:
            for sheet in before.book:
                for t in sheet.pivot_tables:
                    if t.cache.source is not None:
                        first.setdefault(t.cache.part, t)
        groups: dict[str, list[tuple[str, xlio.PivotTable]]] = {}
        for sheet in now.book:
            for t in sheet.pivot_tables:
                if t.cache.source is not None:
                    groups.setdefault(t.cache.part, []).append((sheet.name, t))
        for part, tables in groups.items():
            table = tables[0][1]
            box = _pivots.source_box(table, now.book)
            if box is None:
                continue
            held = _held(workbook, tables)
            if held is None:
                if before is None or part not in first:
                    continue
                then = _pivots.source_box(first[part], before.book)
                if then is None:
                    continue
                computed = now.computed(box) or before.computed(then)
                held = Read(before.values(then, computed=computed), computed)
            computed = held.computed or now.computed(box)
            if computed != held.computed:  # read as stored then, and a formula since
                current = now.values(box, computed=True)
            else:
                current = now.values(box, computed=computed)
            changed = _changed(held.values, current)
            if changed is not None and not changed:
                continue
            differs = _differences(workbook, table, box, engine, data)
            if differs is not None and (not differs or (changed is not None and not (
                differs & changed or any(r == 0 for r, _ in changed)
            ))):  # fmt: skip
                continue
            name = table.cache.source.name if table.cache.source is not None else None
            out += [Stale(s, t, name or f"{box[0]}!{box[1]}") for s, t in tables]
    if before is not None:
        before.book.close()
    return out


def _held(workbook: Workbook, tables: Sequence[tuple[str, xlio.PivotTable]]) -> Read | None:
    """What a cache read of its source in this session, if it did."""
    for sheet, table in tables:
        found = workbook._sources_read.get((workbook[sheet], table.name.casefold()))
        if found is not None:
            return found
    return None


def matches(
    workbook: Workbook, sheet: str, table: xlio.PivotTable, box: Box, engine: Any, data: bytes
) -> bool:
    """Whether a table's cache holds its source as it is now, for another table to share it.

    One read in this session does where only the clock's cells differ; one from the file opened
    only where every value is the source's: a ``TODAY`` of another day is not today's.
    """
    held = _held(workbook, [(sheet, table)])
    if held is not None:
        found = sources(workbook, data, [box])[box]
        if found.computed == held.computed and _changed(held.values, found.values) == set():
            return True
    return _differences(workbook, table, box, engine, data) == set()
