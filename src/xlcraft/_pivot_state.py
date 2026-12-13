"""A workbook's pivot tables, slicers and timelines at one moment, and the plans of edits to them.

A refresh reads each table's source; every other edit (filters, a slicer's items, a timeline's
dates, a table connected or not) is computed over the records the table's cache holds, as Excel
computes it (captures ``pivot_set_filters`` and xlio's ``pivot_slicers`` and
``pivot_slicer_edits``).
"""

from __future__ import annotations

import dataclasses
import datetime as dt
import io
import re
from collections.abc import Sequence
from typing import TYPE_CHECKING, Any

import xlio

from xlcraft import _pivots
from xlcraft._errors import UnsupportedError

if TYPE_CHECKING:
    from xlcraft._sheet import Sheet
    from xlcraft._workbook import Workbook

__all__ = ["PivotState", "connects", "no_records"]

Table = tuple[str, xlio.PivotTable]
"""A pivot table with its sheet's name."""

_FORMATS = re.compile(rb"<(?:\w+:)?(?:formats|conditionalFormats)\b")
_HEAD = re.compile(rb"<(?:\w+:)?pivotTableDefinition\b[^>]*>")
_AUTOFIT = re.compile(rb'\suseAutoFormatting="(?:1|true)"')


def key(sheet: str, name: str) -> tuple[str, str]:
    """A table's sheet and name, whatever their case."""
    return sheet.casefold(), name.casefold()


def connects(
    cache: xlio.SlicerCache | xlio.TimelineCache, sheet: str, table: xlio.PivotTable
) -> bool:
    """Whether a slicer's or timeline's cache filters ``table`` on ``sheet``."""
    return any(key(*at) == key(sheet, table.name) for at in cache.tables)


def no_records(table: xlio.PivotTable) -> UnsupportedError:
    return UnsupportedError(
        "pivot.source", f"pivot table {table.name!r} was saved without its source data: refresh it "
        "first; nothing was changed",
    )  # fmt: skip


class PivotState:
    """What the workbook's edits so far leave of its pivot tables (``Workbook._pivot_state``)."""

    def __init__(self, workbook: Workbook) -> None:
        self._workbook = workbook
        self.engine, self.data = workbook._engine_snapshot()
        with xlio.open(io.BytesIO(self.data)) as book:
            self.tables: list[Table] = [(s.name, t) for s in book for t in s.pivot_tables]
            self._sources: dict[str, tuple[str, str] | None] = {}
            used: dict[str, list[tuple[int, int]]] = {}  # each source sheet's cells, read once
            for _, t in self.tables:
                if t.cache.source is not None and t.cache.part not in self._sources:
                    box = _pivots.source_box(t, book)
                    self._sources[t.cache.part] = (
                        None if box is None
                        else workbook._read_box(box, book, t.cache.source.name, used)
                    )  # fmt: skip
            self._cells: dict[tuple[str, str], Any] = {}
            self._custom = dict(book.styles.number_formats)
            self.slicers = tuple(book.slicer_caches)
            self.timelines = tuple(book.timeline_caches)
            self.slicer_views = [(s.name, v) for s in book for v in s.slicers]
            self.timeline_views = [(s.name, v) for s in book for v in s.timelines]

    def table(self, sheet: str, name: str) -> xlio.PivotTable:
        """The table ``name`` of ``sheet``.

        Raises:
            KeyError: The sheet has none of that name (case aside).
        """
        for at, t in self.tables:
            if key(at, t.name) == key(sheet, name):
                return t
        raise KeyError(f"the sheet {sheet!r} has no pivot table {name!r}")

    def linked(self, sheet: str, table: xlio.PivotTable) -> list[str]:
        """The slicers and timelines that filter ``table``, in words (``slicer 'Region'``)."""
        out = []
        for kind, views, caches in (
            ("slicer", self.slicer_views, self.slicers),
            ("timeline", self.timeline_views, self.timelines),
        ):
            mine = {c.name for c in caches if connects(c, sheet, table)}
            out += [f"{kind} {v.name!r}" for _, v in views if v.cache in mine]
        return out

    def records(self, table: xlio.PivotTable) -> list[tuple[Any, ...]]:
        """The records ``table``'s cache holds.

        Raises:
            UnsupportedError: ``pivot.source``: none, of a cache saved without them ("Save source
                data with file" off), of which Excel edits nothing before a refresh.
        """
        with xlio.open(io.BytesIO(self.data)) as book:  # read from the open file
            for sheet in book:
                for t in sheet.pivot_tables:
                    if t.cache.part == table.cache.part and (held := list(t.cache.records())):
                        return held
        raise no_records(table)

    def _unlisted(self, table: xlio.PivotTable) -> set[str]:
        """The fields the file has on the table without listing their items."""
        for _, held in self.tables:
            if held.part == table.part:
                pages = (p.field for p in held.page_fields)
                placed = {*held.row_fields, *held.column_fields, *pages} - {-2}
                names = [f.name for f in held.cache.fields]
                return {
                    names[i] for i in placed
                    if not any(item.type == "data" for item in held.fields[i].items)
                }  # fmt: skip
        return set()

    def _items_held(self, table: xlio.PivotTable) -> set[str]:
        """The fields a table on ``table``'s cache names an item of (``_pivots.items_named``)."""
        out: set[str] = set()
        for sheet, t in self.tables:
            if t.cache.part == table.cache.part:
                driving = {c.source_name for c in self.slicers if connects(c, sheet, t)}
                driving |= {c.source_name for c in self.timelines if connects(c, sheet, t)}
                out |= _pivots.items_named(t, driving)
        return out

    def beside(
        self, edited: Sequence[Table], slicers: Sequence[xlio.SlicerCache] | None = None
    ) -> list[Table]:
        """The other tables a slicer connects one of ``edited`` with, which an edit recomputes."""
        mine = {key(n, t.name) for n, t in edited}
        linked = {
            key(*at)
            for c in (self.slicers if slicers is None else slicers)
            if any(connects(c, n, t) for n, t in edited)
            for at in c.tables
        }
        return [(n, t) for n, t in self.tables if key(n, t.name) in linked - mine]

    def plans(
        self,
        tables: Sequence[Table],
        *,
        records: Sequence[tuple[Any, ...]] | None = None,
        slicers: Sequence[xlio.SlicerCache] | None = None,
        timelines: Sequence[xlio.TimelineCache] | None = None,
        source: tuple[str, str] | None = None,
    ) -> list[tuple[Sheet, _pivots.Refresh]]:
        """Each table's refresh, checked: over its source, or over ``records``, its cache's.

        ``source``: another sheet and range the tables read from now on.

        ``slicers``, ``timelines``: the caches as an edit leaves them.
        """
        workbook = self._workbook
        slicers = self.slicers if slicers is None else slicers
        timelines = self.timelines if timelines is None else timelines
        out = []
        for name, table in tables:
            sheet = workbook[name]
            part = sheet._read_part(self.data, table.part)
            cache = sheet._read_part(self.data, table.cache.part)
            if b"<pivotTableDefinition" not in part or b"<pivotCacheDefinition" not in cache:
                # another program's names with a prefix, which xlio refuses only at the save
                raise UnsupportedError(
                    "pivot.source", f"pivot table {table.name!r} is written in another program's "
                    "spelling, which xlcraft does not rewrite: nothing was changed", sheet=name,
                )  # fmt: skip
            _pivots.check(name, table, cache)
            values: list[list[Any]] = []
            codes: dict[tuple[int, int], tuple[str, int]] = {}
            now = workbook._now
            read: tuple[str, str] | None = None
            if records is None:
                found = source or self._sources.get(table.cache.part)
                if found is None:
                    raise UnsupportedError(
                        "pivot.source", f"pivot table {table.name!r} has a source that is no range "
                        "of the workbook: nothing was changed", sheet=name,
                    )  # fmt: skip
                source_sheet, ref = read = found
                if read not in self._cells:  # once, however many tables read it
                    self._cells[read] = workbook[source_sheet]._pivot_source(
                        ref, self.engine, self.data
                    )
                values, codes = self._cells[read]
            elif now is None:
                now = dt.datetime.now()  # one day for the computation and the file
            made = _pivots.plan(
                name, table, values, codes, date1904=workbook.date1904,
                author=workbook._author, now=now, custom_formats=self._custom,
                platform=workbook.platform,
                slicers=[c for c in slicers if connects(c, name, table)],
                timelines=[c for c in timelines if connects(c, name, table)],
                records=records, quirks=workbook._quirks, items_held=self._items_held(table),
                unlisted=self._unlisted(table),
            )  # fmt: skip
            head = _HEAD.search(part)
            autofit = head is not None and _AUTOFIT.search(head[0]) is not None
            formats = _FORMATS.search(part) is not None
            out.append(
                (sheet, dataclasses.replace(made, autofit=autofit, formats=formats, read=read))
            )
        return out
