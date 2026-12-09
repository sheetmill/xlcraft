"""Read-only views of a workbook's slicers and timelines (private module)."""

from __future__ import annotations

import datetime as dt
import io
from collections.abc import Mapping
from dataclasses import dataclass
from typing import Literal

import xlio

from xlcraft._pivots import _engine

__all__ = ["SlicerView", "TimelineView"]

Level = Literal["years", "quarters", "months", "days"]
_LEVELS: tuple[Level, ...] = ("years", "quarters", "months", "days")


@dataclass(frozen=True, slots=True)
class SlicerView:
    """A slicer, as :attr:`xlcraft.Workbook.slicers` reads it.

    Attributes:
        name: The slicer's own name (Slicer Settings, "Name to use in formulas" apart).
        sheet: The sheet that shows it.
        caption: The text of its header, or ``None``.
        field: The field it filters: a pivot table's, or a table's column.
        tables: The pivot tables it filters (Report Connections), each its sheet and its name.
            Slicers made from one another share them, and their choice.
        items: The field's items in the order it lists them (``None``: the blank); ``()`` for a
            slicer of a table or of a data model, whose items are not read.
        selected: The items chosen; all of them where nothing is filtered.
        without_data: The items no record shown by the other slicers, timelines and filters has.
        columns: Its buttons' columns.
        style: Its slicer style, or ``None`` for the workbook's default.
    """

    name: str
    sheet: str
    caption: str | None
    field: str
    tables: tuple[tuple[str, str], ...]
    items: tuple[object, ...]
    selected: tuple[object, ...]
    without_data: tuple[object, ...]
    columns: int
    style: str | None


@dataclass(frozen=True, slots=True)
class TimelineView:
    """A timeline, as :attr:`xlcraft.Workbook.timelines` reads it.

    Attributes:
        name: The timeline's own name.
        sheet: The sheet that shows it.
        caption: The text of its header, or ``None``.
        field: The date field it filters.
        tables: The pivot tables it filters (Report Connections), each its sheet and its name.
        level: The periods it shows: ``"years"``, ``"quarters"``, ``"months"`` or ``"days"``.
        start: The first day chosen, or ``None`` where nothing is filtered.
        end: The last day chosen, included, or ``None``.
    """

    name: str
    sheet: str
    caption: str | None
    field: str
    tables: tuple[tuple[str, str], ...]
    level: Level
    start: dt.date | None
    end: dt.date | None


def _items(book: xlio.Workbook) -> Mapping[tuple[int, str], tuple[object, ...]]:
    """Each pivot cache field's shared items, by the number slicers name the cache by."""
    out: dict[tuple[int, str], tuple[object, ...]] = {}
    for sheet in book:
        for table in sheet.pivot_tables:
            if table.cache.pivot_cache_id is not None:
                for f in table.cache.fields:
                    out[table.cache.pivot_cache_id, f.name] = tuple(_engine(v) for v in f.items)
    return out


def slicers(data: bytes) -> tuple[SlicerView, ...]:
    """The workbook's slicers, sheet by sheet."""
    with xlio.open(io.BytesIO(data)) as book:
        shared = _items(book)
        caches = {c.name.casefold(): c for c in book.slicer_caches}
        out = []
        for sheet in book:
            for s in sheet.slicers:
                c = caches.get(s.cache.casefold())
                if c is None:
                    continue  # a slicer without its cache, which Excel does not show
                values = shared.get((c.pivot_cache_id or 0, c.source_name), ())
                known = [i for i in c.items if 0 <= i.index < len(values)]
                chosen = [i for i in known if i.selected] or known
                out.append(SlicerView(
                    s.name, sheet.name, s.caption, c.source_name, c.tables,
                    tuple(values[i.index] for i in known),
                    tuple(values[i.index] for i in chosen),
                    tuple(values[i.index] for i in known if i.no_data),
                    s.column_count, s.style,
                ))  # fmt: skip
    return tuple(out)


def timelines(data: bytes) -> tuple[TimelineView, ...]:
    """The workbook's timelines, sheet by sheet."""
    with xlio.open(io.BytesIO(data)) as book:
        caches = {c.name.casefold(): c for c in book.timeline_caches}
        out = []
        for sheet in book:
            for t in sheet.timelines:
                c = caches.get(t.cache.casefold())
                if c is None:
                    continue
                start, end = c.selection or (None, None)
                out.append(TimelineView(
                    t.name, sheet.name, t.caption, c.source_name, c.tables,
                    _LEVELS[t.level] if 0 <= t.level < len(_LEVELS) else "years",
                    start.date() if start else None, end.date() if end else None,
                ))  # fmt: skip
    return tuple(out)
