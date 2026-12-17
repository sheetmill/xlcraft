"""Read-only views of a workbook's slicers and timelines (private module)."""

from __future__ import annotations

import datetime as dt
from collections.abc import Iterator, Mapping
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any, Literal

import xlio

from xlcraft import _reading
from xlcraft._layout import Layout, drawn_box, picture_box
from xlcraft._pivots import _engine, listed
from xlcraft._refs import PlatformName, address

__all__ = ["SlicerView", "TimelineView", "shape_anchor"]

if TYPE_CHECKING:
    from xml.etree import ElementTree as ET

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
        show_header: Its header is shown.
        button_height: Its buttons' height in points.
        cell: The cell its top-left corner is in; ``None`` for one in a group of drawings.
        width: Its width in points, or ``None`` likewise.
        height: Its height in points, or ``None`` likewise.
        sort: ``"ascending"`` or ``"descending"``; ``None``, as the settings below, for a slicer
            of a table or of a data model, whose settings are not read. These settings are every
            slicer's that shares its choice.
        sort_using_custom_lists: The workbook's custom lists order its items.
        hide_items_with_no_data: The items of ``without_data`` are not shown.
        mark_items_with_no_data: They are shown paler.
        items_with_no_data_last: They come after the others; ``False`` where they are not marked.
        show_deleted_items: Items gone from the source are listed.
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
    show_header: bool
    button_height: float
    cell: str | None
    width: float | None
    height: float | None
    sort: Literal["ascending", "descending"] | None
    sort_using_custom_lists: bool | None
    hide_items_with_no_data: bool | None
    mark_items_with_no_data: bool | None
    items_with_no_data_last: bool | None
    show_deleted_items: bool | None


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
        style: Its timeline style, or ``None`` for the workbook's default.
        show_header: Its header is shown.
        show_selection_label: The dates chosen are written below it.
        show_time_level: The choice of periods is shown.
        show_scrollbar: Its scrollbar is shown.
        cell: The cell its top-left corner is in; ``None`` for one in a group of drawings.
        width: Its width in points, or ``None`` likewise.
        height: Its height in points, or ``None`` likewise.
    """

    name: str
    sheet: str
    caption: str | None
    field: str
    tables: tuple[tuple[str, str], ...]
    level: Level
    start: dt.date | None
    end: dt.date | None
    style: str | None
    show_header: bool
    show_selection_label: bool
    show_time_level: bool
    show_scrollbar: bool
    cell: str | None
    width: float | None
    height: float | None


def shape_anchor(sheet: xlio.Sheet, kind: Literal["slicer", "timeline"], name: str) -> (
    xlio.Anchor | None
):  # fmt: skip
    """Where the shape of a slicer or timeline is anchored; ``None`` for one in a group."""
    wanted = "slicer" if kind == "slicer" else "timeslicer"

    def grouped(element: ET.Element) -> Iterator[tuple[ET.Element, bool]]:
        for child in element:
            inside = child.tag.rpartition("}")[2] == "grpSp"
            yield child, inside
            for e, within in grouped(child):
                yield e, within or inside

    for found in () if sheet.drawing is None else sheet.drawing.objects:
        for element, inside in () if found.source is None else grouped(found.source):
            if element.tag.rpartition("}")[2] == wanted and element.get("name") == name:
                return None if inside else found.anchor
    return None


class _Places:
    """Where the slicers and timelines of a workbook are: a cell, a width and a height."""

    def __init__(self, data: bytes, platform: PlatformName) -> None:
        self._data, self._platform = data, platform
        self._layouts: dict[str, Layout] = {}

    def of(
        self, sheet: xlio.Sheet, kind: Literal["slicer", "timeline"], name: str
    ) -> tuple[str | None, float | None, float | None]:
        anchor = shape_anchor(sheet, kind, name)
        if anchor is None:
            return None, None, None
        if sheet.name not in self._layouts:
            self._layouts[sheet.name] = Layout(self._data, sheet.name, self._platform)
        layout = self._layouts[sheet.name]
        box = drawn_box(layout, anchor)
        if box is None:
            return None, None, None
        left, top, width, height = box
        corner = anchor.from_ or picture_box(layout, 1, 1, width, height, (left, top)).anchor.from_
        assert corner is not None
        return address(corner.row + 1, corner.column + 1), width / 12700, height / 12700


def _items(book: xlio.Workbook) -> Mapping[tuple[int, str], tuple[object, ...]]:
    """Each pivot cache field's shared items, by the number slicers name the cache by."""
    out: dict[tuple[int, str], tuple[object, ...]] = {}
    for sheet in book:
        for table in sheet.pivot_tables:
            if table.cache.pivot_cache_id is not None:
                for f in table.cache.fields:
                    out[table.cache.pivot_cache_id, f.name] = tuple(_engine(v) for v in listed(f))
    return out


def _settings(cache: xlio.SlicerCache) -> tuple[Any, ...]:
    """The last six of a :class:`SlicerView`, its cache's."""
    if cache.olap or cache.pivot_cache_id is None:
        return (None,) * 6
    return (
        cache.sort_order, cache.custom_list_sort, cache.hide_items_with_no_data,
        cache.cross_filter != "none", cache.cross_filter == "showItemsWithDataAtTop",
        cache.show_missing,
    )  # fmt: skip


def slicers(data: bytes, platform: PlatformName) -> tuple[SlicerView, ...]:
    """The workbook's slicers, sheet by sheet."""
    with _reading.shared(data) as book:
        shared, places = _items(book), _Places(data, platform)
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
                    s.column_count, s.style, s.show_header, s.row_height,
                    *places.of(sheet, "slicer", s.name), *_settings(c),
                ))  # fmt: skip
    return tuple(out)


def timelines(data: bytes, platform: PlatformName) -> tuple[TimelineView, ...]:
    """The workbook's timelines, sheet by sheet."""
    with _reading.shared(data) as book:
        caches = {c.name.casefold(): c for c in book.timeline_caches}
        places = _Places(data, platform)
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
                    t.style, t.show_header, t.show_selection_label, t.show_time_level,
                    t.show_scrollbar, *places.of(sheet, "timeline", t.name),
                ))  # fmt: skip
    return tuple(out)
