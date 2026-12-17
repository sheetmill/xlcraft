"""Slicers and timelines added, removed, connected and chosen in (private module).

Each edit is planned here over the records the pivot cache holds and written by xlio with every
table it changes, as Excel leaves them without a refresh (xlio's captures ``pivot_slicers`` and
``pivot_slicer_edits``, Windows: Excel for Mac's AppleScript reaches no slicer).
"""

from __future__ import annotations

import dataclasses
import datetime as dt
import math
from collections.abc import Mapping, Sequence
from typing import TYPE_CHECKING, Any, Literal

import xlio
from xlrecalc import pivot

from xlcraft import _reading
from xlcraft._errors import Notice, RefusedError, UnsupportedError
from xlcraft._layout import drawn_box, picture_box
from xlcraft._pivot_spec import UNCHANGED
from xlcraft._pivot_state import PivotState, Table, connects, key
from xlcraft._pivots import _engine, is_grouped, listed
from xlcraft._refs import cell_position
from xlcraft._slicers import _LEVELS, Level, shape_anchor

if TYPE_CHECKING:
    from xlcraft._workbook import Workbook

__all__ = ["SIZES", "add", "asked", "change", "choose", "connect", "level_number", "remove"]

Kind = Literal["slicer", "timeline"]
Cache = xlio.SlicerCache | xlio.TimelineCache
# what Excel gives a new one, in EMUs (capture pivot_slicer_edits)
SIZES = {"slicer": (1_828_800, 2_524_125), "timeline": (3_333_750, 1_371_600)}


def _find(state: PivotState, kind: Kind, name: str) -> tuple[str, Any, Cache]:
    """The sheet, the view and the cache of the slicer or timeline ``name``.

    Raises:
        KeyError: The workbook has none of that name (case aside).
        UnsupportedError: One of a table (``slicer.table``) or a data model (``slicer.data_model``).
    """
    views: Sequence[tuple[str, Any]] = (
        state.slicer_views if kind == "slicer" else state.timeline_views
    )
    caches: Sequence[Cache] = state.slicers if kind == "slicer" else state.timelines
    by_name = {c.name.casefold(): c for c in caches}
    for sheet, view in views:
        cache = by_name.get(view.cache.casefold())
        if view.name.casefold() != name.casefold() or cache is None:
            continue
        if getattr(cache, "olap", False):
            raise UnsupportedError(
                "slicer.data_model", f"the {kind} {view.name!r} filters a data model, which "
                "xlcraft does not edit: nothing was changed", sheet=sheet,
            )  # fmt: skip
        if cache.pivot_cache_id is None:
            raise UnsupportedError(
                "slicer.table", f"the {kind} {view.name!r} filters no pivot table but a table, "
                "which xlcraft does not edit: nothing was changed", sheet=sheet,
            )  # fmt: skip
        return sheet, view, cache
    raise KeyError(f"the workbook has no {kind} {name!r}")


def _shown(table: xlio.PivotTable, field: str) -> xlio.PivotTable:
    """``table`` with the slicer's items in ``field``'s report filter, not one chosen there."""
    names = [f.name for f in table.cache.fields]
    return dataclasses.replace(table, page_fields=tuple(
        dataclasses.replace(p, item=None) if names[p.field] == field else p
        for p in table.page_fields
    ))  # fmt: skip


def _placed(table: xlio.PivotTable, field: str) -> bool:
    """Whether ``field`` is on the table's rows, columns or report filters."""
    names = [f.name for f in table.cache.fields]
    on = (*table.row_fields, *table.column_fields, *(p.field for p in table.page_fields))
    return any(names[i] == field for i in on if i >= 0)


def _guard(workbook: Workbook, tables: Sequence[Table]) -> None:
    for sheet, _ in tables:
        workbook[sheet]._guard("sheet")


class _Edit:
    """The caches as an edit leaves them, and the tables it changes."""

    def __init__(self, state: PivotState, changed: Sequence[Table], old: Cache | None,
                 new: Cache | None) -> None:  # fmt: skip
        self.state = state

        def after(caches: Sequence[Any], kind: type) -> list[Any]:
            kept = [new if c is old else c for c in caches if c is not old or new is not None]
            return [*kept, new] if old is None and isinstance(new, kind) else kept

        self.slicers: list[xlio.SlicerCache] = after(state.slicers, xlio.SlicerCache)
        self.timelines: list[xlio.TimelineCache] = after(state.timelines, xlio.TimelineCache)
        self.tables = [*changed, *(state.beside(changed, self.slicers) if changed else ())]

    def plans(self) -> list[Any]:
        if not self.tables:
            return []
        return self.state.plans(
            self.tables, records=self.state.records(self.tables[0][1]), slicers=self.slicers,
            timelines=self.timelines,
        )  # fmt: skip


def choose(workbook: Workbook, kind: Kind, name: str, choice: Any) -> None:
    """A slicer's items, or a timeline's first and last day, chosen; ``None`` for all."""
    state = workbook._pivot_state()
    _, view, cache = _find(state, kind, name)
    tables = [(n, t) for n, t in state.tables if connects(cache, n, t)]
    if not tables:
        raise ValueError(f"the {kind} {view.name!r} filters no pivot table")
    _guard(workbook, tables)
    new: Cache
    if isinstance(cache, xlio.SlicerCache):
        choice = None if choice is None else _items(tables[0][1], cache, choice)
        values = _values(tables[0][1], cache.source_name)
        chosen = {pivot.identity(_engine(v)) for v in (values if choice is None else choice)}
        new = dataclasses.replace(cache, items=tuple(
            dataclasses.replace(
                i, selected=i.index < len(values)
                and pivot.identity(_engine(values[i.index])) in chosen)
            for i in cache.items
        ))  # fmt: skip
        tables = [(n, _shown(t, cache.source_name)) for n, t in tables]
    else:
        new = dataclasses.replace(
            cache, selection=choice, filter_type="unknown" if choice is None else "dateBetween"
        )
    plans = _Edit(state, tables, cache, new).plans()
    book = workbook._pkg.book
    if kind == "slicer":
        workbook._written(plans, lambda given: book.set_slicer_items(cache.name, choice, given))
    else:
        workbook._written(
            plans, lambda given: book.set_timeline_selection(cache.name, choice, given)
        )


def _values(table: xlio.PivotTable, field: str) -> Sequence[Any]:
    return next((listed(f) for f in table.cache.fields if f.name == field), ())


def _items(table: xlio.PivotTable, cache: xlio.SlicerCache, given: Sequence[Any]) -> list[Any]:
    """The items named, as the pivot cache holds them.

    Raises:
        ValueError: None named, or one the slicer does not list.
    """
    values = _values(table, cache.source_name)
    listed = {
        pivot.identity(_engine(values[i.index])): values[i.index]
        for i in cache.items
        if i.index < len(values)
    }
    out = []
    for v in given:
        if isinstance(v, dt.date) and not isinstance(v, dt.datetime):
            v = dt.datetime(v.year, v.month, v.day)
        if pivot.identity(v) not in listed:
            raise ValueError(f"the slicer of {cache.source_name!r} has no item {v!r}")
        out.append(listed[pivot.identity(v)])
    if not out:
        raise ValueError("a slicer with no item chosen: clear_slicer chooses them all")
    return out


def connect(workbook: Workbook, kind: Kind, name: str, sheet: str, table: str, on: bool) -> None:
    """A slicer or timeline connected to a pivot table, or no longer (Report Connections)."""
    state = workbook._pivot_state()
    _, view, cache = _find(state, kind, name)
    found = state.table(sheet, table)
    if connects(cache, sheet, found) == on:
        if on:
            return
        raise ValueError(f"the {kind} {view.name!r} is not connected to pivot table {found.name!r}")
    _guard(workbook, [(sheet, found)])
    here = workbook[sheet].name
    if on:
        if found.cache.pivot_cache_id != cache.pivot_cache_id:
            raise RefusedError(
                "pivot.slicer", f"pivot table {found.name!r} and those the {kind} {view.name!r} "
                f"filters do not share a copy of the source data, and a {kind} connects only "
                "tables that share one, as in Excel: after refresh_pivots(), add the table with "
                "share_cache=True", sheet=here,
            )  # fmt: skip
        if any(c.source_name == cache.source_name and connects(c, here, found)
               for c in (state.slicers if kind == "slicer" else state.timelines)):  # fmt: skip
            raise UnsupportedError(
                "pivot.slicer", f"pivot table {found.name!r} has another {kind} on "
                f"{cache.source_name!r}, which Excel joins with this one: nothing was changed",
                sheet=here,
            )  # fmt: skip
        tables = (*cache.tables, (here, found.name))
        changed = [(here, _shown(found, cache.source_name) if kind == "slicer" else found)]
    else:
        tables = tuple(t for t in cache.tables if key(*t) != key(here, found.name))
        changed = [] if _placed(found, cache.source_name) else [(here, found)]
    new: Any = dataclasses.replace(cache, tables=tables)
    plans = _Edit(state, changed, cache, new).plans()
    book = workbook._pkg.book
    write: Any = book.set_slicer_tables if kind == "slicer" else book.set_timeline_tables
    workbook._written(plans, lambda given: write(cache.name, tables, given))


def remove(workbook: Workbook, kind: Kind, name: str) -> None:
    """A slicer or timeline deleted; its cache too where no other shows it."""
    state = workbook._pivot_state()
    sheet, view, cache = _find(state, kind, name)
    workbook[sheet]._guard("edit_objects")
    views: Sequence[tuple[str, Any]] = (
        state.slicer_views if kind == "slicer" else state.timeline_views
    )
    last = sum(v.cache.casefold() == cache.name.casefold() for _, v in views) == 1
    freed = [
        (n, t) for n, t in state.tables
        if last and connects(cache, n, t) and not _placed(t, cache.source_name)
    ]  # fmt: skip
    _guard(workbook, freed)
    plans = _Edit(state, freed, cache, None if last else cache).plans()
    here = workbook._pkg.sheet(sheet)
    own: str = view.name
    write = here.remove_slicer if kind == "slicer" else here.remove_timeline
    workbook._written(plans, lambda given: write(own, given))


def add(
    workbook: Workbook, kind: Kind, sheet: str, table: str, field: str, *, table_sheet: str,
    box: xlio.edit.DrawingBox, name: str | None, then: Mapping[str, Any], **settings: Any,
) -> str:  # fmt: skip
    """A slicer or timeline of a pivot table's field put on ``sheet``; its name.

    ``then``: what :func:`change` sets of it after.
    """
    state = workbook._pivot_state()
    found = state.table(table_sheet, table)
    at = (workbook[table_sheet].name, found.name)
    names = [f.name for f in found.cache.fields]
    if field not in names:
        raise ValueError(f"pivot table {found.name!r} has no field {field!r}: one of {names}")
    k = names.index(field)
    used = found.cache.fields[k]
    _guard(workbook, [(at[0], found)])
    if used.formula is not None:
        raise RefusedError("pivot.slicer", f"a calculated field, {field!r}, takes no {kind}")
    if kind == "timeline" and is_grouped(used):
        raise RefusedError(
            "pivot.slicer", f"a timeline on {field!r}, whose items are groups: it takes the dates "
            "they group", sheet=at[0],
        )  # fmt: skip
    views: list[tuple[str, Any]] = [*state.slicer_views, *state.timeline_views]
    taken = {v.name.casefold() for _, v in views}
    if name is not None and (not name or name.casefold() in taken):
        raise ValueError(f"a {kind} needs a name of its own: {name!r}")
    caches: Sequence[Cache] = state.slicers if kind == "slicer" else state.timelines
    if any(c.source_name == field and connects(c, at[0], found) for c in caches):
        raise RefusedError(
            "pivot.slicer", f"pivot table {found.name!r} has a {kind} on {field!r}: Excel makes "
            "no second one", sheet=at[0],
        )  # fmt: skip
    new: Cache
    if kind == "timeline":
        stored = [n for n, f in enumerate(found.cache.fields) if f.database_field]
        held = [r[stored.index(k)] for r in state.records(found)]
        held = [v for v in held if v is not None]
        if not held or not all(isinstance(v, dt.datetime) for v in held):
            raise RefusedError("pivot.slicer", f"a timeline on {field!r}, which holds no dates "
                               "or other values too", sheet=at[0])  # fmt: skip
        new = xlio.TimelineCache("", field, found.cache.pivot_cache_id, (at,))
    else:
        own = {i.index: i.hidden for i in found.fields[k].items if i.type == "data"}
        page = next((p.item for p in found.page_fields if p.field == k), None)
        if page is not None:
            one = found.fields[k].items[page].index
            own = {n: n != one for n in range(len(listed(used)))}
        new = xlio.SlicerCache("", field, found.cache.pivot_cache_id, (at,), tuple(
            xlio.SlicerItem(n, not own.get(n, False)) for n in range(len(listed(used)))
        ))  # fmt: skip
    plans = _Edit(state, [(at[0], found)], None, new).plans()
    here = workbook._pkg.sheet(sheet)
    made: list[str] = []

    def write(given: Any) -> dict[tuple[str, str], str]:
        if kind == "slicer":
            view: Any = here.add_slicer(field, [at], given, box=box, name=name, **settings)
        else:
            view = here.add_timeline(field, [at], given, box=box, name=name, **settings)
        made.append(view.name)
        return dict.fromkeys(given, "")  # every item chosen: no table changes its cells

    with workbook._all_or_none(state):
        workbook._written(plans, write)
        workbook._rebase()  # its parts in, for the next edit to find
        if then:
            change(workbook, kind, made[0], then)
    return made[0]


_VIEW = {
    "slicer": {"name": "name", "style": "style", "columns": "column_count",
               "button_height": "row_height", "show_header": "show_header"},
    "timeline": {"name": "name", "style": "style", "show_header": "show_header",
                 "show_selection_label": "show_selection_label",
                 "show_time_level": "show_time_level", "show_scrollbar": "show_scrollbar"},
}  # fmt: skip
"""A view's settings, by xlio's names for them; ``caption`` and ``level`` beside them."""
_CACHE = {
    "sort": "sort_order", "sort_using_custom_lists": "custom_list_sort",
    "hide_items_with_no_data": "hide_items_with_no_data", "show_deleted_items": "show_missing",
}  # fmt: skip
"""A slicer's settings that are its cache's, likewise; the two of ``cross_filter`` beside them."""
_PLACE = ("cell", "width", "height")


def is_length(value: object) -> bool:
    """Whether ``value`` is a size in points: a positive number."""
    return (
        isinstance(value, int | float)
        and not isinstance(value, bool)
        and math.isfinite(value)
        and value > 0
    )


def asked(**settings: Any) -> dict[str, Any]:
    """The settings a call gives."""
    return {k: v for k, v in settings.items() if v is not UNCHANGED}


def change(workbook: Workbook, kind: Kind, name: str, given: Mapping[str, Any]) -> None:
    """A slicer's or timeline's settings changed: those of ``given``."""
    state = workbook._pivot_state()
    sheet, view, cache = _find(state, kind, name)
    new_view = _set_view(kind, view, cache, given)
    new = _set_cache(cache, given) if isinstance(cache, xlio.SlicerCache) else cache
    place = {k: given[k] for k in _PLACE if k in given}
    if new_view != view or place or new != cache:
        # a slicer on a protected sheet cannot be selected, nor its settings opened; those of its
        # cache are taken while a pivot table's sheet is protected (capture slicer_settings)
        workbook[sheet]._guard("edit_objects")
    box = _box(workbook, state, sheet, kind, view.name, place) if place else None
    plans: list[Any] = []
    if new != cache:
        tables = [(n, t) for n, t in state.tables if connects(cache, n, t)]
        if not tables:
            raise UnsupportedError(
                "pivot.slicer", f"the slicer {view.name!r} filters no pivot table: the settings of "
                "its items are not changed then, and nothing was", sheet=sheet,
            )  # fmt: skip
        plans = _Edit(state, tables, cache, new).plans()
    if new_view == view and box is None and new == cache:
        return
    package = workbook._pkg
    with workbook._all_or_none(state):
        if new_view != view or box is not None:
            here: Any = package.sheet(sheet)
            (here.set_slicer if kind == "slicer" else here.set_timeline)(
                view.name, new_view, box=box
            )
        if isinstance(new, xlio.SlicerCache) and new != cache:
            definition = new
            workbook._written(plans, lambda g: package.book.set_slicer_cache(definition, g))
        workbook._edited()
        workbook._rebase()  # its parts in, for the next edit to find
    if new != cache:
        _note_shared(workbook, state, sheet, view, new_view.name)


def _set_view(kind: Kind, view: Any, cache: Cache, given: Mapping[str, Any]) -> Any:
    """The view with the settings of its own that are given.

    Raises:
        ValueError: A number of columns, a height or a level that is none.
    """
    columns = given.get("columns", 1)
    if isinstance(columns, bool) or not isinstance(columns, int) or columns < 1:
        raise ValueError(f"a slicer has one column of buttons or more: {columns!r}")
    if not is_length(given.get("button_height", 1)):
        raise ValueError(f"a button's height in points is a positive number: "
                         f"{given['button_height']!r}")  # fmt: skip
    for size in (given.get("width", 1), given.get("height", 1)):
        if not is_length(size):
            raise ValueError(f"a {kind}'s size in points is a positive number: {size!r}")
    new = {theirs: given[ours] for ours, theirs in _VIEW[kind].items() if ours in given}
    if "caption" in given:
        new["caption"] = cache.source_name if given["caption"] is None else given["caption"]
    if "level" in given:
        new["level"] = level_number(given["level"])
    return dataclasses.replace(view, **new)


_LAST, _IN_PLACE = "showItemsWithDataAtTop", "showItemsWithNoData"


def _set_cache(cache: xlio.SlicerCache, given: Mapping[str, Any]) -> xlio.SlicerCache:
    """The slicer's cache with its settings that are given.

    As the dialog leaves the two settings of ``cross_filter`` (capture ``slicer_settings``, both
    platforms): items marked again after they were not stand in their places; items hidden, or shown
    again, are marked and last.

    Raises:
        ValueError: An order of another name, or a setting the dialog has no place for: items put
            last that are not marked, or hidden and not marked, or in their places.
    """
    if given.get("sort", "ascending") not in ("ascending", "descending"):
        raise ValueError(f"sort={given['sort']!r}: 'ascending' or 'descending'")
    new = {theirs: given[ours] for ours, theirs in _CACHE.items() if ours in given}
    made = dataclasses.replace(cache, **new)
    turned = made.hide_items_with_no_data != cache.hide_items_with_no_data
    held = _LAST if turned else cache.cross_filter
    marked = given.get("mark_items_with_no_data", held != "none")
    last = given.get("items_with_no_data_last", held == _LAST)
    if made.hide_items_with_no_data and (
        given.get("mark_items_with_no_data") is False
        or given.get("items_with_no_data_last") is False
    ):
        raise ValueError(
            "items without data that are hidden (hide_items_with_no_data) are marked, "
            "and last when shown again: Excel turns the two settings off then"
        )
    if not marked and given.get("items_with_no_data_last"):
        raise ValueError(
            "items_with_no_data_last=True without mark_items_with_no_data: Excel puts "
            "last only the items it marks"
        )
    cross: Any = "none" if not marked else _LAST if last else _IN_PLACE
    return dataclasses.replace(made, cross_filter=cross)


def _box(
    workbook: Workbook, state: PivotState, sheet: str, kind: Kind, name: str,
    place: Mapping[str, Any],
) -> xlio.edit.DrawingBox:  # fmt: skip
    """A slicer's or timeline's place with what ``place`` changes of it."""
    with _reading.shared(state.data) as book:
        anchor = shape_anchor(book.sheet(sheet), kind, name)
    layout = workbook[sheet]._layout()
    drawn = None if anchor is None else drawn_box(layout, anchor)
    if anchor is None or drawn is None:
        raise UnsupportedError(
            "slicer.drawing_group", f"the {kind} {name!r} is in a group of drawings, which xlcraft "
            "does not move or size: nothing was changed", sheet=sheet,
        )  # fmt: skip
    left, top, cx, cy = drawn
    cx = round(place["width"] * 12700) if "width" in place else cx
    cy = round(place["height"] * 12700) if "height" in place else cy
    at = anchor.from_
    if "cell" in place:
        box = picture_box(layout, *cell_position(place["cell"]), cx, cy)
    elif at is None:
        box = picture_box(layout, 1, 1, cx, cy, (max(left, 0), max(top, 0)))
    else:
        offset = (max(at.column_offset, 0), max(at.row_offset, 0))
        box = picture_box(layout, at.row + 1, at.column + 1, cx, cy, offset)
    # it moves and sizes with the cells as before
    edit_as = anchor.edit_as if anchor.kind == "twoCell" else anchor.kind
    return dataclasses.replace(box, anchor=dataclasses.replace(box.anchor, edit_as=edit_as))


def _note_shared(
    workbook: Workbook, state: PivotState, sheet: str, view: xlio.Slicer, name: str
) -> None:
    """Report the other slicers of a cache whose settings changed."""
    others = [(n, v) for n, v in state.slicer_views
              if v.cache.casefold() == view.cache.casefold() and v.name != view.name]  # fmt: skip
    if not others:
        return
    names = ", ".join(f"{v.name!r} on {n!r}" for n, v in others)
    workbook._notice(
        Notice(
            "slicer.shared", "changed",
            f"the item settings changed of slicer {name!r} are changed in every slicer that shares "
            f"its choice: {names}",
            sheet=sheet, count=len(others), context={"slicer": name, "others": names},
        )
    )  # fmt: skip


def level_number(level: Level) -> int:
    if level not in _LEVELS:
        raise ValueError(f"a timeline's level is one of {_LEVELS}: {level!r}")
    return _LEVELS.index(level)
