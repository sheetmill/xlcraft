"""Slicers and timelines added, removed, connected and chosen in (private module).

Each edit is planned here over the records the pivot cache holds and written by xlio with every
table it changes, as Excel leaves them without a refresh (xlio's captures ``pivot_slicers`` and
``pivot_slicer_edits``, Windows: Excel for Mac's AppleScript reaches no slicer).
"""

from __future__ import annotations

import dataclasses
import datetime as dt
from collections.abc import Sequence
from typing import TYPE_CHECKING, Any, Literal

import xlio
from xlrecalc import pivot

from xlcraft._errors import RefusedError, UnsupportedError
from xlcraft._pivot_state import PivotState, Table, connects, key
from xlcraft._pivots import _engine
from xlcraft._slicers import _LEVELS, Level

if TYPE_CHECKING:
    from xlcraft._workbook import Workbook

__all__ = ["SIZES", "add", "choose", "connect", "level_number", "remove"]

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
    return next((f.items for f in table.cache.fields if f.name == field), ())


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
    box: xlio.edit.DrawingBox, name: str | None, **settings: Any,
) -> str:  # fmt: skip
    """A slicer or timeline of a pivot table's field put on ``sheet``; its name."""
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
    if used.group is not None:
        raise UnsupportedError(
            "pivot.slicer", f"a {kind} on {field!r}, a grouped field, is not written yet: nothing "
            "was changed", sheet=at[0],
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
            own = {n: n != one for n in range(len(used.items))}
        new = xlio.SlicerCache("", field, found.cache.pivot_cache_id, (at,), tuple(
            xlio.SlicerItem(n, not own.get(n, False)) for n in range(len(used.items))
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

    workbook._written(plans, write)
    workbook._rebase()  # its parts in, for the next edit to find
    return made[0]


def level_number(level: Level) -> int:
    if level not in _LEVELS:
        raise ValueError(f"a timeline's level is one of {_LEVELS}: {level!r}")
    return _LEVELS.index(level)
