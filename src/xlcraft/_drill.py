"""The records behind a pivot table's value or total cell, as Show Details gives them (private).

Capture ``pivot_drill`` (both platforms): the cache's records (not the source's cells), every
source column in the cache's order (a calculated field's left out), those the cell's row and
column lines name (each line's items, a subtotal's outer ones, none for a grand total) under
the report filters' chosen items, without the hidden items and those the label and date filters
and timelines leave out (``_pivots.kept_records``), ordered by every axis field's items as the
table shows them (the row fields from the innermost, then the column fields), the order they are
gathered in among equals (:func:`_gathered`). A calculated item has no records.
"""

from __future__ import annotations

import dataclasses
import datetime as dt
from collections.abc import Callable, Mapping, Sequence
from typing import Any

import xlio
import xlrecalc
from xlrecalc import pivot

from xlcraft._pivot_state import no_records
from xlcraft._pivots import _PERIODS
from xlcraft._refs import area
from xlcraft._viewer import EN_US, Viewer

__all__ = ["DATE_FORMAT", "Details", "details"]

DATE_FORMAT = 14  # a date, whatever the cache's own format (capture pivot_drill, month and quarter)
DATE_TIME_FORMAT = 22  # a date with a time of day, in its own cell alone (f_label, f_date)


@dataclasses.dataclass(frozen=True, slots=True)
class Details:
    """The records behind a cell: the columns' names, the rows, each column's format id."""

    names: list[str]
    rows: list[list[Any]]
    formats: list[int]


def _lines(lines: Sequence[xlio.PivotLine]) -> list[tuple[str, tuple[int, ...]]]:
    """The file's lines with their repeated members written out: each line's type and items."""
    out: list[tuple[str, tuple[int, ...]]] = []
    previous: tuple[int, ...] = ()
    for line in lines:
        members = previous[: line.repeat] + tuple(line.members)
        out.append((line.type, () if line.type in ("grand", "blank") else members))
        previous = members
    return out


def _engine(value: Any) -> Any:
    return xlrecalc.ErrorValue(str(value)) if isinstance(value, xlio.ErrorCode) else value


def _group_of(
    cache: xlio.PivotCache, k: int, values: Sequence[Any], viewer: Viewer
) -> dict[Any, int]:
    """Each base value's group in grouped field ``k``, by its identity.

    An index into the group's items, as the table's items index them.

    By hand, the base item's group (``discretePr``); by ranges, through ``xlrecalc.pivot``'s own
    grouping over the values, the cache's bounds given, its groups matched to the cache's in order.
    """
    field = cache.fields[k]
    group = field.group
    assert group is not None
    base_index = k if group.base is None else group.base
    base = cache.fields[base_index]
    if group.discrete:
        at = {pivot.identity(_engine(v)): n for n, v in enumerate(base.items)}
        return {key: group.discrete[n] for key, n in at.items() if n < len(group.discrete)}
    r = group.range
    assert r is not None
    distinct = list({pivot.identity(_engine(v)): v for v in values}.values())
    probe = "\u0000value"  # a copy of the base column, its items one line each
    grouping = pivot.Grouping(base.name, r.group_by, r.start, r.end, r.interval)
    result = pivot.compute(
        {base.name: [_engine(v) for v in distinct], probe: [_engine(v) for v in distinct]},
        rows=[field.name, probe],
        values=[(probe, "count")],
        **viewer.options,
        fields={field.name: pivot.Field(subtotals=False, grouping=grouping)},
    )
    # the cache's texts are of the region it was last refreshed in, the ones made here the viewer's:
    # the groups stand in the same order in both
    own = result.groups[field.name].items if field.name in result.groups else ()
    named = own if len(own) == len(group.items) else group.items
    texts = {str(t): n for n, t in enumerate(named)}
    groups = result.items[field.name]
    values_out = result.items[probe]
    out = {}
    for line in result.row_lines:
        if line.kind != "item" or len(line.members) != 2:
            continue
        g, v = line.members
        text = str(groups[g].value)
        if text in texts:
            out[pivot.identity(values_out[v].value)] = texts[text]
    return out


def _filtered_by(cache: xlio.PivotCache, k: int) -> int | None:
    """The field whose filters an item of field ``k`` named by a cell stands in place of.

    Its own; for the finest period a date is grouped by, the date's (``f_periods_cut``: February
    gives its every record, its quarter and its year the filtered ones; months alone,
    ``f_months*``); for a coarser one, none.
    """
    group = cache.fields[k].group
    if group is None or group.base is None or group.base == k:
        return k
    if group.range is None or group.range.group_by not in _PERIODS:
        return None
    periods = [
        _PERIODS.index(f.group.range.group_by) for f in cache.fields
        if f.group is not None and f.group.range is not None and f.group.base == group.base
        and f.group.range.group_by in _PERIODS
    ]  # fmt: skip
    return group.base if _PERIODS.index(group.range.group_by) == min(periods) else None


def _gathered(records: Sequence[Any], wanted: Sequence[bool]) -> list[Any]:
    """The records wanted, in the order Excel gathers them.

    Each place from the front holding one not wanted takes the last one wanted beyond it: those
    at the front keep the cache's order, those brought forward come last first (capture
    ``pivot_drill``: ``c_hidden``, ``s_off_axis``, ``t_off_axis``).
    """
    out = []
    end = len(records) - 1
    for k, record in enumerate(records):
        if k > end:
            break
        if wanted[k]:
            out.append(record)
            continue
        while end > k and not wanted[end]:
            end -= 1
        if end <= k:
            break
        out.append(records[end])
        end -= 1
    return out


def time_alone(value: Any) -> Any:
    """A record's value, a time of day alone (on the day the cache counts from) as a ``time``."""
    if isinstance(value, dt.datetime) and value.date() == dt.date(1899, 12, 30):
        return value.time()
    return value


def details(
    table: xlio.PivotTable, row: int, column: int, viewer: Viewer = EN_US, *,
    kept: Callable[[Mapping[str, Sequence[Any]], set[str]], Sequence[bool]] | None = None,
) -> Details:  # fmt: skip
    """The records behind the cell at (``row``, ``column``) of ``table``.

    ``kept`` gives whether the table's filters keep each of the cache's records, given by field,
    with the fields the cell names an item of (:func:`_filtered_by`).

    Raises:
        ValueError: The cell is not one of the table's value or total cells.
    """
    loc = table.location
    r1, c1, r2, c2 = area(loc.ref)
    top, left = r1 + loc.first_data_row, c1 + loc.first_data_column
    if not (top <= row <= r2 and left <= column <= c2):
        raise ValueError(f"not a value or total cell of pivot table {table.name!r}")
    rows, columns = _lines(table.row_items), _lines(table.column_items)
    i, j = row - top, column - left
    if i >= len(rows) or j >= len(columns):
        raise ValueError(f"not a value or total cell of pivot table {table.name!r}")
    cache = table.cache
    stored = [k for k, f in enumerate(cache.fields) if f.database_field]
    records = list(cache.records())
    if not records:
        raise no_records(table)
    position = {k: n for n, k in enumerate(stored)}

    groups: dict[int, dict[Any, int]] = {}

    def item_of(k: int, record: tuple[Any, ...]) -> Any:
        """The record's item in field ``k``: its group's index, or its value's identity."""
        group = cache.fields[k].group
        if group is not None and (group.range is not None or group.discrete):
            base = k if group.base is None else group.base
            if k not in groups:
                values = [r[position[base]] for r in records]
                groups[k] = _group_of(cache, k, values, viewer)
            return groups[k].get(pivot.identity(_engine(record[position[base]])))
        return pivot.identity(_engine(record[position[k]]))

    def key_of(k: int, x: int) -> Any:
        """Field ``k``'s shared item ``x`` as :func:`item_of` gives a record's."""
        group = cache.fields[k].group
        if group is not None and (group.range is not None or group.discrete):
            return x
        return pivot.identity(_engine(cache.fields[k].items[x]))

    wanted: list[tuple[int, Any]] = []
    for fields, (_, members) in ((table.row_fields, rows[i]), (table.column_fields, columns[j])):
        for k, m in zip(fields, members, strict=False):
            if k < 0:  # the values field's place: no records left out
                continue
            item = table.fields[k].items[m]
            if item.index is not None:
                wanted.append((k, key_of(k, item.index)))
    for page in table.page_fields:
        if page.item is not None:
            item = table.fields[page.field].items[page.item]
            if item.index is not None:
                wanted.append((page.field, key_of(page.field, item.index)))
    hidden = {
        k: {key_of(k, x.index) for x in f.items if x.hidden and x.index is not None}
        for k, f in enumerate(table.fields)
        if any(x.hidden for x in f.items)
    }
    passing: Sequence[bool] = [True] * len(records)
    if kept is not None:
        bases = {b for k, _ in wanted if (b := _filtered_by(cache, k)) is not None}
        passing = kept(
            {
                cache.fields[k].name: [_engine(r[position[k]]) for r in records]
                for k in stored
                if cache.fields[k].formula is None
            },
            {cache.fields[k].name for k in bases},
        )
    chosen = _gathered(records, [
        passes
        and all(item_of(k, r) == want for k, want in wanted)
        and not any(item_of(k, r) in keys for k, keys in hidden.items())
        for r, passes in zip(records, passing, strict=True)
    ])  # fmt: skip
    axis = [k for k in (*reversed(table.row_fields), *table.column_fields) if k >= 0]
    shown = {
        k: {key_of(k, x.index): n for n, x in enumerate(table.fields[k].items)
            if x.type == "data" and x.index is not None}
        for k in axis
    }  # fmt: skip
    chosen.sort(key=lambda r: [shown[k].get(item_of(k, r), len(shown[k])) for k in axis])
    columns_kept = [k for k in stored if cache.fields[k].formula is None]
    out_rows = [[_engine(r[position[k]]) for k in columns_kept] for r in chosen]
    formats = []  # a date as m/d/yyyy whatever the cache's format, the rest General (pivot_drill)
    for k in columns_kept:
        f = cache.fields[k]
        dates = f.contains_date or any(isinstance(r[position[k]], dt.datetime) for r in chosen)
        formats.append(DATE_FORMAT if dates else 0)
    return Details([cache.fields[k].name for k in columns_kept], out_rows, formats)
