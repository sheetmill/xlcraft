"""The records behind a pivot table's value or total cell, as Show Details gives them (private).

Capture ``pivot_drill`` (both platforms): the cache's records (not the source's cells), every
source column in the cache's order (a calculated field's left out), those the cell's row and
column lines name (each line's items, a subtotal's outer ones, none for a grand total) under
the report filters' chosen items and without the hidden items, ordered by every axis field's
items as the table shows them (the row fields, then the column fields), the cache's order
among equals.
"""

from __future__ import annotations

import dataclasses
import datetime as dt
from collections.abc import Sequence
from typing import Any

import xlio
import xlrecalc
from xlrecalc import pivot

from xlcraft._refs import area

__all__ = ["DATE_FORMAT", "Details", "details"]

DATE_FORMAT = 14  # a date, whatever the cache's own format (capture pivot_drill, month and quarter)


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
    cache: xlio.PivotCache, k: int, values: Sequence[Any], platform: object
) -> dict[Any, int]:
    """Each base value's group in grouped field ``k``, by its identity.

    An index into the group's items, as the table's items index them.

    By hand, the base item's group (``discretePr``); by ranges, through ``xlrecalc.pivot``'s own
    grouping over the values, the cache's bounds given, its group texts matched to the cache's.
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
        platform=platform,  # type: ignore[arg-type]
        fields={field.name: pivot.Field(subtotals=False, grouping=grouping)},
    )
    texts = {str(t): n for n, t in enumerate(group.items)}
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


def details(table: xlio.PivotTable, row: int, column: int, platform: object = None) -> Details:
    """The records behind the cell at (``row``, ``column``) of ``table``.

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
    position = {k: n for n, k in enumerate(stored)}

    groups: dict[int, dict[Any, int]] = {}

    def item_of(k: int, record: tuple[Any, ...]) -> Any:
        """The record's item in field ``k``: its group's index, or its value's identity."""
        group = cache.fields[k].group
        if group is not None and (group.range is not None or group.discrete):
            base = k if group.base is None else group.base
            if k not in groups:
                values = [r[position[base]] for r in records]
                groups[k] = _group_of(cache, k, values, platform)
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
    chosen = [
        r
        for r in records
        if all(item_of(k, r) == want for k, want in wanted)
        and not any(item_of(k, r) in keys for k, keys in hidden.items())
    ]
    axis = [k for k in (*table.row_fields, *table.column_fields) if k >= 0]
    shown = {
        k: {key_of(k, x.index): n for n, x in enumerate(table.fields[k].items)
            if x.type == "data" and x.index is not None}
        for k in axis
    }  # fmt: skip
    chosen.sort(key=lambda r: [shown[k].get(item_of(k, r), len(shown[k])) for k in axis])
    columns_kept = [k for k in stored if cache.fields[k].formula is None]
    out_rows = [[_value(r[position[k]]) for k in columns_kept] for r in chosen]
    formats = []  # a date as m/d/yyyy whatever the cache's format, the rest General (pivot_drill)
    for k in columns_kept:
        f = cache.fields[k]
        dates = f.contains_date or any(isinstance(r[position[k]], dt.datetime) for r in chosen)
        formats.append(DATE_FORMAT if dates else 0)
    return Details([cache.fields[k].name for k in columns_kept], out_rows, formats)


def _value(value: Any) -> Any:
    return value
