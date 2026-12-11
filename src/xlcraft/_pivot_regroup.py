"""A field of an existing pivot table grouped or ungrouped, in every table on its cache.

As Excel groups one (xlio's capture ``pivot_regroup``, Windows): a grouping belongs to the cache.
Numbers are grouped in place; dates by a field a period, and items by hand by one more field, which
come after the cache's others. The table it is done from has the periods in the dates' place, the
coarsest first, or the groups made by hand just before their items. Another table with the dates on
its rows or columns has the periods before them, and one with them elsewhere has them on no axis, as
it has groups made by hand. Ungrouping takes those fields away again and puts dates that are on no
axis back in their place.
"""

from __future__ import annotations

import dataclasses
from collections.abc import Sequence
from typing import Any

import xlio
from xlrecalc import pivot

from xlcraft import _pivots
from xlcraft._pivot_spec import PivotField, PivotGroup

__all__ = ["finest", "regrouped", "slicers_after"]


def finest(field: str, group: PivotGroup) -> str:
    """The field that takes the settings given for one grouped: the finest period's, or itself."""
    made = _pivots._group_fields(PivotField(field, group=group), [field])
    name, first = next(iter(made.items()))
    return field if first.by == "discrete" else name


def _added(cache: xlio.PivotCache, base: int) -> list[int]:
    """The fields grouping added to the cache for ``base``, the finest period first."""
    return [
        k for k, f in enumerate(cache.fields)
        if k != base and f.group is not None and f.group.base == base and not f.database_field
    ]  # fmt: skip


def _moved(table: xlio.PivotTable, cache: xlio.PivotCache, gone: Sequence[int]) -> xlio.PivotTable:
    """``table`` on ``cache``, the fields ``gone`` taken out of it and every index after them."""
    at = {k: n for n, k in enumerate(k for k in range(len(table.fields)) if k not in gone)}
    at[-2] = -2
    return dataclasses.replace(
        table, cache=cache,
        fields=tuple(
            dataclasses.replace(f, sort_by=None, sort_type="manual")
            if f.sort_by is not None and any(i in gone for i, _ in f.sort_by.line)
            else f if f.sort_by is None else dataclasses.replace(f, sort_by=dataclasses.replace(
                f.sort_by, line=tuple((at[i], n) for i, n in f.sort_by.line)))
            for k, f in enumerate(table.fields) if k not in gone
        ),
        row_fields=tuple(at[k] for k in table.row_fields if k not in gone),
        column_fields=tuple(at[k] for k in table.column_fields if k not in gone),
        page_fields=tuple(
            dataclasses.replace(p, field=at[p.field]) for p in table.page_fields
            if p.field not in gone
        ),
        data_fields=tuple(
            dataclasses.replace(d, field=at[d.field], base_field=at.get(d.base_field, -1)
                                if d.base_field >= 0 else d.base_field)
            for d in table.data_fields
        ),
        filters=tuple(
            dataclasses.replace(f, field=at[f.field]) for f in table.filters if f.field not in gone
        ),
        calculated_items=tuple(
            dataclasses.replace(c, field=at[c.field]) for c in table.calculated_items
        ),
    )  # fmt: skip


def _without_items(field: xlio.PivotField) -> xlio.PivotField:
    return dataclasses.replace(field, items=())


def _ungrouped(tables: Sequence[xlio.PivotTable], base: int) -> list[xlio.PivotTable]:
    cache = tables[0].cache
    gone = _added(cache, base)
    by_hand = any(cache.fields[k].group.discrete for k in gone)  # type: ignore[union-attr]
    fields = []
    for k, f in enumerate(cache.fields):
        if k not in gone:
            fields.append(dataclasses.replace(f, group=None, grouped=False) if k == base else f)
    cache = dataclasses.replace(cache, fields=tuple(fields))
    out = []
    for table in tables:
        pages = [p.field for p in table.page_fields]
        on = {*table.row_fields, *table.column_fields, *pages}
        if not gone:  # numbers: their items again
            table = dataclasses.replace(table, fields=tuple(
                _without_items(f) if k == base else f for k, f in enumerate(table.fields)
            ))  # fmt: skip
        elif not by_hand and base not in on:  # the dates where the first of their fields is
            rows, columns = (
                _in_place(fields_on, gone, base)
                for fields_on in (table.row_fields, table.column_fields)
            )
            table = dataclasses.replace(table, row_fields=rows, column_fields=columns)
        out.append(_moved(table, cache, gone))
    return out


def _in_place(fields: Sequence[int], gone: Sequence[int], base: int) -> tuple[int, ...]:
    out: list[int] = []
    for k in fields:
        if k not in gone:
            out.append(k)
        elif base not in out:
            out.append(base)
    return tuple(out)


def _grouped(
    tables: Sequence[xlio.PivotTable], named: int, base: int, group: PivotGroup
) -> list[xlio.PivotTable]:
    cache = tables[0].cache
    name = cache.fields[base].name
    header = [f.name for f in cache.fields]
    made = _pivots._group_fields(PivotField(name, group=group), header)
    count = len(header)
    fields = list(cache.fields)
    items: tuple[xlio.PivotItem, ...] = ()
    for field, g in made.items():
        if g.by == "discrete":
            own = [i for i in tables[named].fields[base].items if i.type == "data"]
            shared = [_pivots._engine(v) for v in cache.fields[base].items]
            found, listed = _pivots._by_hand(
                field, g, shared,
                [pivot.Item(_pivots._engine(i.value), i.missing, i.index or 0) for i in own],
            )  # fmt: skip
            values = tuple(_pivots._cache(v) for v in found.items)
            fields.append(xlio.CacheField(field, (), database_field=False, grouped=True, group=(
                xlio.FieldGroup(base=base, discrete=tuple(found.discrete), items=values)
            )))  # fmt: skip
            # a group is hidden where its items are (pivot_grouped_slicers, group_by_hand: one
            # left alone)
            shown = {found.discrete[i.index or 0] for i in own if not i.hidden}
            items = tuple(
                xlio.PivotItem("data", i.shared, _pivots._cache(i.value), caption=i.caption,
                               hidden=i.shared not in shown)
                for i in listed
            )  # fmt: skip
            continue
        by: Any = g.by
        bounds = xlio.GroupRange(
            by, group.start, group.end, 1.0 if group.step is None else float(group.step),
            auto_start=group.start is None, auto_end=group.end is None,
        )  # fmt: skip
        found_group = xlio.FieldGroup(base=base, range=bounds)
        if field == name:  # numbers, in place
            fields[base] = dataclasses.replace(fields[base], group=found_group, grouped=True)
        else:
            fields.append(xlio.CacheField(
                field, (), database_field=False, grouped=True, group=found_group
            ))  # fmt: skip
    added = list(range(count, len(fields)))
    if added:
        fields[base] = dataclasses.replace(
            fields[base], group=xlio.FieldGroup(parent=added[-1]), grouped=True
        )
    cache = dataclasses.replace(cache, fields=tuple(fields))
    by_hand = group.by == "discrete"
    out = []
    for n, table in enumerate(tables):
        own_fields = list(table.fields)
        if not added:
            own_fields[base] = _without_items(own_fields[base])
        own_fields += [
            xlio.PivotField(
                fields[k].name, compact=True, outline=True, show_all=False,
                items=items if by_hand and n == named else (),
            )
            for k in added
        ]  # fmt: skip

        def axis(on: Sequence[int], here: bool = n == named) -> tuple[int, ...]:
            if base not in on or (by_hand and not here):
                return tuple(on)
            place = list(on).index(base)
            after = [] if here and not by_hand else [base]  # the dates go from the table named
            return (*on[:place], *reversed(added), *after, *on[place + 1 :])

        out.append(dataclasses.replace(
            table, cache=cache, fields=tuple(own_fields),
            row_fields=axis(table.row_fields) if added else table.row_fields,
            column_fields=axis(table.column_fields) if added else table.column_fields,
        ))  # fmt: skip
    return out


def slicers_after(
    slicers: Sequence[xlio.SlicerCache], before: xlio.PivotTable, after: xlio.PivotTable, field: str
) -> tuple[list[xlio.SlicerCache], list[xlio.SlicerCache], list[xlio.SlicerCache]]:
    """The slicers once ``field`` is grouped or ungrouped, those that go and those chosen anew.

    As Excel leaves them (xlio's capture ``pivot_grouped_slicers``, Windows): a slicer on a field of
    groups goes with the field, and one on numbers grouped in place shows every item again, where
    it filtered.
    """
    kept = {f.name for f in after.cache.fields}
    in_place = len(kept) == len(before.cache.fields)
    out, gone, renewed = [], [], []
    for c in slicers:
        if c.pivot_cache_id != before.cache.pivot_cache_id:
            out.append(c)
        elif c.source_name not in kept:
            gone.append(c)
        elif in_place and c.source_name == field:
            if not all(i.selected for i in c.items):
                renewed.append(c)
            out.append(dataclasses.replace(c, items=()))
        else:
            out.append(c)
    return out, gone, renewed


def regrouped(
    tables: Sequence[xlio.PivotTable], named: int, field: str, group: PivotGroup | None
) -> list[xlio.PivotTable]:
    """The tables of a cache with ``field`` grouped, or ungrouped (``None``), from one of them.

    Raises:
        ValueError: A field the cache has not, or a group or an item that makes no sense.
    """
    names = [f.name for f in tables[0].cache.fields]
    if field not in names or not tables[0].cache.fields[names.index(field)].database_field:
        raise ValueError(f"no field {field!r} to group: one of the source's")
    base = names.index(field)
    if group is None:
        return _ungrouped(tables, base)
    table = tables[named]
    if base not in (*table.row_fields, *table.column_fields) and group.by != "range":
        raise ValueError(f"{field!r} is grouped from a table with it on its rows or columns: pivot "
                         f"table {table.name!r} has it on neither")  # fmt: skip
    return _grouped(tables, named, base, group)
