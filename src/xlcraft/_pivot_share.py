"""Which of a workbook's pivot caches a new pivot table can share, and still show what is asked.

Excel keeps one copy of the source data, a cache, for the tables made over one source, and what a
grouping makes of a field belongs to the copy: made through Insert > PivotTable, a second table
shows the first one's groups (capture ``pivot_share_cache``, both platforms). Here a new table
joins a cache only where every field it uses is there as the call asks.
"""

from __future__ import annotations

import datetime as dt
from collections.abc import Callable, Collection, Mapping, Sequence
from typing import Any

import xlio
from xlrecalc import pivot

from xlcraft import _pivots
from xlcraft._pivot_spec import CalculatedItem, PivotGroup
from xlcraft._pivot_view import _groups

__all__ = ["shared_cache"]


def _source(source: xlio.PivotSource) -> tuple[str, ...]:
    """What a cache is over, whatever the case."""
    if source.name:
        return (source.type, source.name.casefold())
    ref = (source.ref or "").replace("$", "").upper()
    return (source.type, (source.sheet or "").casefold(), ref)


def _bound(value: Any) -> Any:
    """A group's bound, a date and its time compared as one."""
    if isinstance(value, dt.date) and not isinstance(value, dt.datetime):
        return dt.datetime(value.year, value.month, value.day)
    return value


def _said(group: PivotGroup | None) -> Any:
    """What a grouping makes, however it is written."""
    if group is None:
        return None
    if group.by == "discrete":
        return ("discrete", tuple(
            (name, frozenset(pivot.identity(_pivots._engine(v)) for v in items))
            for name, items in (group.groups or {}).items()
        ))  # fmt: skip
    by = frozenset((group.by,) if isinstance(group.by, str) else group.by)
    step = None if by == {"days"} and group.step == 1 else group.step
    return (by, _bound(group.start), _bound(group.end), step)


def _formula(text: str) -> str:
    return text.strip().removeprefix("=").strip()


def _fits(
    table: xlio.PivotTable, used: Collection[str], groups: Mapping[str, PivotGroup],
    calculated_fields: Mapping[str, str], calculated_items: Sequence[CalculatedItem],
) -> bool:  # fmt: skip
    """Whether the fields ``used`` are in ``table``'s cache as the call asks for them."""
    fields = table.cache.fields
    names = [f.name for f in fields]
    held = {names[k]: group for k, group in _groups(table).items()}
    if any(_said(held.get(n)) != _said(groups.get(n)) for n in {*used, *groups}):
        return False
    formulas = {f.name.casefold(): _formula(f.formula) for f in fields if f.formula is not None}
    if any(
        formulas.get(n.casefold()) != _formula(text)  # one the cache has not is not added to it
        for n, text in calculated_fields.items()
    ):
        return False
    asked = [(i.field, i.name, _formula(i.formula)) for i in calculated_items]
    there = [(names[i.field], i.name, _formula(i.formula)) for i in table.calculated_items]
    return asked == [i for i in there if i[0] in used]


def shared_cache(
    tables: Sequence[xlio.PivotTable], source: xlio.PivotSource, header: Sequence[str],
    used: Collection[str], groups: Mapping[str, PivotGroup],
    calculated_fields: Mapping[str, str], calculated_items: Sequence[CalculatedItem],
    options: Mapping[str, Any], current: Callable[[xlio.PivotTable], bool],
) -> xlio.PivotTable | None:  # fmt: skip
    """A table of the workbook whose cache a new table over ``source`` can share, or ``None``.

    ``used``: the source's fields the new table uses, in any place; ``groups``: how it asks for
    some to be grouped, by the field grouped; ``calculated_items``: their formulas as the build
    computes them (``Region[East]+Region[West]``), which the file holds; ``options``: the cache's
    own settings the call gives, by the names of :class:`xlio.PivotCache`'s attributes. The first
    cache that has every used field as asked is it: the same source and headers, the same grouping
    (none asked: none there), the same calculated items, the calculated fields the call gives, each
    by its formula, no setting given that it has otherwise, and ``current``: the source's values as
    they are now.
    """
    wanted = _source(source)
    for table in tables:
        cache = table.cache
        if (
            cache.source is not None
            and _source(cache.source) == wanted
            and [f.name for f in cache.fields if f.database_field] == list(header)
            and all(getattr(cache, k) == v for k, v in options.items() if v is not None)
            and _fits(table, used, groups, calculated_fields, calculated_items)
            and current(table)
        ):
            return table
    return None
