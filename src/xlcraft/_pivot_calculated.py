"""Calculated fields and items of a pivot table edited (private module).

Both belong to the pivot cache, so an edit changes every pivot table on it (xlio's capture
``pivot_calc_edits``, Windows: Excel for Mac's AppleScript reaches neither dialog). Each table is
taken as the edit leaves it (:func:`_with_fields`, :func:`_with_items`), computed over the records
its cache holds, as Excel computes it without a refresh, and written by xlio in one call.
"""

from __future__ import annotations

import dataclasses
from collections.abc import Mapping, Sequence
from typing import TYPE_CHECKING, Any

import xlio
import xlrecalc
from xlrecalc import pivot

from xlcraft import _pivots
from xlcraft._errors import RefusedError, UnsupportedError
from xlcraft._pivot_state import PivotState, Table, key

if TYPE_CHECKING:
    from xlcraft._workbook import Workbook

__all__ = ["delete_field", "delete_item", "set_field", "set_item", "set_order"]

_VALUES = -2
_POINTED = 1_048_828  # base items from here on are no positions ("previous", "next", none)


def _refuse(table: xlio.PivotTable, sheet: str, what: str) -> UnsupportedError:
    return UnsupportedError(
        "pivot.calculated", f"pivot table {table.name!r} has {what}: nothing was changed",
        sheet=sheet,
    )  # fmt: skip


def _formula(formula: str) -> str:
    """A formula without its leading ``=``.

    Raises:
        ValueError: Nothing is left.
    """
    text = formula.strip().removeprefix("=").strip()
    if not text:
        raise ValueError("a calculated field or item needs a formula")
    return text


class _Edit:
    """The table an edit names, and every table on its cache."""

    def __init__(self, workbook: Workbook, sheet: str, table: str) -> None:
        self.workbook = workbook
        self.state: PivotState = workbook._pivot_state()
        self.named = self.state.table(sheet, table)
        self.sheet = sheet
        part = self.named.cache.part
        mine = key(sheet, self.named.name)
        others = [(n, t) for n, t in self.state.tables
                  if t.cache.part == part and key(n, t.name) != mine]  # fmt: skip
        self.tables: list[Table] = [(sheet, self.named), *others]
        for n, _ in self.tables:
            workbook[n]._guard("sheet")

    def plans(
        self, tables: Sequence[Table], slicers: Sequence[xlio.SlicerCache] | None = None
    ) -> list[Any]:
        """The tables' refreshes over their cache's records, what xlio refuses coded.

        Raises:
            UnsupportedError: ``pivot.formats``: formats of a table whose items or value fields the
                edit moves: they name both by place, and no capture holds what Excel makes of them.
        """
        records = self.state.records(self.named)
        try:
            made = self.state.plans(tables, records=records, slicers=slicers)
        except xlrecalc.FormulaError as exc:
            raise ValueError("a calculated item's formula that cannot be read") from exc
        for (_, before), (name, after), (_, plan) in zip(self.tables, tables, made, strict=True):
            if plan.formats and _moves(before, after):
                raise UnsupportedError(
                    "pivot.formats", f"pivot table {plan.name!r} has formats of its own, whose "
                    "items or values the edit moves: nothing was changed", sheet=name,
                )  # fmt: skip
        return [(s, dataclasses.replace(p, beyond=p.beyond or "pivot.calculated")) for s, p in made]

    def write(self, plans: list[Any], write: Any) -> str:
        refs = self.workbook._written(plans, write)
        return refs[self.workbook[self.sheet].name, self.named.name]


def _moves(before: xlio.PivotTable, after: xlio.PivotTable) -> bool:
    """Whether an item or a value field of ``before`` has another place in ``after``, or none."""
    for old, new in zip(before.fields, after.fields, strict=False):
        places = [i.value for i in new.items if i.type == "data"]
        held = [i.value for i in old.items if i.type == "data"]
        if places[: len(held)] != held or (len(places) > len(held) and old.sort_type != "manual"):
            return True
    kept = [d.name for d in after.data_fields]
    return kept[: len(before.data_fields)] != [d.name for d in before.data_fields]


# Items --------------------------------------------------------------------------------------------


def _with_items(
    sheet: str, table: xlio.PivotTable, items: Sequence[xlio.CalculatedItem]
) -> xlio.PivotTable:
    """``table`` with ``items`` as its cache's calculated items.

    An item gone leaves its field's items and shared items, the later ones renumbered; a new one
    comes last in both, or where a sorted field puts it (``compute``'s to say).
    """
    old, new = list(table.calculated_items), list(items)
    cache_fields, fields = list(table.cache.fields), list(table.fields)
    for k in sorted({c.field for c in (*old, *new)}):
        before = [c.name for c in old if c.field == k]
        after = [c.name for c in new if c.field == k]
        if set(before) == set(after):
            continue
        shared = [v for v in cache_fields[k].items if v not in before] + after
        at = {pivot.identity(v): n for n, v in enumerate(shared) if isinstance(v, str)}
        moved = {n: n for n in range(len(cache_fields[k].items))}
        for n, v in enumerate(cache_fields[k].items):
            if v in before:
                moved[n] = at.get(pivot.identity(str(v)), -1)
        gone = {n for n, to in moved.items() if to < 0}
        shown = [i for i in fields[k].items if i.type == "data"]
        kept = [
            dataclasses.replace(i, index=moved.get(i.index, i.index)) if i.index is not None else i
            for i in shown if i.index not in gone
        ]  # fmt: skip
        added = [n for n in after if n not in before]
        if shown:
            kept += [xlio.PivotItem("data", at[pivot.identity(n)], n, calculated=True)
                     for n in added]  # fmt: skip
        if (gone or fields[k].sort_type != "manual") and _pointed(table, k):
            raise _refuse(table, sheet, f"a sort or a value that names an item of "
                          f"{cache_fields[k].name!r} by its place")  # fmt: skip
        rest = [i for i in fields[k].items if i.type != "data"]
        fields[k] = dataclasses.replace(fields[k], items=(*kept, *rest))
        cache_fields[k] = dataclasses.replace(cache_fields[k], items=tuple(shared))
    return dataclasses.replace(
        table, fields=tuple(fields), calculated_items=tuple(new),
        cache=dataclasses.replace(table.cache, fields=tuple(cache_fields)),
    )  # fmt: skip


def _pointed(table: xlio.PivotTable, k: int) -> bool:
    """Whether a sort by value or a base item names an item of field ``k`` by its place."""
    return any(
        at == k for f in table.fields if f.sort_by is not None for at, _ in f.sort_by.line
    ) or any(
        d.base_field == k and 0 <= d.base_item < _POINTED
        and d.show_data_as in ("percent", "difference", "percentDiff")
        for d in table.data_fields
    )  # fmt: skip


def _slicers(edit: _Edit, tables: Sequence[Table]) -> list[xlio.SlicerCache]:
    """The slicers as the tables' shared items are now numbered: an item gone leaves them too."""
    before, after = edit.named.cache, tables[0][1].cache
    out = []
    for c in edit.state.slicers:
        k = next((n for n, f in enumerate(before.fields) if f.name == c.source_name), None)
        if k is None or c.pivot_cache_id != before.pivot_cache_id:
            out.append(c)
            continue
        old = before.fields[k].items
        at = {pivot.identity(_plain(v)): n for n, v in enumerate(after.fields[k].items)}
        found = [(i, at.get(pivot.identity(_plain(old[i.index])))) for i in c.items]
        items = tuple(dataclasses.replace(i, index=n) for i, n in found if n is not None)
        out.append(dataclasses.replace(c, items=items))
    return out


def _plain(value: Any) -> Any:
    return _pivots._engine(value)


def _items_written(edit: _Edit, items: Sequence[xlio.CalculatedItem]) -> str:
    tables = [(n, _with_items(n, t, items)) for n, t in edit.tables]
    plans = edit.plans(tables, _slicers(edit, tables))
    return edit.write(plans, edit.workbook._pkg.book.set_calculated_items)


def _field_index(edit: _Edit, field: str) -> int:
    names = [f.name for f in edit.named.cache.fields]
    if field not in names:
        raise ValueError(f"pivot table {edit.named.name!r} has no field {field!r}: one of {names}")
    return names.index(field)


def _item_index(edit: _Edit, k: int, name: str) -> int | None:
    return next(
        (n for n, c in enumerate(edit.named.calculated_items)
         if c.field == k and c.name.casefold() == name.casefold()), None,
    )  # fmt: skip


def set_item(
    workbook: Workbook, sheet: str, table: str, field: str, name: str, formula: str
) -> str:
    """A calculated item added last, or its formula changed in its place."""
    edit = _Edit(workbook, sheet, table)
    k = _field_index(edit, field)
    text = _formula(formula)
    items = list(edit.named.calculated_items)
    at = _item_index(edit, k, name)
    if at is not None:
        items[at] = dataclasses.replace(items[at], formula=text)
        return _items_written(edit, items)
    if not name.strip():
        raise ValueError("a calculated item needs a name")
    used = edit.named.cache.fields[k]
    if used.formula is not None:
        raise ValueError(f"a calculated item of {field!r}, a calculated field")
    held = {v.casefold() for v in used.items if isinstance(v, str)}
    captions = {i.caption.casefold() for i in edit.named.fields[k].items if i.caption is not None}
    if name.casefold() in held | captions:
        raise ValueError(f"{field!r} has an item {name!r} already")
    return _items_written(edit, [*items, xlio.CalculatedItem(k, name, text)])


def delete_item(workbook: Workbook, sheet: str, table: str, field: str, name: str) -> str:
    """A calculated item gone from the cache."""
    edit = _Edit(workbook, sheet, table)
    at = _item_index(edit, _field_index(edit, field), name)
    if at is None:
        raise ValueError(f"{field!r} has no calculated item {name!r}")
    items = list(edit.named.calculated_items)
    del items[at]
    return _items_written(edit, items)


def set_order(workbook: Workbook, sheet: str, table: str, order: Sequence[tuple[str, str]]) -> str:
    """The calculated items in the solve order ``order`` gives, every one named once."""
    edit = _Edit(workbook, sheet, table)
    at = [_item_index(edit, _field_index(edit, field), name) for field, name in order]
    for (field, name), n in zip(order, at, strict=True):
        if n is None:
            raise ValueError(f"{field!r} has no calculated item {name!r}")
    items = edit.named.calculated_items
    if len(set(at)) != len(at) or len(at) != len(items):
        names = [f.name for f in edit.named.cache.fields]
        raise ValueError("the solve order names every calculated item once: "
                         f"{[(names[c.field], c.name) for c in items]}")  # fmt: skip
    return _items_written(edit, [items[n] for n in at if n is not None])


# Fields -------------------------------------------------------------------------------------------


def _with_fields(
    sheet: str, table: xlio.PivotTable, formulas: Mapping[str, str], value: str | None
) -> xlio.PivotTable:
    """``table`` with ``formulas`` as its cache's calculated fields, by name.

    A field gone takes its value fields with it; the new ones come last, ``value`` among the value
    fields too. Σ Values comes last on the columns where the values come to be two, and goes where
    one is left.
    """
    wanted = {n.casefold(): (n, f) for n, f in formulas.items()}
    cache_fields: list[xlio.CacheField] = []
    fields: list[xlio.PivotField] = []
    at: dict[int, int] = {}
    for k, (c, f) in enumerate(zip(table.cache.fields, table.fields, strict=True)):
        if c.formula is not None:
            given = wanted.pop(c.name.casefold(), None)
            if given is None:
                continue
            c = dataclasses.replace(c, formula=given[1])
        elif len(cache_fields) < k and c.group is not None:
            raise _refuse(table, sheet, "fields that grouping adds after the calculated field")
        at[k] = len(cache_fields)
        cache_fields.append(c)
        fields.append(f)
    for name, formula in wanted.values():
        cache_fields.append(xlio.CacheField(name, (), formula=formula, database_field=False))
        fields.append(xlio.PivotField(name, compact=True, outline=True, show_all=False,
                                      subtotals=(), data_field=name == value))  # fmt: skip
    left = [d for d in table.data_fields if d.field in at]
    if len(left) < len(table.data_fields) and (
        any(f.data_field is not None for f in table.filters)
        or any(f.sort_by is not None for f in table.fields)
    ):
        raise _refuse(table, sheet, "filters or sorts by value beside a value field that goes")
    if table.data_fields and not left and value is None:
        raise _refuse(table, sheet, "no value field but the calculated field's")
    data = [
        dataclasses.replace(d, field=at[d.field], base_field=at.get(d.base_field, d.base_field))
        for d in left
    ]
    if value is not None:
        index = next(n for n, c in enumerate(cache_fields) if c.name == value)
        data.append(xlio.DataField("", index, "sum"))

    def axis(along: Sequence[int]) -> tuple[int, ...]:
        kept = [k if k < 0 else at[k] for k in along]
        return tuple(k for k in kept if k != _VALUES or len(data) > 1)

    rows, columns = axis(table.row_fields), axis(table.column_fields)
    if len(data) > 1 and _VALUES not in (*rows, *columns):
        columns = (*columns, _VALUES)
    return dataclasses.replace(
        table, fields=tuple(fields), data_fields=tuple(data), row_fields=rows,
        column_fields=columns,
        page_fields=tuple(dataclasses.replace(p, field=at[p.field]) for p in table.page_fields),
        filters=tuple(dataclasses.replace(f, field=at[f.field]) for f in table.filters),
        calculated_items=tuple(
            dataclasses.replace(c, field=at[c.field]) for c in table.calculated_items
        ),
        cache=dataclasses.replace(table.cache, fields=tuple(cache_fields)),
    )  # fmt: skip


def _fields_written(edit: _Edit, formulas: Mapping[str, str], value: str | None = None) -> str:
    tables = [
        (n, _with_fields(n, t, formulas, None if k else value))
        for k, (n, t) in enumerate(edit.tables)
    ]
    fields = [f.name for f in edit.named.cache.fields if f.formula is None]
    try:
        _pivots.check_formulas(fields, formulas, platform=edit.workbook.platform)
    except RefusedError as exc:
        if len(formulas) >= len(_formulas(edit)):
            raise
        raise _refuse(
            edit.named, edit.sheet, "another calculated field whose formula names it, which Excel "
            "rewrites to #NAME?",
        ) from exc  # fmt: skip
    plans = edit.plans(tables)
    added = None
    if value is not None:
        here = edit.workbook[edit.sheet].name
        new = tables[0][1].data_fields[-1]
        added = {(here, edit.named.name): [new]}
    book = edit.workbook._pkg.book
    return edit.write(
        plans, lambda given: book.set_calculated_fields(formulas, given, added_values=added)
    )


def _formulas(edit: _Edit) -> dict[str, str]:
    return {f.name: f.formula for f in edit.named.cache.fields if f.formula is not None}


def set_field(
    workbook: Workbook, sheet: str, table: str, name: str, formula: str, add_to_values: bool
) -> str:
    """A calculated field added last, or its formula changed in its place."""
    edit = _Edit(workbook, sheet, table)
    text = _formula(formula)
    formulas = _formulas(edit)
    found = next((n for n in formulas if n.casefold() == name.casefold()), None)
    if found is not None:
        return _fields_written(edit, {**formulas, found: text})
    if not name.strip():
        raise ValueError("a calculated field needs a name")
    if name.casefold() in {f.name.casefold() for f in edit.named.cache.fields}:
        raise ValueError(f"pivot table {edit.named.name!r} has a field {name!r} already")
    return _fields_written(edit, {**formulas, name: text}, name if add_to_values else None)


def delete_field(workbook: Workbook, sheet: str, table: str, name: str) -> str:
    """A calculated field gone from the cache, with the value fields that summarize it."""
    edit = _Edit(workbook, sheet, table)
    formulas = _formulas(edit)
    found = next((n for n in formulas if n.casefold() == name.casefold()), None)
    if found is None:
        raise ValueError(f"pivot table {edit.named.name!r} has no calculated field {name!r}")
    del formulas[found]
    return _fields_written(edit, formulas)
