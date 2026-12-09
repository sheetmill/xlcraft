"""A pivot table refreshed from its source, as Excel's Refresh makes it (private module).

The chain: the table read from the edited workbook, refused outside the core subset by kind,
its source range read as the refresh reads it (each column under its cache field's name, a cell
its number format shows as a date as a ``datetime``), ``xlrecalc.pivot.compute`` over it, and
``xlio.edit.Sheet.refresh_pivot`` writing what the refresh gives.
"""

from __future__ import annotations

import datetime as dt
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from typing import Any

import xlformat
import xlio
import xlio.edit
import xlrecalc
from xlrecalc import pivot

from xlcraft._errors import UnsupportedError
from xlcraft._refs import address, area

__all__ = ["Refresh", "check", "plan"]


@dataclass(frozen=True, slots=True)
class Refresh:
    """A refresh planned: xlio's input, and the cells whose value rests on one case."""

    sheet: str
    name: str
    refresh: xlio.edit.PivotRefresh
    unverified: tuple[str, ...]
    autofit: bool = False  # "Autofit column widths on update" (useAutoFormatting)


def _refuse(code: str, sheet: str, table: str, what: str) -> UnsupportedError:
    return UnsupportedError(
        code, f"pivot table {table!r} has {what}, outside the refresh xlcraft makes", sheet=sheet
    )


def check(sheet: str, table: xlio.PivotTable, shared: int) -> None:
    """Refuse a pivot table outside the core subset, by kind (``pivot.*``)."""
    name = table.name
    source = table.cache.source
    if source is None or source.type != "worksheet" or source.ref is None or not source.sheet:
        raise _refuse("pivot.source", sheet, name, "a source that is not a range of the workbook")
    axis = [i for i in (*table.row_fields, *table.column_fields) if i >= 0]
    if any(not table.fields[i].compact and table.fields[i].outline for i in axis):
        # compact and tabular are checked end to end (xlio's captures pivot_refresh and
        # pivot_tabular, pivot_tabular_formats); outline not yet
        raise _refuse("pivot.layout", sheet, name, "an outline layout")
    if table.page_fields:
        raise _refuse("pivot.page_fields", sheet, name, "report filters")
    for d in table.data_fields:
        # sum, count, average, max and min, as xlrecalc.pivot computes them (xlio's capture
        # pivot_functions); Show Values As not
        if d.function not in ("sum", "count", "average", "max", "min") or (
            d.show_data_as != "normal"
        ):
            raise _refuse("pivot.function", sheet, name, f"a value by {d.function}")
    rows = [i for i in table.row_fields if i >= 0]
    columns = [i for i in table.column_fields if i >= 0]
    if (len(rows) > 1 or len(table.data_fields) > 1) and columns:
        raise _refuse("pivot.shape", sheet, name, "column fields with two row or value fields")
    if shared > 1:
        raise _refuse("pivot.shared_cache", sheet, name, "a cache shared with another pivot table")
    for f in table.cache.fields:
        if f.grouped or f.formula is not None:
            raise _refuse("pivot.grouped", sheet, name, f"a grouped or calculated field {f.name!r}")
    for pf in table.fields:
        if set(pf.subtotals) - {"default"}:
            raise _refuse("pivot.function", sheet, name, f"subtotals by function on {pf.name!r}")
        if pf.sort_type != "manual":
            raise _refuse("pivot.sorted", sheet, name, f"a sorted field {pf.name!r}")
        if any(i.hidden for i in pf.items):
            raise _refuse("pivot.hidden_items", sheet, name, f"items filtered out of {pf.name!r}")


def _value(value: Any, code: str, date1904: bool) -> Any:
    """A source cell's value as the cache holds it: a date (by its format) as a ``datetime``."""
    if isinstance(value, xlrecalc.ErrorValue):
        return value
    if isinstance(value, float) and xlformat.NumberFormat.parse(code).is_date:
        base = dt.datetime(1904, 1, 1) if date1904 else dt.datetime(1899, 12, 30)
        return base + dt.timedelta(days=value)
    return value


def _builtin_id(code: str, fmt_id: int, platform: object) -> int:
    """A source cell's number format id as a cache field names it.

    A custom format whose code is a built-in one's goes by that built-in id, as Excel writes it
    (xlio's capture ``pivot_tabular_formats``: ``d-mmm-yy`` as 15, ``0.00`` as 2).
    """
    if fmt_id < 164:
        return fmt_id
    for builtin in range(1, 50):
        if xlformat.builtin_format(builtin, platform=platform) == code:  # type: ignore[arg-type]
            return builtin
    return fmt_id


def _engine(value: Any) -> Any:
    """A cache value as ``compute`` takes it: an error as an ``xlrecalc.ErrorValue``."""
    if isinstance(value, xlio.ErrorCode):
        return xlrecalc.ErrorValue(str(value))
    return value


def _cache(value: Any) -> Any:
    """``compute``'s value as xlio takes it: an error as an ``xlio.ErrorCode``."""
    if isinstance(value, xlrecalc.ErrorValue):
        return xlio.ErrorCode(value.text)
    return value


def build(
    source_values: Sequence[Sequence[Any]],
    codes: Mapping[tuple[int, int], tuple[str, int]],
    *,
    rows: Sequence[str],
    columns: Sequence[str],
    values: Sequence[tuple[str, str]],
    date1904: bool,
    author: str,
    now: dt.datetime | None,
    platform: object,
) -> xlio.edit.PivotRefresh:
    """A new table's computation over its source's values (header row first), as Excel builds it.

    Its items in the build's order (``xlrecalc.pivot.compute(order="build")``: sorted on the
    platform), the fields named by the source's header texts.
    """
    names = [str(h) for h in source_values[0]]
    source: dict[str, list[Any]] = {n: [] for n in names}
    ids: dict[str, set[int]] = {n: set() for n in names}
    for r, row in enumerate(source_values[1:], start=1):
        for c, n in enumerate(names):
            code, fmt_id = codes.get((r, c), ("General", 0))
            source[n].append(_value(row[c], code, date1904))
            ids[n].add(_builtin_id(code, fmt_id, platform))
    result = pivot.compute(
        source, rows=list(rows), columns=list(columns), values=list(values),
        date1904=date1904, order="build", platform=platform,  # type: ignore[arg-type]
    )  # fmt: skip
    return xlio.edit.PivotRefresh(
        source={n: [_cache(v) for v in column] for n, column in source.items()},
        items={
            n: [
                xlio.PivotItem("data", it.shared, _cache(it.value), missing=it.missing)
                for it in its
            ]
            for n, its in result.items.items()
        },
        shared_items={n: [_cache(v) for v in vs] for n, vs in result.shared_items.items()},
        row_lines=[(line.members, line.kind) for line in result.row_lines],
        column_lines=[(line.members, line.kind) for line in result.column_lines],
        values={k: _cache(v) for k, v in result.values.items()},
        refreshed_by=author or None,
        number_formats={n: (next(iter(s)) if len(s) == 1 else 0) for n, s in ids.items()},
        refreshed=now,
    )


def plan(
    sheet: str,
    table: xlio.PivotTable,
    source_values: Sequence[Sequence[Any]],
    codes: Mapping[tuple[int, int], tuple[str, int]],
    *,
    date1904: bool,
    author: str,
    now: dt.datetime | None,
    custom_formats: Mapping[int, str] | None = None,
    platform: object = None,
) -> Refresh:
    """The refresh of ``table`` over its source's values now (header row first).

    ``codes`` gives each source cell its number format's code and id, by (row, column) offset
    from the source's top-left; ``custom_formats`` the workbook's number format codes by id.
    Each axis field's layout (compact or tabular), subtotals and their place are the table's
    (xlio's captures ``pivot_tabular`` and ``pivot_tabular_formats``).
    """
    names = [f.name for f in table.cache.fields]
    header = list(source_values[0]) if source_values else []
    if [str(h).casefold() for h in header] != [n.casefold() for n in names]:
        raise _refuse("pivot.source", sheet, table.name, "a source whose headers changed")
    source: dict[str, list[Any]] = {n: [] for n in names}
    ids: dict[str, set[int]] = {n: set() for n in names}
    for r, row in enumerate(source_values[1:], start=1):
        for c, n in enumerate(names):
            code, fmt_id = codes.get((r, c), ("General", 0))
            source[n].append(_value(row[c], code, date1904))
            ids[n].add(_builtin_id(code, fmt_id, platform))
    axis = [i for i in (*table.row_fields, *table.column_fields) if i >= 0]
    items = {
        names[i]: [
            pivot.Item(_engine(x.value), x.missing, x.index or 0)
            for x in table.fields[i].items
            if x.type == "data"
        ]
        for i in axis
    }
    result = pivot.compute(
        source,
        rows=[names[i] for i in table.row_fields if i >= 0],
        columns=[names[i] for i in table.column_fields if i >= 0],
        values=[(names[d.field], d.function) for d in table.data_fields],
        items=items,
        shared_items={names[i]: [_engine(v) for v in table.cache.fields[i].items] for i in axis},
        date1904=date1904,
        fields={names[i]: _field(table.fields[i]) for i in axis},
    )
    refresh = xlio.edit.PivotRefresh(
        source={n: [_cache(v) for v in column] for n, column in source.items()},
        items={
            n: [
                xlio.PivotItem("data", it.shared, _cache(it.value), missing=it.missing)
                for it in its
            ]
            for n, its in result.items.items()
        },
        shared_items={n: [_cache(v) for v in vs] for n, vs in result.shared_items.items()},
        row_lines=[(line.members, line.kind) for line in result.row_lines],
        column_lines=[(line.members, line.kind) for line in result.column_lines],
        values={k: _cache(v) for k, v in result.values.items()},
        refreshed_by=author or None,  # left out without an author (capture pivot_no_author)
        number_formats={n: (next(iter(s)) if len(s) == 1 else 0) for n, s in ids.items()},
        refreshed=now,
        item_texts={
            names[i]: _texts(
                table.fields[i],
                result.items.get(names[i], ()),
                custom_formats or {},
                date1904,
                platform,
            )
            for i in table.row_fields
            if i >= 0
        },
    )
    unverified = tuple(f"line {r + 1}, column {c + 1}" for r, c, _ in sorted(result.unverified))
    return Refresh(sheet, table.name, refresh, unverified)


def _field(pf: xlio.PivotField) -> pivot.Field:
    """An axis field's layout as ``compute`` takes it."""
    form: Any = "compact" if pf.compact else "outline" if pf.outline else "tabular"
    return pivot.Field(subtotals="default" in pf.subtotals, subtotal_top=pf.subtotal_top, form=form)


def _texts(
    pf: xlio.PivotField, items: Sequence[Any], custom: Mapping[int, str], date1904: bool,
    platform: object,
) -> list[str]:  # fmt: skip
    """A row field's items as the pivot shows them, through xlformat.

    Its number format, or ``m/d/yyyy`` for a date in a field without one (xlio's
    ``PivotRefresh.item_texts``; capture ``pivot_tabular_formats``).
    """
    out = []
    for it in items:
        value = it.value
        if isinstance(value, str | xlrecalc.ErrorValue):
            out.append(value if isinstance(value, str) else value.text)
            continue
        if pf.number_format is None:
            code = "m/d/yyyy" if isinstance(value, dt.datetime) else "General"
        else:
            code = (
                custom.get(pf.number_format)
                or xlformat.builtin_format(
                    pf.number_format,
                    platform=platform,  # type: ignore[arg-type]
                )
                or "General"
            )
        out.append(xlformat.format_value(
            value, code, date1904=date1904, platform=platform  # type: ignore[arg-type]
        ))  # fmt: skip
    return out


def source_box(table: xlio.PivotTable) -> tuple[str, str]:
    """The source's sheet and range (A1), as the cache names them."""
    src = table.cache.source
    assert src is not None
    assert src.sheet
    assert src.ref
    r1, c1, r2, c2 = area(src.ref)
    return src.sheet, address(r1, c1) + ":" + address(r2, c2)
