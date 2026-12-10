"""An existing pivot table as changed settings make it (``Sheet.change_pivot_table`` and the like).

The settings a caller gives are compared with those the table's view reads (``_pivot_view``), and
what differs is changed in the table xlio reads, which xlio then writes as Excel changes one that
exists (xlio's capture ``pivot_changes``, both platforms). What nobody changed is never rewritten.
"""

from __future__ import annotations

import dataclasses
import re
from collections.abc import Mapping, Sequence
from typing import Any

import xlio

from xlcraft import _pivots
from xlcraft._errors import UnsupportedError
from xlcraft._pivot_spec import PivotField, PivotFilter, PivotSort, PivotValue, several
from xlcraft._pivot_view import PivotTableView

__all__ = ["changed", "field_settings", "value_settings"]

Records = Sequence[tuple[Any, ...]]


def _waits(table: xlio.PivotTable, what: str) -> UnsupportedError:
    return UnsupportedError(
        "pivot.change", f"pivot table {table.name!r}: {what} is not written yet: nothing was "
        "changed",
    )  # fmt: skip


def _automatic(value: PivotValue) -> bool:
    """Whether a value field has the name Excel gives it (``Sum of Amount``, ``... Amount2``)."""
    word = _pivots._WORDS.get(value.function, value.function)
    return (
        re.fullmatch(rf"{re.escape(f'{word} of {value.field}')}\d*", value.name or "") is not None
    )


def change_value(value: PivotValue, settings: Mapping[str, Any]) -> PivotValue:
    """A value field with some settings changed; its name and number format follow where automatic.

    As Excel changes them (xlio's capture ``pivot_changes``, ``function`` and ``of_total``):
    ``Sum of Amount`` by its maximum is ``Max of Amount``, and a value shown as a percentage
    takes ``0.00%``, which it loses shown as it is again.
    """
    new = dataclasses.replace(value, **settings)
    if "name" not in settings and _automatic(value) and (
        (new.function, new.field) != (value.function, value.field)
    ):  # fmt: skip
        new = dataclasses.replace(new, name=None)
    was, now = (v.show_as.startswith("percent") for v in (value, new))
    if "number_format" not in settings and was != now:
        usual = value.number_format in ("0.00%", 10) if was else value.number_format is None
        if usual:
            new = dataclasses.replace(new, number_format=None)
    if "show_as" in settings and new.show_as not in _pivots._BASED:
        left = {k: None for k in ("base_field", "base_item") if k not in settings}
        new = dataclasses.replace(new, **left)  # type: ignore[arg-type]
    return new


@dataclasses.dataclass(frozen=True, slots=True)
class _Values:
    """The value fields wanted: each with the place of the one it was (``None``: a new one)."""

    specs: list[PivotValue]
    was: list[int | None]

    @property
    def place(self) -> dict[int, int]:
        """Where each old value field is now."""
        return {k: n for n, k in enumerate(self.was) if k is not None}


def _values(view: PivotTableView, given: Sequence[Any] | None) -> _Values:
    """``values`` as given: a name keeps the table's field, anything else says a whole one.

    Raises:
        ValueError: A name the table has no value field of, or one named twice.
    """
    held = list(view.values)
    if given is None:
        return _Values(held, list(range(len(held))))
    if isinstance(given, str | PivotValue):
        raise TypeError("values takes a list of value fields")
    names = [v.name for v in held]
    specs: list[PivotValue] = []
    was: list[int | None] = []
    for v in given:
        if isinstance(v, str):
            if v not in names:
                raise ValueError(f"no value field {v!r}: one of {names}, or a new one as "
                                 "(field, function)")  # fmt: skip
            k: int | None = names.index(v)
            spec = held[names.index(v)]
        else:
            spec = v if isinstance(v, PivotValue) else PivotValue(v[0], v[1])
            free = [n for n in range(len(held)) if n not in was]
            k = next((n for n in free if held[n] == spec), None)
            if k is None and spec.name is not None:
                k = next((n for n in free if names[n] == spec.name), None)
        if k is not None and k in was:
            raise ValueError(f"the value field {names[k]!r} twice")
        specs.append(spec)
        was.append(k)
    return _Values(specs, was)


def _format_id(code: str | int | None, styles: Any) -> int | None:
    found = _pivots._format_id(code, styles)
    return found or None  # General is no format


def _data_fields(
    table: xlio.PivotTable, view: PivotTableView, values: _Values, names: Sequence[str],
    fields: Sequence[xlio.PivotField], styles: Any,
) -> tuple[xlio.DataField, ...]:  # fmt: skip
    """The table's data fields: the ones kept as stored, the others as their settings say."""
    out = []
    calculated = {k for k, f in enumerate(table.cache.fields) if f.formula is not None}
    unnamed = any(v.name is None for v in values.specs)
    for spec, k in zip(values.specs, values.was, strict=True):
        old = None if k is None else table.data_fields[k]
        if old is not None and not old.name:  # xlio would give it Excel's
            raise _waits(
                table, f"a change beside its value field over {spec.field!r} without a name"
            )
        if unnamed and spec.field in names and names.index(spec.field) in calculated:
            raise _waits(table, "a new value field without a name beside a calculated field (give "
                         "it one)")  # fmt: skip
        base_item = None
        if spec.base_item is not None and spec.base_item not in _pivots._PREVIOUS_NEXT:
            if spec.base_field is None or spec.base_field not in names:
                raise ValueError(f"no field {spec.base_field!r} to show a value relative to")
            items = _data(fields[names.index(spec.base_field)])
            base_item = _place(items, spec.base_field, spec.base_item)
        if old is not None and k is not None and view.values[k] == spec:
            out.append(old if base_item is None else dataclasses.replace(old, base_item=base_item))
            continue
        _pivots._check_value(spec)
        for n in (spec.field, spec.base_field):
            if n is not None and n not in names:
                raise ValueError(f"no field {n!r}: one of {list(names)}")
        at = names.index(spec.field)
        form = spec.number_format
        if form is None:  # what Excel gives: 0.00% for a percentage, else the column's
            form = _pivots._PERCENT if spec.show_as.startswith("percent") else (
                table.cache.fields[at].number_format
            )  # fmt: skip
        near = _pivots._PREVIOUS_NEXT.get(str(spec.base_item), 1048832)
        out.append(xlio.DataField(
            name=spec.name or "", field=at, function=_pivots._FUNCTION_FILE[spec.function],
            show_data_as=_pivots._SHOW_AS_FILE[spec.show_as],
            base_field=-1 if spec.base_field is None else names.index(spec.base_field),
            base_item=near if base_item is None else base_item,
            number_format=_format_id(form, styles),
        ))  # fmt: skip
    return tuple(out)


def _data(items: Sequence[xlio.PivotItem] | xlio.PivotField) -> list[xlio.PivotItem]:
    held = items.items if isinstance(items, xlio.PivotField) else items
    return [i for i in held if i.type == "data"]


def _place(items: Sequence[xlio.PivotItem], field: str, wanted: Any) -> int:
    """The place among a field's items of the one ``wanted`` names, by its value or its name."""
    return _pivots._find([_plain(i) for i in items], field, wanted)


def _plain(item: xlio.PivotItem) -> Any:
    from xlrecalc import pivot

    return pivot.Item(
        _pivots._engine(item.value), item.missing, item.index or 0, item.hidden,
        item.show_details, item.caption,
    )  # fmt: skip


def _items(
    spec: PivotField, held: xlio.PivotField, page: bool, shown: Mapping[int, str]
) -> tuple[xlio.PivotItem, ...]:
    """A field's items as its settings say: names, places, hidden and collapsed ones.

    An item renamed before and named no more keeps a name, its own (``shown``, by its place among
    the cache's), as typing that back leaves it (``pivot_changes``, ``rename_back``).
    """
    data = _data(held)
    alone = dataclasses.replace(spec, page_items=None if not page else spec.page_items)
    one = page and spec.page_items is not None and not isinstance(spec.page_items, list | tuple)
    made = _pivots._arranged(
        dataclasses.replace(alone, page_items=None) if one else alone,
        [dataclasses.replace(_plain(i), caption=None, hidden=False, show_details=True)
         for i in data],
    )  # fmt: skip
    by_index = {i.index or 0: i for i in data}
    again = {i.index or 0 for i in data if i.caption is not None}
    items = [
        dataclasses.replace(
            by_index[m.shared],
            caption=m.caption or (shown.get(m.shared) if m.shared in again else None),
            hidden=m.hidden,
            show_details=m.show_details,
        )
        for m in made
    ]
    # a field collapsed whole says so of its totals too (pivot_changes, collapse_field)
    closed = bool(items) and not any(i.show_details for i in items)
    was = bool(data) and not any(i.show_details for i in data)
    rest = [i for i in held.items if i.type != "data"]
    if closed != was:
        rest = [dataclasses.replace(i, show_details=not closed) for i in rest]
    return (*items, *rest)


def _sort(
    spec: PivotField, names: Sequence[str], fields: Sequence[xlio.PivotField],
    values: _Values, view: PivotTableView, across: Sequence[str],
) -> tuple[Any, xlio.PivotSortScope | None]:  # fmt: skip
    """A field's order as xlio says it, its value field and items found as they are now."""
    if spec.sort is None:
        return "manual", None
    if not isinstance(spec.sort, PivotSort):
        return spec.sort, None
    order = "descending" if spec.sort.descending else "ascending"
    said = [v.name for v in view.values]
    now = values.place.get(said.index(spec.sort.by)) if spec.sort.by in said else None
    if now is None:
        now = _pivots._value_index(spec.sort.by, values.specs)
    _pivots._sorted_at(spec, across)
    line = tuple(
        (names.index(n), _place(_data(fields[names.index(n)]), n, v))
        for n, v in (spec.sort.at or {}).items()
    )
    return order, xlio.PivotSortScope(now, line)


def _with_filters(
    table: xlio.PivotTable, records: Records, field: str, given: Sequence[PivotFilter],
    values: Sequence[str],
) -> xlio.PivotTable:  # fmt: skip
    """``table`` with the label, value and date filters of one field replaced.

    ``values``: the value fields' names, by which a value filter names the one it compares.

    Raises:
        ValueError: A field on neither the rows nor the columns.
        RefusedError: ``pivot.filter``: a filter Excel refuses.
    """
    fields = table.cache.fields
    names = [f.name for f in fields]
    on = [names[i] for i in (*table.row_fields, *table.column_fields) if i >= 0]
    of = {n: f.group for n, f in zip(names, fields, strict=True)}
    dates = [
        names[g.base] for n in on
        if (g := of[n]) is not None and g.range is not None and g.base is not None
    ]  # fmt: skip
    if field not in (*on, *dates):
        raise ValueError(f"pivot table {table.name!r} has no row or column field {field!r}: {on}")
    k = names.index(field)
    group = of[field]
    grouping = None
    if group is not None and (group.range is not None or group.discrete):
        by = "discrete" if group.range is None else group.range.group_by
        grouping = (names[k if group.base is None else group.base], by)
    homes = _pivots.filter_homes(field, given, grouping)
    stored = [n for n, f in enumerate(fields) if f.database_field]
    mine = []
    for home, own in homes.items():
        at = names.index(home)
        held = [r[stored.index(at)] for r in records] if at in stored else None
        _pivots.check_filters(home, own, held)
        mine += [_pivots.xlio_filter(f, at, values) for f in own]
    left = [
        f for f in table.filters
        if names[f.field] not in homes
        # the dates' own value filters stay beside the filters of a field of their groups
        or (names[f.field] != field and f.filter_type in _pivots._VALUE_TYPES)
    ]  # fmt: skip
    return dataclasses.replace(table, filters=(*left, *mine))


def _specs(
    table: xlio.PivotTable, view: PivotTableView, given: Mapping[str, Any]
) -> dict[str, list[PivotField]]:
    """The fields of each area as wanted: a name keeps the table's settings.

    Raises:
        ValueError: A field the cache has not, or one given twice.
        UnsupportedError: ``pivot.change``: a field moved, placed or taken off.
    """
    held = {f.name: f for f in (*view.rows, *view.columns, *view.pages)}
    known = {f.name for f in table.cache.fields if f.formula is None}
    out: dict[str, list[PivotField]] = {}
    seen: set[str] = set()
    for area in ("rows", "columns", "pages"):
        own = list(getattr(view, area))
        if area not in given:
            out[area] = own
            continue
        fields = given[area]
        if isinstance(fields, str | PivotField):
            raise TypeError(f"{area} takes a list of fields")
        specs = [
            f if isinstance(f, PivotField) else held.get(f, PivotField(str(f))) for f in fields
        ]
        for f in specs:
            if f.name not in known:
                raise ValueError(f"pivot table {table.name!r} has no field {f.name!r}")
            if f.name in seen:
                raise ValueError(f"the field {f.name!r} in two places")
            seen.add(f.name)
        if [f.name for f in specs] != [f.name for f in own]:
            raise _waits(table, "a field moved, placed or taken off the table")
        out[area] = specs
    return out


def changed(
    table: xlio.PivotTable, view: PivotTableView, records: Records, given: Mapping[str, Any],
    styles: Any, default_style: str, shown: Mapping[str, Mapping[int, str]], lost: list[str],
) -> xlio.PivotTable:  # fmt: skip
    """``table`` as the settings ``given``, in ``add_pivot_table``'s words, make it.

    ``default_style``: the workbook's default PivotTable style, which ``style=None`` is;
    ``shown``: the text each renamed item shows by its own value, by field and shared item.
    ``lost`` takes, in words, each setting the change takes with it that ``given`` does not name.

    Raises:
        ValueError: A setting that names something the table has not, or contradicts another.
        RefusedError: A filter or number format Excel refuses.
        UnsupportedError: ``pivot.change``: a change not written yet.
    """
    names = [f.name for f in table.cache.fields]
    areas = _specs(table, view, given)
    values = (
        _Values(list(given["values"]), list(given["value_places"])) if "value_places" in given
        else _values(view, given.get("values"))
    )  # fmt: skip
    form = given.get("form", view.form)
    top = given.get("subtotals_at", view.subtotals_at)
    if form not in ("compact", "outline", "tabular") or top not in ("top", "bottom"):
        raise ValueError(f"form={form!r}, subtotals_at={top!r}")
    old = {f.name: f for f in (*view.rows, *view.columns, *view.pages)}
    specs = {f.name: f for area in areas.values() for f in area}
    pages = {f.name for f in areas["pages"]}
    for n, f in specs.items():  # Report Layout and Subtotals set every field not given its own
        if f is old[n] and "form" in given:
            f = dataclasses.replace(f, form=None)
        if f is not old[n] or "subtotals_at" in given:
            specs[n] = (
                dataclasses.replace(f, subtotals_at=None)
                if f.subtotals_at == old[n].subtotals_at and "subtotals_at" in given else f
            )  # fmt: skip
    fields = list(table.fields)
    for n, f in specs.items():
        _check_field(table, f, old[n], n in pages)
        k = names.index(n)
        if _arranges(f, old[n]):
            fields[k] = dataclasses.replace(
                fields[k], items=_items(f, fields[k], n in pages, shown.get(n, {}))
            )
    if "form" in given:  # Report Layout marks every field of the cache, on the table or not
        fields = [
            dataclasses.replace(f, compact=form == "compact", outline=form != "tabular")
            for f in fields
        ]
    place = values.place
    across = {
        **{f.name: [x.name for x in areas["columns"]] for f in areas["rows"]},
        **{f.name: [x.name for x in areas["rows"]] for f in areas["columns"]},
    }
    for n, f in specs.items():
        k, was = names.index(n), old[n]
        fields[k] = _field(
            fields[k], f, was, f.form or form, (f.subtotals_at or top) == "top", styles, n in pages
        )
        if n in pages:
            continue
        by = fields[k].sort_by
        if f.sort == was.sort and by is not None and by.data_field not in place:
            # the value that ordered it left, its order with it
            fields[k] = dataclasses.replace(fields[k], sort_by=None, sort_type="manual")
            lost.append(f"the sort of {n!r} by {view.values[by.data_field].name!r}")
        elif f.sort != was.sort or by is not None:
            order, scope = _sort(f, names, fields, values, view, across[n])
            fields[k] = dataclasses.replace(fields[k], sort_by=scope, sort_type=order)
    data = _data_fields(table, view, values, names, fields, styles)
    wanted = dataclasses.replace(
        table, fields=tuple(fields), data_fields=data,
        page_fields=tuple(
            dataclasses.replace(p, item=_chosen(specs[names[p.field]], fields[p.field]))
            if specs[names[p.field]].page_items != old[names[p.field]].page_items
            or _arranges(specs[names[p.field]], old[names[p.field]]) else p
            for p in table.page_fields
        ),
        filters=tuple(
            f if f.data_field is None else dataclasses.replace(f, data_field=place[f.data_field])
            for f in table.filters if f.data_field is None or f.data_field in place
        ),
    )  # fmt: skip
    said = _value_names(values)
    replaced = {n for n, f in specs.items() if tuple(f.filters) != tuple(old[n].filters)}
    if "field_filters" in given:
        replaced.add(given["field_filters"][0])
    for found in table.filters:
        n = names[found.field]
        if found.data_field is not None and found.data_field not in place and n not in replaced:
            lost.append(f"the filter of {n!r} by {view.values[found.data_field].name!r}")
    for n, f in specs.items():
        if tuple(f.filters) != tuple(old[n].filters):
            wanted = _with_filters(wanted, records, n, list(f.filters), said)
    if "field_filters" in given:
        field, filters = given["field_filters"]
        wanted = _with_filters(wanted, records, field, filters, said)
    return _options(_values_placed(wanted, given), given, form, default_style)


def field_settings(view: PivotTableView, field: str, settings: Mapping[str, Any]) -> dict[str, Any]:
    """:func:`changed`'s settings for some of one field's.

    The dates' own field, grouped and off the table, takes filters alone (``field_filters``).

    Raises:
        ValueError: The table does not show the field.
    """
    for area in ("rows", "columns", "pages"):
        held = list(getattr(view, area))
        for k, f in enumerate(held):
            if f.name == field:
                given = dict(settings)
                filters = given.pop("filters", None)
                held[k] = dataclasses.replace(f, **given)
                out: dict[str, Any] = {area: held} if given else {}
                if filters is not None:
                    out["field_filters"] = (field, list(filters))
                return out
    placed = [f.name for f in (*view.rows, *view.columns, *view.pages)]
    if field in view.groups and set(settings) == {"filters"}:
        return {"field_filters": (field, list(settings["filters"]))}
    raise ValueError(f"pivot table {view.name!r} shows no field {field!r}: one of {placed}")


def value_settings(view: PivotTableView, value: str, settings: Mapping[str, Any]) -> dict[str, Any]:
    """:func:`changed`'s settings for some of one value field's.

    Raises:
        ValueError: The table has no such value field.
    """
    names = [v.name for v in view.values]
    if value not in names:
        raise ValueError(f"pivot table {view.name!r} has no value field {value!r}: one of {names}")
    k = names.index(value)
    held = list(view.values)
    held[k] = change_value(held[k], settings)
    return {"values": held, "value_places": list(range(len(held)))}


def _value_names(values: _Values) -> list[str]:
    """The names the value fields go by: each one's own, or Excel's."""
    return _pivots.value_names(values.specs)


def _arranges(spec: PivotField, old: PivotField) -> bool:
    """Whether a field's settings change its items."""
    return bool(spec.item_order) or any(
        _tuple(getattr(spec, a)) != _tuple(getattr(old, a))
        for a in ("hidden_items", "collapsed_items", "page_items", "item_captions")
    )


def _tuple(value: Any) -> Any:
    return dict(value) if isinstance(value, Mapping) else several(value)


def _check_field(table: xlio.PivotTable, spec: PivotField, old: PivotField, page: bool) -> None:
    """Refuse a field's settings that contradict each other or its place."""
    if spec.group != old.group:
        raise _waits(table, f"grouping or ungrouping {spec.name!r}")
    if spec.page_items is not None and not page:
        raise ValueError(f"report filter items on {spec.name!r}, not a report filter")
    if spec.filters and page:
        raise ValueError(f"filters on {spec.name!r}, a report filter")
    if spec.item_order and spec.sort is not None:
        raise ValueError(f"{spec.name!r} given both a sort and an order by hand")


def _chosen(spec: PivotField, field: xlio.PivotField) -> int | None:
    """The report filter's one item shown, by its place, or ``None``."""
    if spec.page_items is None or isinstance(spec.page_items, list | tuple):
        return None
    return _place(_data(field), spec.name, spec.page_items)


def _field(
    held: xlio.PivotField, spec: PivotField, old: PivotField, form: str, top: bool, styles: Any,
    page: bool,
) -> xlio.PivotField:  # fmt: skip
    """A field with the settings that differ, its items and sort apart."""
    change: dict[str, Any] = {}
    if spec.caption != old.caption:
        change["caption"] = spec.caption
    if spec.subtotals != old.subtotals:
        given = _pivots._subtotals(spec.subtotals)
        change["subtotals"] = (
            ("default",) if given is True else () if given is False
            else tuple(_pivots._SUBTOTAL_FILE[n] for n in given)
        )  # fmt: skip
    if not page:
        change |= {"compact": form == "compact", "outline": form != "tabular", "subtotal_top": top}
    for ours, theirs in (("repeat_labels", "repeat_labels"), ("blank_line", "blank_line"),
                         ("show_items_with_no_data", "show_all")):  # fmt: skip
        if getattr(spec, ours) != getattr(old, ours):
            change[theirs] = bool(getattr(spec, ours))
    if spec.number_format != old.number_format:
        change["number_format"] = _format_id(spec.number_format, styles)
    if page and isinstance(spec.page_items, list | tuple):
        change["multiple_items"] = True
    return dataclasses.replace(held, **change)


def _values_placed(table: xlio.PivotTable, given: Mapping[str, Any]) -> xlio.PivotTable:
    """``table`` with Σ Values where the settings put it: with two value fields or more alone.

    Come anew, where the table last had it (its part keeps the place), else last on the columns.
    """
    rows, columns = list(table.row_fields), list(table.column_fields)
    on_rows = -2 in rows or (-2 not in columns and table.data_on_rows)
    held = next((along.index(-2) for along in (rows, columns) if -2 in along), None)
    last = held is None or held == len(rows if on_rows else columns) - 1
    axis = given.get("values_axis", "rows" if on_rows else "columns")
    if axis not in ("rows", "columns"):
        raise ValueError(f"values_axis={axis!r}: 'rows' or 'columns'")
    position = given.get("values_position", None if last or "values_axis" in given else held)
    rows, columns = ([k for k in along if k != -2] for along in (rows, columns))
    if len(table.data_fields) > 1:
        along = rows if axis == "rows" else columns
        if position is not None and not 0 <= position <= len(along):
            raise ValueError(f"values_position={position!r} among {len(along)} fields")
        along.insert(len(along) if position is None else position, -2)
    return dataclasses.replace(table, row_fields=tuple(rows), column_fields=tuple(columns))


def _options(
    table: xlio.PivotTable, given: Mapping[str, Any], form: str, default_style: str
) -> xlio.PivotTable:
    """``table`` with the options of its own that are given."""
    change: dict[str, Any] = {}
    for ours, theirs in (
        ("grand_totals_for_rows", "column_grand_totals"),  # the file's names, crossed
        ("grand_totals_for_columns", "row_grand_totals"),
        ("empty_text", "empty_text"), ("show_empty", "show_empty"), ("error_text", "error_text"),
        ("merge_labels", "merge_labels"), ("allow_multiple_filters", "multiple_field_filters"),
    ):  # fmt: skip
        if ours in given:
            change[theirs] = given[ours]
    if "form" in given:
        change |= {"compact": form == "compact", "outline": form == "outline"}
    if "style" in given:
        name = default_style if given["style"] is None else given["style"] or None
        info = table.style or xlio.PivotStyleInfo(None, True, True, False, False, True)
        change["style"] = dataclasses.replace(info, name=name)
    return dataclasses.replace(table, **change)
