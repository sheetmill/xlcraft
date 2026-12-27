"""A pivot table refreshed from its source, as Excel's Refresh makes it (private module).

The chain: the table read from the edited workbook, refused outside the core subset by kind,
its source range read as the refresh reads it (each column under its cache field's name, a cell
its number format shows as a date as a ``datetime``), ``xlrecalc.pivot.compute`` over it, and
``xlio.edit.Sheet.refresh_pivot`` writing what the refresh gives.
"""

from __future__ import annotations

import dataclasses
import datetime as dt
import itertools
import re
from collections.abc import Collection, Iterable, Mapping, Sequence
from dataclasses import dataclass
from typing import Any, Literal

import xlformat
import xlio
import xlio.edit
import xlrecalc
from xlrecalc import pivot

from xlcraft import _reading
from xlcraft._errors import RefusedError, UnsupportedError
from xlcraft._layout import _platform_name
from xlcraft._pivot_spec import (
    CalculatedItem,
    Item,
    PivotField,
    PivotFilter,
    PivotGroup,
    PivotSort,
    PivotValue,
    several,
)
from xlcraft._refs import address, area, split_sheet
from xlcraft._viewer import EN_US, Viewer

__all__ = ["Refresh", "check", "plan"]


@dataclass(frozen=True, slots=True)
class Refresh:
    """A refresh planned: xlio's input, and the cells whose value rests on one case."""

    sheet: str
    name: str
    refresh: xlio.edit.PivotRefresh
    unverified: tuple[str, ...]
    ungrouped: tuple[str, ...] = ()  # fields whose grouping Excel removes
    gone: tuple[str, ...] = ()  # fields of the table the source no longer has
    unchosen: Mapping[str, Any] = dataclasses.field(default_factory=dict)
    """The item each report filter showed that the source no longer has, by its field."""
    autofit: bool = False  # "Autofit column widths on update" (useAutoFormatting)
    read: tuple[str, str] | None = None  # the source it read: a sheet and its range
    formats: bool = False  # formats or conditional formats of the table's own
    # what else of the table xlio may refuse by its details, and the code that says so
    beyond: str | None = None


def _refuse(code: str, sheet: str, table: str, what: str) -> UnsupportedError:
    return UnsupportedError(
        code, f"pivot table {table!r} has {what}, outside the refresh xlcraft makes", sheet=sheet
    )


_EXTERNAL = re.compile(rb"<(?:\w+:)?worksheetSource\b[^>]*\s[\w.-]+:id=")


def check(sheet: str, table: xlio.PivotTable, cache: bytes = b"") -> None:
    """Refuse a pivot table outside the refresh xlio writes, by kind (``pivot.*``).

    ``cache``: the cache definition's part, whose source names another workbook by a
    relationship (``r:id``), which xlio's reader does not give.
    """
    name = table.name
    source = table.cache.source
    if (
        source is None or source.type != "worksheet"
        or not ((source.ref is not None and source.sheet) or source.name)
        or _EXTERNAL.search(cache)
    ):  # fmt: skip
        raise _refuse("pivot.source", sheet, name, "a source that is not a range of the workbook")
    axis = [i for i in (*table.row_fields, *table.column_fields) if i >= 0]
    # report filters, one item or several chosen (xlio's captures pivot_pages, pivot_shapes)
    if table.page_fields and not table.data_fields:
        raise _refuse("pivot.page_fields", sheet, name, "report filters alone")
    if not table.data_fields and not axis and not _dialog(table):
        # an empty table only at the location Insert > PivotTable gives (capture pivot_shapes)
        raise _refuse("pivot.shape", sheet, name, "no values, outside the dialog's empty table")
    for d in table.data_fields:
        made = table.cache.fields[d.field]
        if not made.database_field and made.formula is None:
            raise _refuse("pivot.function", sheet, name, f"a value over the groups {made.name!r}")
        # Excel's eleven functions, as xlio writes them (captures pivot_functions,
        # pivot_options), shown as they are or as another value (capture pivot_options)
        if d.function not in pivot.FILE_DATA_FUNCTIONS or d.show_data_as not in pivot.FILE_SHOW_AS:
            raise _refuse("pivot.function", sheet, name, f"a value by {d.function}")
    # Σ Values anywhere among the row or column fields, once (xlio's captures pivot_combos,
    # pivot_layouts, pivot_options, pivot_values_first, pivot_values_rows,
    # pivot_values_form, pivot_more_layouts)
    if table.row_fields.count(-2) > 1 or table.column_fields.count(-2) > 1:
        raise _refuse("pivot.shape", sheet, name, "its values field twice")


def _dialog(table: xlio.PivotTable) -> bool:
    """Whether the table's location is the one Insert > PivotTable gives an empty table.

    18 rows of 3 columns, its first header and data rows 1 (xlio's writer keeps it).
    """
    at = table.location
    r1, c1, r2, c2 = area(at.ref)
    return (r2 - r1, c2 - c1, at.first_header_row, at.first_data_row,
            at.first_data_column) == (17, 2, 1, 1, 0)  # fmt: skip


def _value(value: Any, code: str, date1904: bool) -> Any:
    """A source cell's value as the cache holds it: a date (by its format) as a ``datetime``."""
    if isinstance(value, xlrecalc.ErrorValue):
        return value
    if isinstance(value, float) and xlformat.NumberFormat.parse(code).is_date:
        base = dt.datetime(1904, 1, 1) if date1904 else dt.datetime(1899, 12, 30)
        # to the millisecond: a serial's last digits are noise (15:30 is 46365.64583333334), and an
        # item a microsecond off its cache's would be another
        return base + dt.timedelta(milliseconds=round(value * 86_400_000))
    return value


def _builtin_id(code: str, fmt_id: int, viewer: Viewer) -> int:
    """A source cell's number format id as a cache field names it.

    A custom format whose code is a built-in one's goes by that built-in id, as Excel writes it
    (xlio's capture ``pivot_tabular_formats``: ``d-mmm-yy`` as 15, ``0.00`` as 2).
    """
    if fmt_id < 164:
        return fmt_id
    if (own := viewer.builtin_id(code)) is not None:
        return own
    for builtin in range(1, 50):
        if viewer.builtin_format(builtin) == code and (
            viewer.usual or not viewer.follows_short_date(builtin)
        ):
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


# the periods of the Grouping dialog, finest first, as Excel adds a field for each
_PERIODS = ("seconds", "minutes", "hours", "days", "months", "quarters", "years")


def _ungrouped(what: str) -> UnsupportedError:
    return UnsupportedError("pivot.grouped", f"{what}: nothing was changed")


@dataclass(frozen=True, slots=True)
class Group:
    """A field's grouping in a build: the field holding the groups, and what they are of."""

    base: str
    by: str  # one of ``compute``'s: a period, "range" or "discrete"
    spec: PivotGroup


def _group_fields(f: PivotField, header: Sequence[str]) -> dict[str, Group]:
    """The fields that hold ``f``'s groups, in the order Excel adds them to the cache.

    Capture ``pivot_group_build``: a field per period (``Months (Date)``), finest first; by
    hand a field named as a repeated header is (``Item2``); numbers grouped in place.
    """
    g = f.group
    assert g is not None
    by = several(g.by)
    if not by or len(set(by)) != len(by):
        raise ValueError(f"{f.name!r} grouped by {g.by!r}: a period named once each")
    if by == ("discrete",):
        if g.start is not None or g.end is not None or g.step is not None:
            raise ValueError(f"{f.name!r} grouped by hand takes groups, not bounds or a step")
        if not g.groups:
            raise ValueError(f"{f.name!r} grouped by hand needs its groups")
        added = [xlio.cache_field_names([*header, f.name])[-1]]
    else:
        unknown = [p for p in by if p not in _PERIODS and p != "range"]
        if unknown or (len(by) > 1 and "range" in by):
            raise ValueError(
                f"{f.name!r} grouped by {g.by!r}: 'range', 'discrete' or one or more of {_PERIODS}"
            )
        if g.groups is not None:
            raise ValueError(f"{f.name!r}: groups are for grouping by hand (by='discrete')")
        if by == ("range",):
            if g.step is None:
                raise ValueError(f"{f.name!r} grouped by range needs its step")
        elif g.step is not None and by != ("days",):
            raise ValueError(f"{f.name!r}: a step is for a range or for days alone")
        if g.step is not None and (g.step <= 0 or (by == ("days",) and g.step % 1)):
            raise ValueError(f"{f.name!r} grouped in steps of {g.step!r}")
        for bound in (g.start, g.end):
            if bound is not None and isinstance(bound, dt.datetime) == (by == ("range",)):
                raise ValueError(f"{f.name!r} grouped by {g.by!r} with the bound {bound!r}")
            if isinstance(bound, dt.datetime) and bound.tzinfo is not None:
                raise ValueError("a group's bound holds no time zone: give a naive datetime")
        if by == ("range",):
            return {f.name: Group(f.name, "range", g)}
        added = [f"{p.capitalize()} ({f.name})" for p in _PERIODS if p in by]
    if taken := {n.casefold() for n in header} & {n.casefold() for n in added}:
        raise _ungrouped(f"grouping {f.name!r} adds a field the source names too ({min(taken)!r})")
    kinds = [p for p in _PERIODS if p in by] or ["discrete"]
    return {n: Group(f.name, k, g) for n, k in zip(added, kinds, strict=True)}


def grouped_fields(
    specs: Mapping[str, Sequence[PivotField]], header: Sequence[str]
) -> tuple[dict[str, list[PivotField]], dict[str, Group]]:
    """The fields placed once the groups are made, and the groupings by field.

    As Excel's Group Selection leaves them (capture ``pivot_group_build``): the fields of a
    date's periods in its place, coarsest first, the date itself off the axis (its settings go to
    the finest); a field of groups made by hand just before its base. A field grouping adds goes
    where ``specs`` names it, if it does.
    """
    groups: dict[str, Group] = {}
    own: dict[str, dict[str, Group]] = {}
    for f in (f for given in specs.values() for f in given if f.group is not None):
        if f.name not in header:
            raise ValueError(f"the source's header has no field {f.name!r}")
        own[f.name] = _group_fields(f, header)
        groups |= own[f.name]
    named = {f.name for given in specs.values() for f in given}
    out: dict[str, list[PivotField]] = {}
    for where, given in specs.items():
        out[where] = []
        for f in given:
            plain = dataclasses.replace(f, group=None)
            added = [n for n in own.get(f.name, ()) if n != f.name and n not in named]
            by_hand = any(g.by == "discrete" for g in own.get(f.name, {}).values())
            if f.group is None or f.name in own[f.name] or by_hand:
                out[where] += [*(PivotField(n) for n in added), plain]
                continue
            if added:  # the date's periods, its own settings on the finest
                finest, *others = added
                out[where] += [PivotField(n) for n in reversed(others)]
                out[where].append(dataclasses.replace(plain, name=finest))
    for f in (f for given in out.values() for f in given if f.name in groups):
        if groups[f.name].by == "discrete":
            continue
        if f.number_format is not None:
            raise _ungrouped(f"a number format on {f.name!r}, grouped, is not captured")
    return out, groups


def _by_hand(
    name: str, g: Group, shared: Sequence[Any], items: Sequence[pivot.Item]
) -> tuple[pivot.Grouping, list[pivot.Item]]:
    """Items grouped by hand: the grouping ``compute`` takes, and the group field's items.

    Capture ``pivot_group_build``: the groups are the values left alone, in the cache's order,
    then ``Group1``, ``Group2``... in the order they are made; each group's item goes where its
    first item is in the base's order, one named otherwise with the name as its caption.
    """
    at = {pivot.identity(v): k for k, v in enumerate(shared)}
    of: dict[int, int] = {}  # a shared item -> its group's number
    given = list((g.spec.groups or {}).items())
    for number, (label, members) in enumerate(given):
        if isinstance(members, str) or len(members) < 2:  # capture pivot_group_build, t_one
            raise ValueError(
                f"group {label!r} of {g.base!r}: Excel makes no group of one item (a group takes a "
                "list of two or more)"
            )
        for v in members:
            k = at.get(pivot.identity(_engine(v)))
            if k is None:
                raise ValueError(f"{g.base!r} has no item {v!r} to group")
            if k in of:
                raise ValueError(f"{v!r} in two groups of {g.base!r}, or twice in one")
            of[k] = number
    alone = [k for k in range(len(shared)) if k not in of]
    values = [*(shared[k] for k in alone), *(f"Group{n + 1}" for n in range(len(given)))]
    place = {k: n for n, k in enumerate(alone)}
    discrete = [len(alone) + of[k] if k in of else place[k] for k in range(len(shared))]
    captions = {
        len(alone) + n: label for n, (label, _) in enumerate(given) if label != f"Group{n + 1}"
    }
    labels = [captions.get(k, v) for k, v in enumerate(values)]
    texts = [x.casefold() for x in labels if isinstance(x, str)]
    if any(not label for label, _ in given) or len(set(texts)) != len(texts):
        raise ValueError(f"the groups of {g.base!r} need names, each its own and no item's")
    order = list(dict.fromkeys(discrete[it.shared] for it in items))
    made = [pivot.Item(values[k], False, k, caption=captions.get(k)) for k in order]
    return pivot.Grouping(g.base, "discrete", discrete=discrete, items=values), made


def _range_grouping(g: Group) -> pivot.Grouping:
    by: Any = g.by
    start, end, step = (float(v) if isinstance(v, int) else v
                        for v in (g.spec.start, g.spec.end, g.spec.step))  # fmt: skip
    return pivot.Grouping(g.base, by, start, end, step)  # type: ignore[arg-type]


def _build_groups(
    groups: Mapping[str, Group], header: Sequence[str], result: pivot.PivotResult
) -> dict[str, xlio.FieldGroup]:
    """Each grouped field's groups as xlio writes them, in the order the cache holds them."""
    out = {}
    for name, g in groups.items():
        found = result.groups[name]
        items = tuple(_cache(v) for v in found.items)
        base = list(header).index(g.base)
        if g.by == "discrete":
            out[name] = xlio.FieldGroup(base=base, discrete=tuple(found.discrete), items=items)
            continue
        by: Any = g.by
        bounds = xlio.GroupRange(
            by, found.start, found.end, 1.0 if g.spec.step is None else float(g.spec.step),
            auto_start=g.spec.start is None, auto_end=g.spec.end is None,
        )  # fmt: skip
        out[name] = xlio.FieldGroup(base=base, range=bounds, items=items)
    return out


def _named(it: pivot.Item, keys: Collection[Any]) -> bool:
    """Whether ``keys`` (identities) name an item, by its value or the name it shows."""
    return pivot.identity(it.value) in keys or (
        it.caption is not None and pivot.identity(it.caption) in keys
    )


def _arranges(f: PivotField) -> bool:
    """Whether a field's settings name items of its own."""
    return bool(several(f.hidden_items) or several(f.collapsed_items)
                or f.item_captions or f.item_order)  # fmt: skip


def _arranged(f: PivotField, items: Sequence[pivot.Item]) -> list[pivot.Item]:
    """A field's items with what its settings say of each: its name, place and state.

    Raises:
        ValueError: A setting names an item the field has not, or names two alike.
    """

    def places(named: Sequence[Any]) -> list[int]:
        return [_find(renamed, f.name, v) for v in named]

    captions = {_find(items, f.name, v): text for v, text in f.item_captions.items()}
    renamed = [
        dataclasses.replace(it, caption=captions[k]) if k in captions else it
        for k, it in enumerate(items)
    ]
    labels = [pivot.identity(it.value if it.caption is None else it.caption) for it in renamed]
    for k, text in captions.items():
        if not text or labels.count(labels[k]) > 1:
            raise ValueError(f"an item of {f.name!r} renamed {text!r}: a name no other item has")
    hidden, collapsed = places(several(f.hidden_items)), places(several(f.collapsed_items))
    shown = None if f.page_items is None else places(several(f.page_items))
    out = [
        dataclasses.replace(
            it, hidden=k in hidden or (shown is not None and k not in shown),
            show_details=it.show_details and k not in collapsed,
        )
        for k, it in enumerate(renamed)
    ]  # fmt: skip
    first = places(f.item_order)
    if len(set(first)) != len(first):
        raise ValueError(f"an item named twice in the order of {f.name!r}")
    return [out[k] for k in (*first, *(k for k in range(len(out)) if k not in first))]


def check_formulas(fields: Sequence[str], formulas: Mapping[str, str], *, viewer: Viewer) -> None:
    """Refuse calculated fields whose formula names no field, or itself, or cannot be read.

    Each is computed over one record of ones: a name of no field gives ``#NAME?``.

    As Excel's Calculated Field dialog refuses them (capture ``pivot_solve_order``,
    ``field_unknown`` and ``field_itself``, Windows).

    Raises:
        ValueError: A formula that cannot be read.
        RefusedError: ``pivot.calculated``: the others.
        UnsupportedError: ``pivot.calculated``: a formula the engine does not compute.
    """
    for name, formula in formulas.items():
        try:
            made = pivot.compute(
                {f: [1.0] for f in fields}, rows=[], values=[(name, "sum")],
                calculated_fields=formulas, **viewer.options,
            )  # fmt: skip
        except xlrecalc.UnsupportedError as exc:  # a FormulaError too
            kind = RefusedError if "naming itself" in str(exc) else UnsupportedError
            raise kind("pivot.calculated", f"{exc}: nothing was changed") from exc
        except xlrecalc.FormulaError as exc:
            raise ValueError(f"the formula of {name!r} cannot be read: {formula!r}") from exc
        if xlrecalc.ErrorValue.NAME in made.values.values():
            raise RefusedError(
                "pivot.calculated", f"the formula of the calculated field {name!r}, {formula!r}, "
                "names no field, which Excel does not take: nothing was changed",
            )  # fmt: skip


def field_names(header: Sequence[Any]) -> list[str]:
    """The fields Excel makes of a source's header: a text repeated is numbered (``Units2``).

    Raises:
        ValueError: A column without a header, of which Excel makes no pivot table.
    """
    return list(xlio.cache_field_names(["" if h is None else str(h) for h in header]))


def _build_items(
    source: Mapping[str, Sequence[Any]], placed: Sequence[str], settings: Mapping[str, Any],
    groups: Mapping[str, Group], date1904: bool, viewer: Viewer, custom_lists: bool,
) -> tuple[dict[str, list[pivot.Item]], dict[str, Sequence[Any]]]:  # fmt: skip
    """The items and shared items of each field placed or grouped, in a build's order."""
    by_hand = {n for n, g in groups.items() if g.by == "discrete"}
    wanted = [n for n in dict.fromkeys((*placed, *(g.base for g in groups.values())))
              if n not in by_hand]  # fmt: skip
    items: dict[str, list[pivot.Item]] = {}
    shared: dict[str, Sequence[Any]] = {}
    for n in wanted:
        count = pivot.DataField(next(iter(source)), "count")
        field = settings.get(n)
        fields = {} if field is None else {n: dataclasses.replace(field, sort_by=None)}
        found = pivot.compute(
            source, rows=[n], columns=[], values=[count], fields=fields, order="build",
            date1904=date1904, **viewer.options,
            sort_using_custom_lists=custom_lists,
        )  # fmt: skip
        items[n] = list(found.items[n])
        shared[n] = found.shared_items[n]
    return items, shared


def build(
    source_values: Sequence[Sequence[Any]],
    codes: Mapping[tuple[int, int], tuple[str, int]],
    *,
    rows: Sequence[str],
    columns: Sequence[str],
    pages: Sequence[str] = (),
    values: Sequence[PivotValue],
    fields: Mapping[str, pivot.Field] | None = None,
    placed: Sequence[PivotField] = (),
    grand_totals_for_rows: bool = True,
    grand_totals_for_columns: bool = True,
    place: Mapping[str, Any] | None = None,
    calculated_fields: Mapping[str, str] | None = None,
    calculated_items: Sequence[CalculatedItem] = (),
    groups: Mapping[str, Group] | None = None,
    filters: Mapping[str, Sequence[PivotFilter]] | None = None,
    value_names: Sequence[str] = (),
    date1904: bool,
    author: str,
    now: dt.datetime | None,
    viewer: Viewer,
    quirks: xlrecalc.Quirks | None = None,
    sort_using_custom_lists: bool = True,
) -> xlio.edit.PivotRefresh:
    """A new table's computation over its source's values (header row first), as Excel builds it.

    Its items in the build's order (``xlrecalc.pivot.compute(order="build")``: sorted on the
    platform), the fields named by the source's header texts. ``placed``: the fields on the axes
    as the caller gave them, whose settings of single items (hidden, shown, collapsed, renamed, in
    an order by hand, sorted at) and the base items of ``values`` are found among the build's
    items, then computed again with them. ``groups``: each
    field holding groups (:func:`grouped_fields`), made over the build's items as Excel groups a
    table just built.
    """
    groups = dict(groups or {})
    names = field_names(source_values[0])
    source: dict[str, list[Any]] = {n: [] for n in names}
    ids: dict[str, set[int]] = {n: set() for n in names}
    texts: dict[str, str | None] = {}  # each column's number format, where it has one alone
    for r, row in enumerate(source_values[1:], start=1):
        for c, n in enumerate(names):
            code, fmt_id = codes.get((r, c), ("General", 0))
            source[n].append(_value(row[c], code, date1904))
            ids[n].add(_builtin_id(code, fmt_id, viewer))
            texts[n] = None if code == "General" else code
    by_hand = {n: g for n, g in groups.items() if g.by == "discrete"}
    settings = dict(fields or {})
    for n, g in groups.items():
        if n not in by_hand:
            settings[n] = dataclasses.replace(settings[n], grouping=_range_grouping(g))
    given: dict[str, Any] = {
        "rows": list(rows), "columns": list(columns), "values": [value_spec(v) for v in values],
        "date1904": date1904, **viewer.options, "fields": settings, "quirks": quirks,
        "grand_totals_for_rows": grand_totals_for_rows,
        "grand_totals_for_columns": grand_totals_for_columns, **(place or {}),
        "sort_using_custom_lists": sort_using_custom_lists,
    }  # fmt: skip
    if calculated_fields:
        given["calculated_fields"] = dict(calculated_fields)
    if calculated_items:  # each added in turn to the table built (xlrecalc's pivot_citem_build)
        given["calculated_items"] = [
            pivot.CalculatedItem(c.field, c.name, c.formula) for c in calculated_items
        ]
    if pages:
        given["pages"] = dict.fromkeys(pages)
    items: dict[str, list[pivot.Item]]
    shared: dict[str, Sequence[Any]]
    try:
        if by_hand or groups:
            items, shared = _build_items(source, (*rows, *columns, *pages), settings, groups,
                                         date1904, viewer, sort_using_custom_lists)  # fmt: skip
            for n, g in by_hand.items():
                grouping, items[n] = _by_hand(n, g, shared[g.base], items[g.base])
                settings[n] = dataclasses.replace(settings[n], grouping=grouping)
                shared[n] = grouping.items
            result = pivot.compute(source, items=items, shared_items=shared, order="refresh",
                                   **given)  # fmt: skip
        else:
            result = pivot.compute(source, order="build", **given)
            items, shared = {n: list(v) for n, v in result.items.items()}, {}
            shared.update(result.shared_items)
        shown = {f.name: f for f in placed if f.name in pages and f.page_items is not None}
        arranged = {f.name: f for f in placed if f.name in shown or _arranges(f)}
        across = {**dict.fromkeys(rows, columns), **dict.fromkeys(columns, rows)}
        lines = {f.name: at for f in placed if (at := _sorted_at(f, across.get(f.name, ())))}
        late = any(v.base_item is not None and v.base_item not in _PREVIOUS_NEXT for v in values)
        rules: dict[str, tuple[pivot.Filter, ...]] = {}
        for n, rule in (filters or {}).items():
            check_filters(n, rule, source.get(n))
            rules[n] = tuple(_rule(f, 0, value_names) for f in rule)
        if arranged or lines or late or rules:
            for n, rule_of in rules.items():  # a date grouped is on no axis, with no settings
                settings[n] = dataclasses.replace(settings.get(n, pivot.Field()), filters=rule_of)
            for n, f in arranged.items():
                items[n] = _arranged(f, items[n])
            for n, at in lines.items():
                where = {k: _find(items[k], k, v) for k, v in at.items()}
                settings[n] = dataclasses.replace(settings[n], sort_at=where)
            given["values"] = [value_spec(v, items) for v in values]
            one = {
                n: next(k for k, it in enumerate(items[n]) if not it.hidden)
                for n, f in shown.items()
                if len({pivot.identity(_engine(v)) for v in several(f.page_items)}) == 1
                and any(not it.hidden for it in items[n])
            }
            # computed again as a refresh of the build's items, in their order, some hidden
            if pages:
                given["pages"] = {n: one.get(n) for n in pages}
            result = pivot.compute(source, items=items, shared_items=shared, order="refresh",
                                   **given)  # fmt: skip
    except xlrecalc.UnsupportedError as exc:
        code = "pivot.grouped" if groups else "pivot.function"
        raise UnsupportedError(
            "pivot.calculated" if calculated_items else code, f"{exc}: nothing was changed"
        ) from exc
    except xlrecalc.FormulaError as exc:
        raise ValueError("a calculated item's formula that cannot be read") from exc
    return xlio.edit.PivotRefresh(
        source={n: [_cache(v) for v in column] for n, column in source.items()},
        items={
            n: [
                xlio.PivotItem(
                    "data",
                    it.shared,
                    _cache(it.value),
                    missing=it.missing,
                    hidden=it.hidden,
                    show_details=it.show_details,
                    caption=it.caption,
                )
                for it in its
            ]
            for n, its in result.items.items()
        },
        shared_items={
            n: [_cache(v) for v in vs] for n, vs in result.shared_items.items() if n in source
        },  # a grouping's are its groups
        groups=_build_groups(groups, names, result),
        row_lines=_file_lines(result.row_lines),
        column_lines=_file_lines(result.column_lines),
        values={k: _cache(v) for k, v in result.values.items()},
        refreshed_by=author or None,
        number_formats={n: (next(iter(s)) if len(s) == 1 else 0) for n, s in ids.items()},
        refreshed=now,
        item_texts={
            n: _texts(
                settings[n].number_format or (texts[n] if len(ids.get(n, ())) == 1 else None),
                result.items[n], date1904, viewer,
            )
            for n in (*rows, *columns) if n in result.items
        },
        calculated_items=[
            xlio.CalculatedItem(names.index(c.field), c.name, c.formula)
            for c in result.calculated_items
        ],
    )  # fmt: skip


_FUNCTION_FILE: dict[str, Any] = {ours: file for file, ours in pivot.FILE_DATA_FUNCTIONS.items()}
_SHOW_AS_FILE: dict[str, str] = {ours: file for file, ours in pivot.FILE_SHOW_AS.items()}
# the words Excel names a value field by (``Sum of Amount``), by xlrecalc's function names
_WORDS = {"sum": "Sum", "count": "Count", "average": "Average", "max": "Max", "min": "Min",
          "product": "Product", "count_numbers": "Count", "stdev": "StdDev", "stdevp": "StdDevp",
          "var": "Var", "varp": "Varp"}  # fmt: skip
_PREVIOUS_NEXT = {"(previous)": 1048828, "(next)": 1048829}
# the forms that name a base field
_BASED = {
    "percent_of", "difference_from", "percent_difference_from", "running_total_in",
    "percent_of_parent_total", "percent_running_total_in", "rank_smallest_to_largest",
    "rank_largest_to_smallest",
}  # fmt: skip
# a value shown as a percentage takes 0.00% where none is given, over its source column's own,
# in each of the nine forms that give one (capture pivot_show_as_formats)
_PERCENT = 10


def _check_value(v: PivotValue) -> None:
    if v.function not in _FUNCTION_FILE:
        raise ValueError(f"no function {v.function!r}: one of {sorted(_FUNCTION_FILE)}")
    if v.show_as not in _SHOW_AS_FILE:
        raise ValueError(f"no Show Values As {v.show_as!r}: one of {sorted(_SHOW_AS_FILE)}")
    if v.base_item is not None and v.base_field is None:
        raise ValueError(f"the base item {v.base_item!r} of no base field (base_field=)")


def _find(items: Sequence[Any], field: str, wanted: Any) -> int:
    """The place among ``field``'s items of the one ``wanted`` names, by value or by new name."""
    key = {pivot.identity(_engine(wanted))}
    at = next((k for k, it in enumerate(items) if _named(it, key)), None)
    if at is None:
        raise ValueError(f"the field {field!r} has no item {wanted!r}")
    return at


def value_spec(
    v: PivotValue, items: Mapping[str, Sequence[pivot.Item]] | None = None
) -> pivot.DataField:
    """A value field as ``compute`` takes it, a base item named found among ``items``.

    Without them, a value shown relative to one is given as it is, until they are known.
    """
    _check_value(v)
    function: Any = v.function
    shown: Any = v.show_as
    item: Any = None
    if v.base_item in _PREVIOUS_NEXT:
        item = str(v.base_item).strip("()")
    elif v.base_item is not None:
        if items is None:
            return pivot.DataField(v.field, function)
        assert v.base_field is not None
        if v.base_field not in items:
            raise UnsupportedError(
                "pivot.function", f"a value shown relative to an item of {v.base_field!r}, a field "
                "not in the table: nothing was changed",
            )  # fmt: skip
        item = _find(items[v.base_field], v.base_field, v.base_item)
    return pivot.DataField(v.field, function, shown, v.base_field, item)


def _sorted_at(f: PivotField, across: Sequence[str]) -> Mapping[str, Item] | None:
    """The items of the other axis's fields (``across``) ``f`` is sorted at, if any."""
    if not isinstance(f.sort, PivotSort) or f.sort.at is None:
        return None
    if not f.sort.at or list(f.sort.at) != list(across)[: len(f.sort.at)]:
        raise ValueError(
            f"{f.name!r} sorted at items of {list(f.sort.at)}: the other axis's fields are "
            f"{list(across)}, from the outermost"
        )
    return f.sort.at


def value_names(wanted: Sequence[PivotValue]) -> list[str]:
    """The value fields' names as a build gives them."""
    return [v.name or f"{_WORDS.get(v.function, v.function)} of {v.field}" for v in wanted]


def _value_index(by: str, wanted: Sequence[PivotValue]) -> int:
    """The value field a :class:`PivotSort` names, by its name or the name Excel gives it."""
    for k, v in enumerate(wanted):
        if by in (v.name, f"{_WORDS.get(v.function, v.function)} of {v.field}"):
            return k
    raise ValueError(f"no value field {by!r} to sort by")


def _subtotals(given: bool | str | Sequence[str]) -> Any:
    if isinstance(given, bool):
        return given
    names = several(given)
    for n in names:
        if n not in _SUBTOTAL_FILE:
            raise ValueError(f"no subtotal function {n!r}: one of {sorted(_SUBTOTAL_FILE)}")
    return names


def field_spec(
    f: PivotField, form: str, subtotals_at: str, wanted: Sequence[PivotValue], viewer: Viewer
) -> pivot.Field:
    """A placed field's settings as ``compute`` takes them."""
    sort: Any = "manual"
    sort_by = None
    if isinstance(f.sort, PivotSort):
        sort, sort_by = (
            ("descending" if f.sort.descending else "ascending"),
            _value_index(f.sort.by, wanted),
        )
    elif f.sort is not None:
        sort = f.sort
    return pivot.Field(
        subtotals=_subtotals(f.subtotals), subtotal_top=(f.subtotals_at or subtotals_at) == "top",
        form=f.form or form, sort=sort, sort_by=sort_by,  # type: ignore[arg-type]
        show_items_with_no_data=f.show_items_with_no_data,
        number_format=_code(f.number_format, {}, viewer),
    )  # fmt: skip


def _format_id(code: str | int | None, styles: Any) -> int | None:
    if code is None or isinstance(code, int):
        return code
    return int(styles.number_format_id(code))


def data_field(
    v: PivotValue, names: Sequence[str], refresh: xlio.edit.PivotRefresh, styles: Any
) -> xlio.DataField:
    """A value field as xlio's builder takes it (an unnamed one takes Excel's name)."""
    _check_value(v)
    return xlio.DataField(
        name=v.name or "", field=list(names).index(v.field), function=_FUNCTION_FILE[v.function],
        show_data_as=_SHOW_AS_FILE[v.show_as],
        base_field=list(names).index(v.base_field) if v.base_field is not None else -1,
        base_item=1048832 if v.base_item is None
        else _PREVIOUS_NEXT[str(v.base_item)] if v.base_item in _PREVIOUS_NEXT
        else _find(refresh.items[str(v.base_field)], str(v.base_field), v.base_item),
        number_format=_format_id(v.number_format, styles)
        if v.number_format is not None or not v.show_as.startswith("percent") else _PERCENT,
    )  # fmt: skip


def xlio_field(
    f: PivotField, form: str, subtotals_at: str, wanted: Sequence[PivotValue], styles: Any,
    names: Sequence[str], refresh: xlio.edit.PivotRefresh,
) -> xlio.PivotField:  # fmt: skip
    """A placed field's settings as xlio's builder takes them (``None``: derive it).

    ``names``: the cache's fields; ``refresh``: the computation, whose items a sort names.
    """
    chosen = f.form
    subtotals = _subtotals(f.subtotals)
    files: tuple[Any, ...] = (
        ("default",) if subtotals is True else () if subtotals is False
        else tuple(_SUBTOTAL_FILE[n] for n in subtotals)
    )  # fmt: skip
    sort_type: Any = "manual"
    scope = None
    if isinstance(f.sort, PivotSort):
        sort_type = "descending" if f.sort.descending else "ascending"
        line = tuple(
            (list(names).index(n), _find(refresh.items[n], n, v))
            for n, v in (f.sort.at or {}).items()
        )
        scope = xlio.PivotSortScope(_value_index(f.sort.by, wanted), line)
    elif f.sort is not None:
        sort_type = f.sort
    return xlio.PivotField(
        name=f.name, caption=f.caption, subtotals=files,
        compact=None if chosen is None else chosen == "compact",
        outline=None if chosen is None else chosen != "tabular",
        subtotal_top=(f.subtotals_at or subtotals_at) == "top",
        show_all=True if f.show_items_with_no_data else None,
        number_format=_format_id(f.number_format, styles), sort_type=sort_type,
        repeat_labels=f.repeat_labels, blank_line=f.blank_line, sort_by=scope,
        include_new_items=f.include_new_items, page_break=f.page_break,
        multiple_items=True if isinstance(f.page_items, list | tuple) else None,
    )  # fmt: skip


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
    viewer: Viewer = EN_US,
    slicers: Sequence[xlio.SlicerCache] = (),
    timelines: Sequence[xlio.TimelineCache] = (),
    records: Sequence[tuple[Any, ...]] | None = None,
    quirks: xlrecalc.Quirks | None = None,
    items_held: Collection[str] = (),
    unlisted: Collection[str] = (),
) -> Refresh:
    """The refresh of ``table`` over its source's values now (header row first).

    With ``records``, its cache's, over those instead, as an edit of the table recomputes it
    (capture ``pivot_set_filters``, ``stale``); the source's values are not read then.

    ``items_held``: the fields whose items gone from the source stay where the cache retains none
    (:func:`items_named`), by any table on the cache. ``unlisted``: the fields on the table for
    which the file lists no items, as a program leaves a table it does not compute: their values
    come as the source first shows them (xlrecalc's capture ``pivot_unlisted``), and those of a
    field a change puts there, or ungroups, sorted.

    ``codes`` gives each source cell its number format's code and id, by (row, column) offset
    from the source's top-left; ``custom_formats`` the workbook's number format codes by id;
    ``slicers`` and ``timelines`` the caches that
    filter the table, whose choices count, not the table's copies of them (xlio's captures
    ``pivot_slicers`` and ``pivot_slicer_states``).
    Each axis field's layout (compact or tabular), subtotals and their place are the table's
    (xlio's captures ``pivot_tabular`` and ``pivot_tabular_formats``).
    """
    names = [f.name for f in table.cache.fields]
    stored = [f.name for f in table.cache.fields if f.database_field]  # a grouping's are not
    gone: tuple[str, ...] = ()
    header = list(source_values[0]) if source_values else []
    if records is not None:
        header = stored
    try:
        now_names = list(xlio.cache_field_names([str(h) for h in header]))
    except ValueError as exc:  # a column without a header: Excel makes no table of it
        raise _refuse(
            "pivot.source", sheet, table.name, "a source column without a header"
        ) from exc
    if now_names != stored:
        # Excel rebuilds the cache's fields (xlio's capture pivot_source_change): each matched
        # by name whatever the case, a field no column names leaving the table, a new column a
        # field on no axis; computed over the fields so rebuilt
        placed = _placed(table)
        table, slicers, timelines = _rebuilt(sheet, table, now_names, slicers, timelines)
        names = [f.name for f in table.cache.fields]
        left = {n.casefold() for n in _placed(table)}
        gone = tuple(n for n in placed if n.casefold() not in left)
        stored = now_names
    source: dict[str, list[Any]] = {n: [] for n in stored}
    ids: dict[str, set[int]] = {n: set() for n in stored}
    if records is not None:
        source_values = ()
        source = {n: [_engine(r[k]) for r in records] for k, n in enumerate(stored)}
    for r, row in enumerate(source_values[1:], start=1):
        for c, n in enumerate(stored):
            code, fmt_id = codes.get((r, c), ("General", 0))
            source[n].append(_value(row[c], code, date1904))
            ids[n].add(_builtin_id(code, fmt_id, viewer))
    if records is None and table.cache.missing_items_limit == 0:
        table = _without_gone(table, source, items_held)
    unchosen = {} if records is not None else _unchosen(table, source)
    pages = [p.field for p in table.page_fields]
    axis = [i for i in (*table.row_fields, *table.column_fields, *pages) if i >= 0]
    chosen = _chosen(table, slicers, source, date1904, viewer)
    bases = _bases(table, axis, {*chosen, *(t.source_name for t in timelines)})
    items = _items(table, names, (*axis, *bases), chosen)
    sorted_now = {names[i] for i in axis} - set(unlisted)  # in the table without items yet
    items = {n: its for n, its in items.items() if its or n not in sorted_now}
    # a report filter's item its slicer chose, gone from the source: all shown, as the slicer
    # then shows (pivot_slicer_states, page_chosen_gone)
    table = dataclasses.replace(table, page_fields=tuple(
        dataclasses.replace(p, item=None) if chosen.get(names[p.field]) == set() else p
        for p in table.page_fields
    ))  # fmt: skip
    sorts = _sorts(table, names)
    timed = {t.source_name for t in timelines}
    if any(f.id is None and f.filter_type not in _VALUE_TYPES and names[f.field] in timed
           for f in table.filters):  # fmt: skip
        raise _refuse("pivot.filter", sheet, table.name, "a date filter beside the timeline of "
                      "its field")  # fmt: skip
    try:
        filters = _applied(table, names, axis, timelines, date1904)
    except ValueError as exc:
        raise _refuse("pivot.filter", sheet, table.name, str(exc)) from exc
    calculated = "pivot.calculated" if table.calculated_items else None
    beyond = calculated or ("pivot.slicer" if slicers or timelines else None)
    place: dict[str, Any] = {}  # where Σ Values is: None for last, as xlio's chain gives it
    for on, along in (("rows", table.row_fields), ("columns", table.column_fields)):
        if -2 in along:
            at = list(along).index(-2)
            place = {"values_axis": on, "values_position": None if at == len(along) - 1 else at}
    try:
        result = _compute(
            table,
            source,
            names,
            items,
            axis,
            bases,
            sorts,
            place,
            date1904,
            viewer,
            filters,
            now,
            custom_formats or {},
            quirks,
            chosen,
            timed,
        )
    except xlrecalc.UnsupportedError as exc:  # a value xlrecalc does not compute (pivot_options)
        code = calculated or ("pivot.filter" if filters else "pivot.function")
        raise _refuse(code, sheet, table.name, str(exc)) from exc
    result = _with_groups(table, names, source, result, date1904, viewer)
    for f in table.cache.fields:
        ranged = f.group is not None and f.group.range is not None and f.database_field
        if (
            ranged
            and f.name not in result.ungrouped
            and any(isinstance(v, str | bool | xlrecalc.ErrorValue) for v in source.get(f.name, ()))
        ):  # xlrecalc's capture pivot_group_kinds, numbers_t and the like
            raise _refuse("pivot.grouped", sheet, table.name, f"a text, a logical or an error "
                          f"among the numbers {f.name!r} groups, which Excel keeps grouped and "
                          "then saves in a file it may not open")  # fmt: skip
    result = _in_place(table, names, result)
    refresh = xlio.edit.PivotRefresh(
        source={n: [_cache(v) for v in column] for n, column in source.items()},
        items={
            n: [
                xlio.PivotItem(
                    "data",
                    it.shared,
                    _cache(it.value),
                    missing=it.missing,
                    hidden=it.hidden,
                    show_details=it.show_details,
                    caption=it.caption,  # an item renamed in the table (pivot_discrete)
                )
                for it in its
            ]
            for n, its in result.items.items()
            # not those of a field of groups neither the table nor a slicer shows
            if names.index(n) in axis
            or n in chosen
            or table.cache.fields[names.index(n)].database_field
        },
        shared_items={
            n: [_cache(v) for v in vs]
            for n, vs in result.shared_items.items()
            if table.cache.fields[names.index(n)].database_field  # a grouping's are its groups
        },
        groups=_groups(table, names, result),
        row_lines=_file_lines(result.row_lines),
        column_lines=_file_lines(result.column_lines),
        values={k: _cache(v) for k, v in result.values.items()},
        refreshed_by=author or None,  # left out without an author (capture pivot_no_author)
        number_formats={n: (next(iter(s)) if len(s) == 1 else 0) for n, s in ids.items()},
        refreshed=now,
        item_texts={
            names[i]: _texts(
                _code(table.fields[i].number_format, custom_formats or {}, viewer),
                result.items.get(names[i], ()),
                date1904,
                viewer,
            )
            for i in (*table.row_fields, *table.column_fields)
            if i >= 0 and names[i] in result.items  # not a group's that leaves
        },
        calculated_items=[
            xlio.CalculatedItem(names.index(c.field), c.name, c.formula)
            for c in result.calculated_items
        ],
        page_items={
            names[p.field]: p.item for p in table.page_fields if names[p.field] in result.items
        },
        kept_records=result.kept_records,  # for the marks of a slicer beside the filters
    )
    unverified = tuple(f"line {r + 1}, column {c + 1}" for r, c, _ in sorted(result.unverified))
    if result.ungrouped or any(f.group is not None for f in table.cache.fields):
        beyond = beyond or "pivot.grouped"
    return Refresh(
        sheet, table.name, refresh, unverified, result.ungrouped, gone, unchosen, beyond=beyond,
    )  # fmt: skip


def _alone(
    cache: xlio.PivotCache, k: int, source: Mapping[str, Sequence[Any]], date1904: bool,
    viewer: Viewer,
) -> pivot.PivotResult | None:  # fmt: skip
    """A field of groups on a table's rows alone; ``None`` where its values take no grouping."""
    name, grouping = cache.fields[k].name, _grouping(cache, k)
    assert grouping is not None
    base = next(f for f in cache.fields if f.name == grouping.base)
    found = pivot.compute(
        {grouping.base: source[grouping.base]}, rows=[name],
        values=[pivot.DataField(grouping.base, "count")],
        fields={name: pivot.Field(grouping=grouping)},
        shared_items={grouping.base: [_engine(v) for v in base.items]},
        date1904=date1904, **viewer.options,
    )  # fmt: skip
    return found if name in found.groups else None


def _with_groups(
    table: xlio.PivotTable, names: Sequence[str], source: Mapping[str, Sequence[Any]],
    result: pivot.PivotResult, date1904: bool, viewer: Viewer,
) -> pivot.PivotResult:  # fmt: skip
    """``result`` with the groups of the fields the table does not show, which the cache holds.

    ``compute`` gives those of the fields it shows: each other one is computed on a table's rows
    alone. Numbers grouped in place have their groups as items off the table too.
    """
    cache = table.cache
    groups, items = dict(result.groups), dict(result.items)
    for k, f in enumerate(cache.fields):
        grouping = _grouping(cache, k)
        if grouping is None or f.name in groups or grouping.base in result.ungrouped:
            continue
        alone = _alone(cache, k, source, date1904, viewer)
        if alone is None:
            continue  # its values take no grouping now, and the refresh says so
        groups[f.name] = alone.groups[f.name]
        if f.database_field:
            items[f.name] = alone.items[f.name]
    return dataclasses.replace(result, groups=groups, items=items)


def joined(
    refresh: xlio.edit.PivotRefresh, table: xlio.PivotTable, date1904: bool, viewer: Viewer
) -> xlio.edit.PivotRefresh:
    """A new table's computation as one on the cache of ``table``.

    With the cache's groups and calculated items, and the items of the fields it groups that the new
    table does not show.
    """
    cache = table.cache
    items, shared = dict(refresh.items), dict(refresh.shared_items)
    for k, f in enumerate(cache.fields):
        if not f.database_field or f.group is None or f.name in items:
            continue
        values = [_engine(v) for v in f.items]
        grouping = _grouping(cache, k)
        found = pivot.compute(
            {f.name: [_engine(v) for v in refresh.source[f.name]]}, rows=[f.name],
            values=[pivot.DataField(f.name, "count")],
            fields={f.name: pivot.Field(grouping=grouping)}, shared_items={f.name: values},
            date1904=date1904, **viewer.options,
        )  # fmt: skip
        items[f.name] = [
            xlio.PivotItem("data", i.shared, _cache(i.value), missing=i.missing)
            for i in found.items[f.name]
        ]
        shared[f.name] = f.items
    return dataclasses.replace(
        refresh, items=items, shared_items=shared, calculated_items=list(table.calculated_items),
        groups={f.name: f.group for f in cache.fields if f.group is not None
                and (f.group.range is not None or f.group.discrete)},
    )  # fmt: skip


def _placed(table: xlio.PivotTable) -> list[str]:
    """The names of the fields a table shows, its values' among them, each once."""
    fields = table.cache.fields
    at = [
        *table.row_fields, *table.column_fields, *(p.field for p in table.page_fields),
        *(d.field for d in table.data_fields),
    ]  # fmt: skip
    return list(dict.fromkeys(fields[k].name for k in at if 0 <= k < len(fields)))


def _in_place(
    table: xlio.PivotTable, names: Sequence[str], result: pivot.PivotResult
) -> pivot.PivotResult:
    """``result`` with each calculated item at its place among its field's shared items.

    ``compute`` numbers them in the solve order; Excel leaves them where they are when the order
    changes (capture ``pivot_solve_order``, ``order_up`` and ``order_down``).
    """
    items, groups = dict(result.items), dict(result.groups)
    shared: dict[str, tuple[Any, ...]] = dict(result.shared_items)
    for n in {c.field for c in result.calculated_items}:
        mine = [c.name for c in result.calculated_items if c.field == n]
        held = [v for v in table.cache.fields[names.index(n)].items if v in mine]
        if held == mine or n not in shared:
            continue
        rest = len(shared[n]) - len(mine)
        order = [*held, *(v for v in mine if v not in held)]
        at = {**{k: k for k in range(rest)},
              **{rest + k: rest + order.index(v) for k, v in enumerate(mine)}}  # fmt: skip
        shared[n] = (*shared[n][:rest], *order)
        items[n] = tuple(dataclasses.replace(it, shared=at[it.shared]) for it in items[n])
        for g, found in groups.items():  # items grouped by hand: each shared item's group
            group = table.cache.fields[names.index(g)].group
            if found.discrete and group is not None and group.base == names.index(n):
                moved = sorted(range(len(found.discrete)), key=lambda k: at.get(k, k))
                groups[g] = dataclasses.replace(
                    found, discrete=tuple(found.discrete[k] for k in moved)
                )
    return dataclasses.replace(result, items=items, shared_items=shared, groups=groups)


def _bases(table: xlio.PivotTable, axis: Collection[int], counted: Collection[str]) -> list[int]:
    """The fields on no axis that ``compute`` needs the items of.

    A source field grouped but placed nowhere, which it groups all the same (pivot_group), and
    the fields named in ``counted``: those a slicer or timeline filters.
    """
    return [
        k
        for k, f in enumerate(table.cache.fields)
        if k not in axis and ((f.database_field and f.group is not None) or f.name in counted)
    ]


def _items(
    table: xlio.PivotTable, names: Sequence[str], fields: Sequence[int],
    chosen: Mapping[str, Collection[int | None]],
) -> dict[str, list[pivot.Item]]:  # fmt: skip
    """The items of ``fields`` as ``compute`` takes them.

    Those a slicer leaves out (``chosen``) are hidden, whatever the table says: also where the
    table has none of the field's, on no axis of it, and a slicer comes to filter it.
    """

    def unplaced(i: int) -> list[pivot.Item]:
        shared = listed(table.cache.fields[i])
        return [pivot.Item(_engine(v), False, k, k in chosen[names[i]])
                for k, v in enumerate(shared)]  # fmt: skip

    paged = {p.field for p in table.page_fields if p.item is not None}  # one item: Excel's choice
    return {
        names[i]: [
            pivot.Item(
                _engine(x.value),
                x.missing,
                x.index or 0,
                x.hidden if names[i] not in chosen or i in paged else x.index in chosen[names[i]],
                x.show_details,
                x.caption,
            )
            for x in table.fields[i].items
            if x.type == "data"
        ]
        or (unplaced(i) if chosen.get(names[i]) else [])
        for i in fields
    }


def _applied(
    table: xlio.PivotTable, names: Sequence[str], axis: Collection[int],
    timelines: Sequence[xlio.TimelineCache], date1904: bool,
) -> dict[str, list[pivot.Filter]]:  # fmt: skip
    """The filters a refresh applies: the table's, and each timeline's selection.

    Raises:
        ValueError: As :func:`_filters`.
    """
    timed = {t.source_name for t in timelines}
    pages = {p.field for p in table.page_fields}
    filters = _filters(table, names, {names[i] for i in axis if i not in pages}, timed, date1904)
    for t in timelines:  # its selection is the filter
        rest = filters.pop(t.source_name, [])
        if t.selection is not None:
            rest.append(pivot.Filter("date_between", *t.selection, whole_day=True))
        if rest:
            filters[t.source_name] = rest
    return filters


def kept_records(
    table: xlio.PivotTable, source: Mapping[str, Sequence[Any]], named: Collection[str], *,
    timelines: Sequence[xlio.TimelineCache], date1904: bool, viewer: Viewer,
    custom: Mapping[int, str], quirks: xlrecalc.Quirks | None = None,
) -> list[bool]:  # fmt: skip
    """Whether the filters Show Details applies keep each of the table's cache's records.

    ``source``: the records, by field. One computation holds every field's own flags, whatever the
    cell; those of the fields it names are left out where they are combined. Capture
    ``pivot_drill`` (``f_*``, ``t_*``): the label and date filters and the timelines' selections; a
    value or Top 10 filter is left out, so a total under one gives records the table does not add
    up. ``named``: the fields the cell names an
    item of, which stands in their filters' place (``_drill._filtered_by``).

    Raises:
        ValueError: As :func:`_filters`; a filter counting from the day of the last refresh,
            where the cache does not say it; a timeline over grouped dates the cell names
            one of, which no capture settles.
        xlrecalc.UnsupportedError: A filter no capture settles.
    """
    names = [f.name for f in table.cache.fields]
    grouped = {
        names[k if f.group.base is None else f.group.base]
        for k, f in enumerate(table.cache.fields)
        if f.group is not None
    }
    if any(t.source_name in grouped and t.source_name in named for t in timelines):
        raise ValueError("a timeline over the grouped dates the cell names one of (not captured)")
    pages = [p.field for p in table.page_fields]
    axis = [i for i in (*table.row_fields, *table.column_fields, *pages) if i >= 0]
    filters = {
        n: rest
        for n, given in _applied(table, names, axis, timelines, date1904).items()
        if (rest := [f for f in given if not f.kind.startswith("value_")])
    }
    every = [True] * len(next(iter(source.values()), ()))
    if not filters.keys() - set(named):
        return every
    kinds = [f.kind for n, given in filters.items() if n not in named for f in given]
    now = table.cache.refreshed  # the day the relative dates counted from
    if now is None and any(_RELATIVE.match(kind) for kind in kinds):
        raise ValueError("a filter by dates relative to the day of its last refresh, not known")
    hidden = {n for n, f in zip(names, table.fields, strict=True) if any(x.hidden for x in f.items)}
    bases = _bases(table, axis, {*hidden, *(t.source_name for t in timelines)})
    result = _compute(
        table, source, names, _items(table, names, (*axis, *bases), {}), axis, bases,
        _sorts(table, names), {}, date1904, viewer, filters, now, custom, quirks, (),
        {t.source_name for t in timelines},
    )  # fmt: skip
    flags = [own for n, own in result.kept_records.items() if n not in named]
    return [all(own) for own in zip(*flags, strict=True)] or every


def _chosen(
    table: xlio.PivotTable, slicers: Sequence[xlio.SlicerCache],
    source: Mapping[str, Sequence[Any]], date1904: bool, viewer: Viewer,
) -> dict[str, set[int | None]]:  # fmt: skip
    """Each field a slicer filters: its shared items the slicer leaves out, by index.

    None where all are chosen, or where every one chosen has left the source (the slicer then
    shows all).
    """
    out: dict[str, set[int | None]] = {}
    names = [f.name for f in table.cache.fields]
    for c in slicers:
        k = names.index(c.source_name)
        shared = listed(table.cache.fields[k])
        now: Sequence[Any] = source.get(c.source_name, ())
        if is_grouped(table.cache.fields[k]):  # its groups over the source now
            found = _alone(table.cache, k, source, date1904, viewer)
            now = shared if found is None else found.groups[c.source_name].items
            if found is not None and not all(i.selected for i in c.items):
                asked = {i.index for i in c.items if i.selected}
                group = table.cache.fields[k].group
                base = k if group is None or group.base is None else group.base
                values = source[table.cache.fields[base].name]
                _check_names(table, k, asked, values, found.groups[c.source_name], date1904, viewer)
        held = {pivot.identity(_engine(v)) for v in now}
        held |= {pivot.identity(i.name) for i in table.calculated_items if i.field == k}
        left: set[int | None] = {i.index for i in c.items
                if i.selected and pivot.identity(_engine(shared[i.index])) in held}  # fmt: skip
        every = all(i.selected for i in c.items) or not left
        out[c.source_name] = set() if every else {*range(len(shared))} - left
    return out


def _own_settings(cache: xlio.PivotCache, k: int, date1904: bool, viewer: Viewer) -> bool:
    """Whether the file names a field's groups of dates as the viewer's settings do.

    They are named anew from what the file holds, whatever its source holds now: by the bounds of
    its last refresh, or over its records' values, blanks included. A cache saved without its data
    is told by the bounds alone.
    """
    f, grouping = cache.fields[k], _grouping(cache, k)
    assert grouping is not None
    assert f.group is not None
    assert f.group.range is not None
    r, held = f.group.range, [pivot.identity(_engine(v)) for v in listed(f)]

    def names(values: Sequence[Any], by: pivot.Grouping) -> list[Any]:
        try:
            found = pivot.compute(
                {by.base: values}, rows=[f.name], values=[pivot.DataField(by.base, "count")],
                fields={f.name: pivot.Field(grouping=by)}, date1904=date1904,
                shared_items={by.base: list(dict.fromkeys(values))}, **viewer.options,
            ).groups.get(f.name)  # fmt: skip
        except xlrecalc.UnsupportedError:  # no dates among them, or a text
            return []
        return [] if found is None else list(found.items)

    if r.start is not None and r.end is not None:
        start, end = _engine(r.start), _engine(r.end)
        now = names([start], dataclasses.replace(grouping, start=start, end=end))
        # a column grouped by itself names its blanks in the first group (pivot_group_kinds)
        for first in (*now[:1], *(f"{x} or (blank)" for x in now[:1]), "(blank)"):
            if held == [pivot.identity(v) for v in (first, *now[1:])]:
                return True
    base = k if f.group.base is None else f.group.base
    column = sum(x.database_field for x in cache.fields[:base])
    values = [_engine(row[column]) for row in cache.records()]
    return bool(values) and held == [pivot.identity(v) for v in names(values, grouping)]


def _places(
    cache: xlio.PivotCache, k: int, values: Sequence[Any], found: pivot.GroupResult,
    date1904: bool, viewer: Viewer,
) -> list[tuple[int, int]]:  # fmt: skip
    """The groups of dates holding ``values``: the place of each in the file, and in ``found``.

    Months, quarters, single days and the parts of a time have one place whatever the bounds.
    Years and several days are counted from the first, so by the file's bounds; a date beyond
    automatic ones was in none of the file's groups, and is left out.
    """
    grouping, group = _grouping(cache, k), cache.fields[k].group
    assert grouping is not None
    assert group is not None
    assert group.range is not None
    r = group.range
    now = was = dataclasses.replace(grouping, start=found.start, end=found.end)
    values = list(dict.fromkeys(values))
    if (r.group_by == "years" or r.interval > 1) and r.start is not None and r.end is not None:
        start, end = _engine(r.start), _engine(r.end)
        was = dataclasses.replace(grouping, start=start, end=end)
        values = [
            v for v in values
            if v is None or ((v >= start or not r.auto_start) and (v <= end or not r.auto_end))
        ]  # fmt: skip
    if all(v is None for v in values):
        return [(0, 0)] if values else []  # the first group holds the blanks
    both = pivot.compute(
        {grouping.base: values}, rows=["was", "now"],
        values=[pivot.DataField(grouping.base, "count")],
        fields={"was": pivot.Field(grouping=was), "now": pivot.Field(grouping=now)},
        shared_items={grouping.base: values},  # else a blank reads as new, which ungroups
        date1904=date1904, **viewer.options,
    )  # fmt: skip
    a, b = both.items["was"], both.items["now"]
    lines = [x.members for x in both.row_lines if x.kind == "item" and len(x.members) == 2]
    return [(a[i].shared, b[j].shared) for i, j in lines]


def _check_names(
    table: xlio.PivotTable, k: int, chosen: Collection[int], values: Sequence[Any],
    found: pivot.GroupResult, date1904: bool, viewer: Viewer,
) -> None:  # fmt: skip
    """Refuse a refresh that would lose a slicer's choice among groups of dates to their names.

    The names of dates' groups are the region's and the platform's, and a choice goes by them.
    Where the file's are those the settings give (:func:`_own_settings`), nothing is asked. Else
    each group holding one of ``values``, the source's now, must be shown or left out as the
    slicer has it in the file: a chosen group no value falls in refuses nothing. Numbers' groups
    are named alike under all settings.

    Raises:
        UnsupportedError: ``pivot.slicer``.
    """
    f = table.cache.fields[k]
    if f.group is None or f.group.range is None or f.group.range.group_by == "range":
        return
    if _own_settings(table.cache, k, date1904, viewer):
        return
    held = listed(f)
    names = {pivot.identity(_engine(held[i])) for i in chosen}
    now = [pivot.identity(v) for v in found.items]
    every = names.isdisjoint(now)  # no chosen name left: the slicer shows all
    places = _places(table.cache, k, values, found, date1904, viewer)
    lost = [(i, j) for i, j in places if (every or now[j] in names) != (i in chosen)]
    if not lost:
        return
    renamed = [(i, j) for i, j in places if i in chosen and now[j] not in names]
    i, j = min(renamed or lost)
    raise UnsupportedError(
        "pivot.slicer",
        f"pivot table {table.name!r}: a slicer chose among the groups of {f.name!r}, and the "
        f"records of what the file calls {held[i]!r} are in {found.items[j]!r} under these "
        "settings: the refresh would lose the choice, and nothing was changed. Opened with the "
        "settings of the region and the platform that saved it (regional_settings="
        "xlformat.RegionalSettings(...), platform=...), a file of another region or of the other "
        "platform's Excel is refreshed and keeps the choice",
    )


# forms relative to a base field whose loss is not captured (the x14 extension's)
_LOST_BASE = {"percentOfParent", "percentOfRunningTotal", "rankAscending", "rankDescending"}


def _rebuilt(
    sheet: str, table: xlio.PivotTable, now: Sequence[str],
    slicers: Sequence[xlio.SlicerCache], timelines: Sequence[xlio.TimelineCache],
) -> tuple[xlio.PivotTable, list[xlio.SlicerCache], list[xlio.TimelineCache]]:  # fmt: skip
    """``table`` as Excel's refresh rebuilds it over a source whose fields are ``now``.

    Its fields keep their places, each by its name now. A field no column names leaves the axes
    and the values, with the fields grouping it added, its filters, its slicer or timeline and its
    calculated items; a value shown relative to it is shown as it is, and a sort or a filter by a
    value that leaves goes (xlio's captures ``pivot_source_change`` and ``pivot_source_driven``).

    Raises:
        UnsupportedError: ``pivot.source``: a rebuild xlio does not write (none captured).
    """

    def refuse(what: str) -> UnsupportedError:
        return _refuse("pivot.source", sheet, table.name, f"{what} a source whose headers changed")

    by_name = {n.casefold(): n for n in now}
    fields = table.cache.fields
    gone = {
        k for k, f in enumerate(fields) if f.database_field and f.name.casefold() not in by_name
    }
    while more := {
        k for k, f in enumerate(fields)
        if k not in gone and f.group is not None and f.group.base in gone
    }:  # fmt: skip
        gone |= more
    for along in (table.row_fields, table.column_fields):
        if -2 in along and any(k in gone for k in along):
            raise refuse("a field leaving an axis beside the values field, over")
    if any(p.field in gone for p in table.page_fields):
        raise refuse("a report filter leaving, over")
    kept = [n for n, d in enumerate(table.data_fields) if d.field not in gone]
    if len(kept) == 1 < len(table.data_fields):
        raise refuse("one value field left of several, over")
    if any(d.base_field in gone and d.show_data_as in _LOST_BASE for d in table.data_fields):
        raise refuse("a value shown relative to a field lost by")
    place = {n: j for j, n in enumerate(kept)}

    def sorted_by(f: xlio.PivotField) -> xlio.PivotField:
        by = f.sort_by
        if by is None:
            return f
        if by.data_field not in place or any(k in gone for k, _ in by.line):
            return dataclasses.replace(f, sort_by=None, sort_type="manual")
        return dataclasses.replace(
            f, sort_by=dataclasses.replace(by, data_field=place[by.data_field])
        )

    def data(d: xlio.DataField) -> xlio.DataField:
        if d.base_field in gone and pivot.FILE_SHOW_AS.get(d.show_data_as) in _BASED:
            return dataclasses.replace(d, show_data_as="normal", base_field=0, base_item=0)
        return d

    def axis(along: Sequence[int]) -> tuple[int, ...]:
        return tuple(k for k in along if k not in gone and (k != -2 or kept))

    lost = [re.compile(rf"(?<![\w.]){re.escape(fields[k].name)}'?\[", re.I) for k in gone]
    items = tuple(
        c for c in table.calculated_items
        if c.field not in gone and not any(name.search(c.formula) for name in lost)
    )  # fmt: skip
    cache = dataclasses.replace(table.cache, fields=tuple(
        dataclasses.replace(
            f, name=by_name.get(f.name.casefold(), f.name) if f.database_field else f.name,
            group=None if k in gone else f.group,
        )
        for k, f in enumerate(fields)
    ))  # fmt: skip
    view = dataclasses.replace(
        table, cache=cache, fields=tuple(map(sorted_by, table.fields)),
        row_fields=axis(table.row_fields), column_fields=axis(table.column_fields),
        data_fields=tuple(data(table.data_fields[n]) for n in kept), calculated_items=items,
        filters=tuple(
            f if f.data_field is None else dataclasses.replace(f, data_field=place[f.data_field])
            for f in table.filters
            if f.field not in gone and (f.data_field is None or f.data_field in place)
        ),
    )  # fmt: skip
    check(sheet, view)  # what is left of it
    left = set(by_name) | {f.name.casefold() for f in fields if not f.database_field}

    def held(caches: Sequence[Any]) -> list[Any]:
        return [
            dataclasses.replace(c, source_name=by_name.get(c.source_name.casefold(), c.source_name))
            for c in caches if c.source_name.casefold() in left
        ]  # fmt: skip

    return view, held(slicers), held(timelines)


def _compute(
    table: xlio.PivotTable, source: Mapping[str, Sequence[Any]], names: Sequence[str],
    items: Mapping[str, Sequence[pivot.Item]], axis: Sequence[int], bases: Sequence[int],
    sorts: Mapping[str, tuple[int, dict[str, int]]], place: Mapping[str, Any], date1904: bool,
    viewer: Viewer, filters: Mapping[str, list[pivot.Filter]], now: dt.datetime | None,
    custom: Mapping[int, str], quirks: xlrecalc.Quirks | None, chosen: Collection[str],
    timed: Collection[str],
) -> pivot.PivotResult:  # fmt: skip
    """``compute`` over the source, the table's settings mapped by xlrecalc's ``FILE_*``.

    ``chosen`` and ``timed``: the fields a slicer and a timeline filter, in the table or off it.
    """
    cache = table.cache
    # groups a slicer filters, their field on no axis: as a report filter's, which filter alike
    driven = [b for b in bases if names[b] in chosen and is_grouped(cache.fields[b])]
    fields = {
        names[i]: _field(
            table.fields[i],
            sorts.get(names[i]),
            _grouping(cache, i),
            _code(table.fields[i].number_format, custom, viewer),
        )
        for i in (*axis, *driven)
    }
    for name, given in filters.items():
        fields[name] = dataclasses.replace(fields.get(name, pivot.Field()), filters=tuple(given))
    for name in {*chosen, *timed}:
        fields[name] = dataclasses.replace(fields.get(name, pivot.Field()), hidden_by_slicer=True)
    # value filters apply in the order of the fields, the file's order of filters
    fields = {n: fields[n] for n in (*filters, *(n for n in fields if n not in filters))}
    return pivot.compute(
        source,
        rows=[names[i] for i in table.row_fields if i >= 0],
        columns=[names[i] for i in table.column_fields if i >= 0],
        values=[_data_field(names, d) for d in table.data_fields],
        items=items,
        shared_items={
            names[i]: [_engine(v) for v in _shared(cache.fields[i])] for i in (*axis, *bases)
        },
        date1904=date1904,
        **viewer.options,
        fields=fields,
        now=now,
        pages={names[p.field]: p.item for p in table.page_fields}
        | dict.fromkeys((names[b] for b in driven), None),
        calculated_fields={f.name: f.formula for f in cache.fields if f.formula is not None},
        calculated_items=[
            pivot.CalculatedItem(names[c.field], c.name, c.formula) for c in table.calculated_items
        ],
        # the file's names, the other way round from Excel's (capture pivot_grand_totals)
        grand_totals_for_rows=table.column_grand_totals,
        grand_totals_for_columns=table.row_grand_totals,
        sort_using_custom_lists=table.custom_list_sort,
        quirks=quirks,
        **place,
    )


_FILE_SUBTOTALS = {ours: file for file, ours in pivot.FILE_SUBTOTALS.items()}
_SUBTOTAL_FILE = _FILE_SUBTOTALS


def _file_lines(lines: Sequence[pivot.Line]) -> list[xlio.PivotLine]:
    """``compute``'s lines as the file's (``rowItems``, ``colItems``).

    An item a ``data`` line, a subtotal its function's type or ``default``, ``compute``'s
    ``ALL_ITEMS`` the file's (``xlio.ALL_ITEMS``).
    """
    out = []
    for line in lines:
        kind: Any = {"item": "data", "grand": "grand"}.get(line.kind)
        if kind is None:
            kind = _FILE_SUBTOTALS[line.function] if line.function else "default"
        members = tuple(xlio.ALL_ITEMS if m == pivot.ALL_ITEMS else m for m in line.members)
        out.append(xlio.PivotLine(kind, 0, members))
    return out


def _grouping(cache: xlio.PivotCache, k: int) -> pivot.Grouping | None:
    """A field's grouping by ranges as ``compute`` takes it.

    Its base field by name, the step, its bounds unless automatic.
    """
    group = cache.fields[k].group
    if group is None or (group.range is None and not group.discrete):
        return None
    base = cache.fields[k if group.base is None else group.base].name
    if group.discrete:  # by hand: each base item's group, and the groups (pivot_group, discrete)
        items = [_engine(v) for v in group.items]
        return pivot.Grouping(base, "discrete", discrete=group.discrete, items=items)
    r = group.range
    assert r is not None
    start = None if r.auto_start else r.start
    return pivot.Grouping(base, r.group_by, start, None if r.auto_end else r.end, r.interval)


def _shared(f: xlio.CacheField) -> Sequence[Any]:
    """A field's shared items as ``compute`` takes them.

    A field a grouping adds, its groups' texts; a source column, its values (grouped too).
    """
    if f.group is not None and f.group.range is not None and not f.database_field:
        return f.group.items
    return f.items


TOO_MANY = re.compile(r"a pivot table of [\d,]+ values\b")
"""What xlio says of a table with more value cells than it writes."""


def is_grouped(f: xlio.CacheField) -> bool:
    """Whether a field's items are groups: not a source column other fields group."""
    return f.group is not None and (f.group.range is not None or bool(f.group.discrete))


def listed(f: xlio.CacheField) -> Sequence[Any]:
    """What a slicer of a field lists, by its items' indexes: its groups, or its shared items."""
    return f.group.items if f.group is not None and is_grouped(f) else f.items


def _groups(
    table: xlio.PivotTable, names: Sequence[str], result: pivot.PivotResult
) -> dict[str, xlio.FieldGroup]:
    """Each grouping as the refresh gives it: its groups' texts and its bounds now."""
    out = {}
    for name, found in result.groups.items():
        group = table.cache.fields[names.index(name)].group
        assert group is not None
        if group.discrete:  # by hand: the base items' groups anew
            items = tuple(_cache(v) for v in found.items)
            out[name] = dataclasses.replace(group, items=items, discrete=tuple(found.discrete))
            continue
        assert group.range is not None
        bounds = dataclasses.replace(group.range, start=found.start, end=found.end)
        items = tuple(_cache(v) for v in found.items)
        out[name] = dataclasses.replace(group, items=items, range=bounds)
    return out


def _code(number_format: int | str | None, custom: Mapping[int, str], viewer: Viewer) -> str | None:
    """A field's number format code, by its id; ``None``: it has none."""
    if number_format is None or isinstance(number_format, str):
        return number_format
    return custom.get(number_format) or viewer.builtin_format(number_format)


def _field(
    pf: xlio.PivotField, sort: tuple[int, dict[str, int]] | None, grouping: Any = None,
    number_format: str | None = None,
) -> pivot.Field:  # fmt: skip
    """An axis field's layout, subtotals and order as ``compute`` takes them."""
    form: Any = "tabular" if not pf.outline else "compact" if pf.compact else "outline"
    functions = [f for f in pf.subtotals if f != "default"]
    subtotals: Any = (
        tuple(pivot.FILE_SUBTOTALS[f] for f in functions) if functions else bool(pf.subtotals)
    )
    return pivot.Field(
        subtotals=subtotals, subtotal_top=pf.subtotal_top, form=form, sort=pf.sort_type,
        sort_by=sort[0] if sort else None, sort_at=(sort[1] or None) if sort else None,
        grouping=grouping, show_items_with_no_data=bool(pf.show_all), number_format=number_format,
        include_new_items=pf.include_new_items,
    )  # fmt: skip


_PREVIOUS, _NEXT = 1048828, 1048829  # a base item's "previous" and "next" (baseItem)


def _data_field(names: Sequence[str], d: xlio.DataField) -> pivot.DataField:
    """A data field as ``compute`` takes it, with xlrecalc's names for the file's."""
    shown = pivot.FILE_SHOW_AS[d.show_data_as]
    item: Any = None
    if shown in ("percent_of", "difference_from", "percent_difference_from"):
        item = {_PREVIOUS: "previous", _NEXT: "next"}.get(d.base_item, d.base_item)
    base = names[d.base_field] if shown != "no_calculation" and d.base_field >= 0 else None
    return pivot.DataField(names[d.field], pivot.FILE_DATA_FUNCTIONS[d.function], shown, base, item)


# the date filters that count from the day of the refresh (a quarter's or a month's do not)
_RELATIVE = re.compile(r"date_(?:tomorrow|today|yesterday|next_|this_|last_|year_to_date)")
# those by given dates
_DATED = {
    "date_equals", "date_does_not_equal", "date_before", "date_before_or_equal_to", "date_after",
    "date_after_or_equal_to", "date_between", "date_not_between",
}  # fmt: skip
_TOP = {"count", "percent", "sum"}  # the Top 10 filters, as the file names them


def _filters(
    table: xlio.PivotTable, names: Sequence[str], axes: Collection[str],
    timed: Collection[str], date1904: bool,
) -> dict[str, list[pivot.Filter]]:  # fmt: skip
    """Each field's label, value and date filters, in the file's order (capture ``pivot_filter``).

    A ``dateBetween`` on a field on neither the rows nor the columns (``axes``), and no base of a
    grouping, is left out: only a timeline's applies there (xlrecalc's captures ``pivot_filter`` and
    ``pivot_filter_axes``, ``p_between``: none on a report filter). So is one on a
    field of ``timed``, the fields with a timeline, whose cache's selection counts (``plan``).

    Raises:
        ValueError: A filter of a type xlrecalc does not name, or without its values.
    """
    cache = table.cache
    bases = {names[f.group.base] for f in cache.fields if f.group and f.group.base is not None}
    epoch = dt.datetime(1904, 1, 1) if date1904 else dt.datetime(1899, 12, 30)
    out: dict[str, list[pivot.Filter]] = {}
    for f in table.filters:
        kind: Any = pivot.FILE_FILTER_KINDS.get(f.filter_type)
        if kind is None or not 0 <= f.field < len(names):
            raise ValueError(f"a filter of type {f.filter_type!r}")
        name = names[f.field]
        if kind == "date_between" and (name in timed or (name not in axes and name not in bases)):
            continue
        if kind.startswith("label_"):
            out.setdefault(name, []).append(_label_filter(f, kind))
            continue
        columns = f.auto_filter.columns if f.auto_filter is not None else ()
        given: list[Any] = [v for v in (f.value1, f.value2) if v is not None]
        # the comparison decides; one not written yet (xlio_filter) has its values alone
        compared = [c.value or "" for column in columns for c in column.custom]
        dates = [(v - epoch) / dt.timedelta(days=1) for v in given if isinstance(v, dt.datetime)]
        if f.filter_type in _TOP:
            top = next((c.top10 for c in columns if c.top10 is not None), None)
            if top is None:
                raise ValueError("a Top 10 filter without its count")
            given = [top.value]
            if not top.top:
                kind = kind.replace("_top_", "_bottom_")
        elif kind.startswith("value_"):
            given = [float(v) for v in given or compared]
        elif kind.startswith("date_"):
            serials = [float(v) for v in compared] or dates
            try:  # to the millisecond, as the records' (_value)
                given = [epoch + dt.timedelta(milliseconds=round(v * 86_400_000)) for v in serials]
            except OverflowError as exc:
                raise ValueError("a date filter outside the calendar") from exc
        out.setdefault(name, []).append(pivot.Filter(
            kind, given[0] if given else None,
            given[1] if len(given) > 1 and "between" in kind else None, f.data_field,
            whole_day=bool(f.whole_day),
        ))  # fmt: skip
    return out


_VALUE_TYPES = {f for f, ours in pivot.FILE_FILTER_KINDS.items() if ours.startswith("value_")}
_TOP_FILES = {"items": "count", "percent": "percent", "sum": "sum"}
_FILTER_FILE: dict[str, str] = {
    ours: file for file, ours in pivot.FILE_FILTER_KINDS.items() if file not in _TOP
}


_WILD = re.compile(r"(?<!~)(?:~~)*[*?]")


def _literal(text: str) -> str | None:
    """``text`` without its escapes, ``None`` where it has wildcards."""
    return None if _WILD.search(text) else re.sub(r"~([*?~])", r"\1", text)


def _label_filter(f: xlio.PivotFilter, kind: Any) -> pivot.Filter:
    """A label filter as ``compute`` takes it (xlrecalc's capture ``pivot_number_format``).

    Excel applies the criterion of the filter's column, not ``stringValue1``: a list of one text
    matches the text shown whole, a comparison by value, the pattern's own ``*`` apart. One not
    written yet is written as Excel's object model writes it (capture ``pivot_set_filters``): an
    equals without wildcards as such a list.
    """
    columns = f.auto_filter.columns if f.auto_filter is not None else ()
    listed = [v for c in columns for v in c.values]
    if listed:
        if len(listed) > 1 or kind != "label_equals":
            raise ValueError("a label filter by a list of texts")
        return pivot.Filter(kind, listed[0], match_shown_text=True)
    given: list[Any] = [c.value or "" for column in columns for c in column.custom]
    if given:
        if "end" in kind or "contain" in kind:
            given[0] = given[0].removeprefix("*")
        if "begin" in kind or "contain" in kind:
            given[0] = given[0].removesuffix("*")
    else:
        given = [v for v in (f.value1, f.value2) if v is not None]
        if not given:
            raise ValueError("a label filter without its text")
        text = given[0] if isinstance(given[0], str) else f"{float(given[0]):.15g}"
        if kind == "label_equals" and (literal := _literal(text)) is not None:
            return pivot.Filter(kind, literal, match_shown_text=True)
    return pivot.Filter(kind, given[0], given[1] if len(given) > 1 else None)


def _rule(f: PivotFilter, field: int, value_names: Sequence[str]) -> pivot.Filter:
    """A filter of a build as ``compute`` takes it."""
    made = xlio_filter(f, field, value_names)
    if f.kind.startswith("label_"):
        return _label_filter(made, f.kind)
    given: list[Any] = [f.value1, f.value2]
    if f.kind in _DATED:
        given = [made.value1, made.value2]
    kind: Any = f.kind
    return pivot.Filter(kind, given[0], given[1], made.data_field, f.whole_day)


def _is_number(value: object) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


def _criterion(value: Any) -> str:
    """A number or a date as a comparison's text holds it, which reads as that value."""
    if not isinstance(value, dt.date):
        return f"{float(value):.15g}"
    day = f"{value.month}/{value.day}/{value.year}"
    if not isinstance(value, dt.datetime) or value.time() == dt.time():
        return day
    return f"{day} {value.hour}:{value.minute:02d}:{value.second:02d}"


class _Typed(str):
    """A label filter's text as given, with the number in en-US's form the file tests for it."""

    __slots__ = ("tested",)
    tested: str

    @classmethod
    def of(cls, text: str, number: float) -> _Typed:
        made = cls(text)
        made.tested = f"{number:.15g}"
        return made


# the comparisons a label filter's dialog writes, by kind
_COMPARED: dict[str, tuple[Literal["notEqual", "greaterThan", "greaterThanOrEqual", "lessThan",
                                   "lessThanOrEqual"], ...]] = {
    "label_does_not_equal": ("notEqual",),
    "label_greater_than": ("greaterThan",),
    "label_greater_than_or_equal_to": ("greaterThanOrEqual",),
    "label_less_than": ("lessThan",),
    "label_less_than_or_equal_to": ("lessThanOrEqual",),
    "label_between": ("greaterThanOrEqual", "lessThanOrEqual"),
    "label_not_between": ("lessThan", "greaterThan"),
}  # fmt: skip


def read_filters(
    given: Sequence[PivotFilter], values: Sequence[Any] | None, *, date1904: bool,
    now: dt.datetime | None, viewer: Viewer,
) -> list[PivotFilter]:  # fmt: skip
    """The filters of a field as a person gives them to Excel's dialog in the viewer's region.

    A file's criterion is read as in en-US whatever the region (xlrecalc's capture
    ``german_labels``). Excel for Windows reads a text typed for a comparison by the region where
    the field's items, ``values``, are numbers alone, and writes beside it the number it tests;
    where one is a text or a date it writes the text alone, which is compared with the texts shown.
    Excel for Mac writes the text alone for every field (capture ``region_labels``). A number or a
    date given to a kind that matches part of the text shown is looked for as the region shows it.
    """
    if viewer.usual:
        return list(given)
    held = [v for v in values or () if v is not None]
    by_region = (
        _platform_name(viewer.platform) == "windows"
        and bool(held)
        and all(_is_number(v) for v in held)
    )

    def read(f: PivotFilter, value: Any) -> Any:
        if value is None:
            return None
        if f.kind in _COMPARED:
            if not (by_region and isinstance(value, str)) or _WILD.search(value):
                return value
            number = xlrecalc.evaluate(
                '=VALUE("' + value.replace('"', '""') + '")',
                **viewer.options, date1904=date1904, now=now,
            )  # fmt: skip
            return _Typed.of(value, float(number)) if _is_number(number) else value
        if not re.search("begin|end|contain", f.kind) or isinstance(value, str):
            return value
        if _is_number(value):
            return xlformat.format_value(value, "General", **viewer.options)
        if not isinstance(value, dt.date):
            return value
        timed = isinstance(value, dt.datetime) and value.time() != dt.time()
        epoch = dt.datetime(1899, 12, 30)
        serial = (dt.datetime.combine(value, dt.time()) - epoch).days + (
            (value - dt.datetime.combine(value, dt.time())) / dt.timedelta(days=1)
            if isinstance(value, dt.datetime) else 0
        )  # fmt: skip
        return xlformat.format_value(
            serial, viewer.builtin_format(22 if timed else 14), **viewer.options
        )

    return [
        dataclasses.replace(f, value1=read(f, f.value1), value2=read(f, f.value2))
        if f.kind.startswith("label_") else f
        for f in given
    ]  # fmt: skip


def _label(f: PivotFilter, field: int) -> xlio.PivotFilter:
    """A label filter as xlio writes it.

    An equals by a text as Excel's object model writes one, a list of one text, which matches the
    text shown; by a number or a date as Excel's dialog writes a number typed, a comparison by value
    (xlrecalc's capture ``pivot_number_format``, ``menu_*`` and ``model_*``).
    """
    first, second = (
        v if v is None or isinstance(v, str) else _criterion(v) for v in (f.value1, f.value2)
    )
    auto = None
    if f.kind == "label_equals" and first is not None and not isinstance(f.value1, str):
        rule = xlio.CustomFilter("equal", first)
        auto = xlio.AutoFilter("A1", (xlio.FilterColumn(0, custom=(rule,)),))
    if isinstance(f.value1, _Typed) or isinstance(f.value2, _Typed):
        tested = [v.tested if isinstance(v, _Typed) else v for v in (first, second)]
        rules = tuple(
            xlio.CustomFilter(op, v)
            for op, v in zip(_COMPARED[f.kind], [v for v in tested if v is not None], strict=True)
        )
        both = f.kind == "label_between"
        auto = xlio.AutoFilter("A1", (xlio.FilterColumn(0, custom=rules, custom_and=both),))
        first, second = (v if v is None else str(v) for v in (first, second))
    return xlio.PivotFilter(
        field, _FILTER_FILE[f.kind], value1=first, value2=second, auto_filter=auto
    )


def xlio_filter(f: PivotFilter, field: int, names: Sequence[str]) -> xlio.PivotFilter:
    """A filter of field ``field`` as xlio writes it; ``names``: the value fields' names.

    Raises:
        ValueError: A kind xlrecalc does not name, or values the kind does not take.
        UnsupportedError: A Top 10 sum below 0, which Excel takes and saves in a file it does not
            open again (capture ``pivot_set_filters``, ``negative_sum``).
    """
    top = re.fullmatch(r"value_(top|bottom)_(items|percent|sum)", f.kind)
    if top is None and f.kind not in _FILTER_FILE:
        known = sorted({*_FILTER_FILE, *pivot.FILE_FILTER_KINDS.values()})
        raise ValueError(f"no filter kind {f.kind!r}: one of {known}")
    family = f.kind.partition("_")[0]
    plain = _RELATIVE.match(f.kind) is not None or (
        family == "date" and f.kind not in _DATED
    )  # a quarter or a month
    wanted = 0 if plain else 2 if f.kind.endswith("between") else 1
    values = [v for v in (f.value1, f.value2) if v is not None]
    if len(values) != wanted or (f.value1 is None and f.value2 is not None):
        raise ValueError(f"a {f.kind} filter takes {('no value', 'value1', 'two values')[wanted]}")
    takes: Any = {
        "label": lambda v: (isinstance(v, str) and v != "") or _is_number(v)
        or isinstance(v, dt.date),
        "value": _is_number, "date": lambda v: isinstance(v, dt.date),
    }[family]  # fmt: skip
    if bad := [v for v in values if not takes(v)]:
        raise ValueError(f"a {f.kind} filter by {bad[0]!r}")
    if any(isinstance(v, dt.datetime) and v.tzinfo is not None for v in values):
        raise ValueError("a filter's date holds no time zone: give a naive datetime")
    data_field = None
    if family == "value":
        if f.by is None:
            raise ValueError(f"a {f.kind} filter names the value field it compares (by=)")
        if f.by not in names:
            raise ValueError(f"no value field {f.by!r} to filter by: one of {list(names)}")
        data_field = list(names).index(f.by)
    elif f.by is not None:
        raise ValueError(f"a {f.kind} filter compares no value field (by=)")
    if f.whole_day and (family != "date" or plain):
        raise ValueError(f"a {f.kind} filter takes no whole_day: it is for given dates")
    if f.whole_day and any(isinstance(v, dt.datetime) and v.time() != dt.time() for v in values):
        raise ValueError(f"a {f.kind} filter of whole days by a date with a time")
    if family == "label":
        return _label(f, field)
    if top is None:
        first, second = (
            dt.datetime(v.year, v.month, v.day)
            if isinstance(v, dt.date) and not isinstance(v, dt.datetime) else v
            for v in (f.value1, f.value2)
        )  # fmt: skip
        return xlio.PivotFilter(
            field, _FILTER_FILE[f.kind], data_field=data_field, value1=first, value2=second,
            whole_day=f.whole_day,
        )  # fmt: skip
    count: Any = f.value1
    if top[2] == "items" and (count < 1 or count % 1):
        raise ValueError(f"a {f.kind} filter keeps a whole number of items, not {count!r}")
    if top[2] == "percent" and not 0 <= count <= 100:
        raise ValueError(f"a {f.kind} filter by {count!r} percent")
    if top[2] == "sum" and count < 0:
        raise UnsupportedError(
            "pivot.filter", "a Top 10 filter by a sum below 0: Excel does not open the file it "
            "saves of one; nothing was changed",
        )  # fmt: skip
    rule = xlio.Top10(top[1] == "top", top[2] == "percent", float(count), float(count))
    auto = xlio.AutoFilter("A1", (xlio.FilterColumn(0, top10=rule),))
    return xlio.PivotFilter(field, _TOP_FILES[top[2]], data_field=data_field, auto_filter=auto)


_PERIOD = {*_PERIODS}


def filter_homes(
    name: str, filters: Sequence[PivotFilter], grouping: tuple[str, str] | None
) -> dict[str, list[PivotFilter]]:
    """The fields Excel keeps filters given to field ``name`` on.

    ``grouping``: what the field's groups are of and by (a period, ``"range"``, ``"discrete"``).
    A date filter on a field of periods goes to the dates, whichever field was asked; a label
    filter on periods or ranges, or a date filter on groups of no dates, Excel refuses (xlrecalc's
    capture ``pivot_group_filters``).
    """
    if grouping is None:
        return {name: list(filters)}
    base, by = grouping
    out: dict[str, list[PivotFilter]] = {name: []}
    if by in _PERIOD:
        out[base] = []
    for f in filters:
        family = f.kind.partition("_")[0]
        if family == "label" and by != "discrete":
            raise RefusedError("pivot.filter", f"Excel takes no such filter: a label filter on "
                               f"{name!r}, grouped by {by}")  # fmt: skip
        if family == "date" and by not in _PERIOD:
            raise RefusedError("pivot.filter", f"Excel takes no such filter: a date filter on "
                               f"{name!r}, whose groups are of no dates")  # fmt: skip
        out[base if family == "date" else name].append(f)
    return out


def check_filters(name: str, filters: Sequence[PivotFilter], values: Sequence[Any] | None) -> None:
    """Refuse the filters Excel refuses on field ``name``, whose records hold ``values``.

    ``None``: a field grouping adds, with no values of its own in the records.

    Captures ``pivot_set_filters`` (``second_label``) and ``pivot_two_filters``.
    """
    families = [f.kind.partition("_")[0] for f in filters]
    held = [isinstance(v, dt.datetime) for v in values or () if v is not None]
    why = None
    if families.count("value") > 1:
        why = f"a second value filter on {name!r}"
    elif len(families) - families.count("value") > 1:
        why = f"a second label or date filter on {name!r}"
    elif "label" in families and held and all(held):
        why = f"a label filter on {name!r}, a field of dates"
    elif "date" in families and values is not None and not any(held):
        why = f"a date filter on {name!r}, a field without dates"
    if why is not None:
        raise RefusedError("pivot.filter", f"Excel takes no such filter: {why}")


def _sorts(table: xlio.PivotTable, names: Sequence[str]) -> dict[str, tuple[int, dict[str, int]]]:
    """Each field sorted by a data field's values: the data field, and the items it sorts at.

    The items are the other axis's, by field name (capture ``pivot_options``).
    """
    return {
        names[k]: (f.sort_by.data_field, {names[i]: n for i, n in f.sort_by.line})
        for k, f in enumerate(table.fields)
        if f.sort_by is not None
    }


def _texts(
    number_format: str | None, items: Sequence[Any], date1904: bool, viewer: Viewer
) -> list[str]:
    """A field's items as the pivot shows them, through xlformat.

    In its number format's code. In a field without one, a date in the short date's (``m/d/yyyy``,
    on the Mac ``m/d/yy``), with a time in that and the time (built-in format 22), and a time of day
    alone in ``h:mm:ss AM/PM`` (19; 21 in a region of 24 hours): xlio's
    ``PivotRefresh.item_texts`` and its captures ``pivot_tabular_formats``, ``pivot_label_formats``
    and ``pivot_old_headers``.
    """
    out = []
    for it in items:
        value = it.value
        if isinstance(value, str | xlrecalc.ErrorValue):
            out.append(value if isinstance(value, str) else value.text)
            continue
        code = number_format or "General"
        if not number_format and isinstance(value, dt.datetime):
            alone = value.date() == dt.date(1899, 12, 30)
            fmt_id = viewer.time_format if alone else 14 if value.time() == dt.time() else 22
            code = viewer.builtin_format(fmt_id)
        if isinstance(value, dt.datetime):  # its serial, as the cache counts days before 1900
            base = dt.datetime(1904, 1, 1) if date1904 else dt.datetime(1899, 12, 30)
            value = (value - base) / dt.timedelta(days=1)
        out.append(xlformat.format_value(
            value, code, date1904=date1904, **viewer.options
        ))  # fmt: skip
    return out


def own_names(
    table: xlio.PivotTable, custom: Mapping[int, str], date1904: bool, viewer: Viewer
) -> dict[str, dict[int, str]]:
    """The text each renamed item would show by its own value, by field and shared item."""
    out: dict[str, dict[int, str]] = {}
    for f in table.fields:
        named = [i for i in f.items if i.type == "data" and i.caption is not None]
        values = [dataclasses.replace(i, value=_engine(i.value)) for i in named]
        texts = _texts(_code(f.number_format, custom, viewer), values, date1904, viewer)
        if named:
            out[f.name] = {i.index or 0: t for i, t in zip(named, texts, strict=True)}
    return out


def source_box(table: xlio.PivotTable, book: xlio.Workbook) -> tuple[str, str] | None:
    """The source's sheet and range (A1) in ``book``; ``None``: no range of the workbook.

    The range as it is written: :func:`read_box` says which of its rows a cache keeps.

    A source named as a table (its totals row left out) or as a workbook's defined name is where
    that is now, so the pivot table follows it as it grows (xlio's capture ``pivot_source``).
    """
    src = table.cache.source
    assert src is not None
    sheets = {s.name for s in book}
    if src.ref is not None:
        if src.sheet not in sheets:
            return None
        r1, c1, r2, c2 = area(src.ref)
        return src.sheet, f"{address(r1, c1)}:{address(r2, c2)}"
    return named_source(src.name or "", book)


def read_box(
    box: tuple[str, str], book: xlio.Workbook, name: str | None,
    typed: Iterable[tuple[int, int]] = (),
    used: dict[str, list[tuple[int, int]]] | None = None,
) -> tuple[str, str]:  # fmt: skip
    """The rows of a source a pivot cache keeps: all, or where it ends below its data, fewer.

    Excel keeps the records down to the last used cell of the range's own columns, a formatted empty
    one included, and one blank record more; cells beside the range, rows' heights and columns'
    formats do not count. Of a table it keeps every row (capture ``pivot_whole_columns``, both
    platforms). ``name``: what the source is given by, if a name; ``typed``: cells of the sheet
    filled since ``book`` was written. ``used``: the used cells of ``book``'s sheets by name, read
    once a sheet for every call that passes the same dictionary with the same ``book``.
    """
    if name is not None and any(
        t.display_name.casefold() == name.casefold() for s in book for t in s.tables
    ):
        return box
    sheet, ref = box
    r1, c1, r2, c2 = area(ref)
    cells = None if used is None else used.get(sheet)
    if cells is None:
        cells = [
            (c.row, c.column) for c in _reading.cells(book, sheet)
            if c.value is not None or c.formula is not None or c.style
        ]  # fmt: skip
        if used is not None:
            used[sheet] = cells
    inside = (r for r, c in itertools.chain(cells, typed) if r1 <= r <= r2 and c1 <= c <= c2)
    return sheet, f"{address(r1, c1)}:{address(min(r2, max(inside, default=r1) + 1), c2)}"


def named_source(wanted: str, book: xlio.Workbook) -> tuple[str, str] | None:
    """The sheet and range of a table (its totals row left out) or a workbook's defined name.

    ``None``: the workbook has none of that name with a header row and one range.
    """
    sheets = {s.name for s in book}
    name = wanted.casefold()
    for sheet in book:
        for t in sheet.tables:
            if t.display_name.casefold() == name and t.header_row_count > 0:
                r1, c1, r2, c2 = area(t.ref)
                return sheet.name, f"{address(r1, c1)}:{address(r2 - t.totals_row_count, c2)}"
    for n in book.defined_names:
        if n.sheet is None and n.name.casefold() == name:
            sheet_name, ref = split_sheet(n.text.strip())
            try:
                r1, c1, r2, c2 = area(ref.replace("$", ""))
            except ValueError:
                return None  # a formula, or a name of several ranges
            if sheet_name in sheets:
                return str(sheet_name), f"{address(r1, c1)}:{address(r2, c2)}"
    return None


def items_named(
    table: xlio.PivotTable,
    driving: Collection[str],
) -> set[str]:
    """The fields of ``table`` something names by their items, which a limit on items leaves be.

    One grouped, with calculated items, filtered by a slicer or a timeline (``driving``) or by a
    report filter's one item, or whose item a sort or a value refers to.
    """
    fields = table.cache.fields
    named = {c.field for c in table.calculated_items}
    named |= {d.base_field for d in table.data_fields if d.show_data_as != "normal"}
    named |= {p.field for p in table.page_fields if p.item is not None}
    for f in table.fields:
        if f.sort_by is not None:
            named |= {k for k, _ in f.sort_by.line}
    for k, c in enumerate(fields):
        if c.group is not None:
            named |= {k, k if c.group.base is None else c.group.base}
    return {fields[k].name for k in named if 0 <= k < len(fields)} | set(driving)


def _unchosen(
    table: xlio.PivotTable, source: Mapping[str, Sequence[Any]]
) -> dict[str, xlio.CacheValue]:
    """The one item each report filter shows that ``source`` no longer holds, by its field."""
    out = {}
    for p in table.page_fields:
        field = table.cache.fields[p.field]
        items = table.fields[p.field].items
        if p.item is None or not 0 <= p.item < len(items) or field.name not in source:
            continue
        value = items[p.item].value
        if field.group is None and pivot.identity(_engine(value)) not in {
            pivot.identity(v) for v in source[field.name]
        }:
            out[field.name] = value
    return out


def _without_gone(
    table: xlio.PivotTable, source: Mapping[str, Sequence[Any]], named: Collection[str]
) -> xlio.PivotTable:
    """``table`` without the items its source no longer has, "Number of items to retain" at None.

    As Excel drops them at a refresh (xlio's capture ``pivot_missing_formats``, both platforms), but
    those of the fields ``named`` (:func:`items_named`).
    """
    cache = table.cache
    cached, fields = list(cache.fields), list(table.fields)
    for k, c in enumerate(cache.fields):
        if c.name in named or c.name not in source or not c.items:
            continue
        now = {pivot.identity(v) for v in source[c.name]}
        left = [i for i, v in enumerate(c.items) if pivot.identity(_engine(v)) in now]
        places = {old: new for new, old in enumerate(left)}
        cached[k] = dataclasses.replace(c, items=tuple(c.items[i] for i in left))
        fields[k] = dataclasses.replace(fields[k], items=tuple(
            dataclasses.replace(i, index=places[i.index])
            if i.type == "data" and i.index is not None else i
            for i in fields[k].items if i.type != "data" or i.index is None or i.index in places
        ))  # fmt: skip
    return dataclasses.replace(
        table, cache=dataclasses.replace(cache, fields=tuple(cached)), fields=tuple(fields)
    )


@dataclass(frozen=True, slots=True)
class Fit:
    """What of a table Excel fits its columns to (capture ``pivot_label_widths``).

    Cells by (row, column). ``first``: the first column fitted, the innermost row field's;
    ``buttons``: headers with a drop-down button, with the number of its widths to add;
    ``rooms``: labels with room on their left, with its level and whether it is a subtotal's (its
    indent alone); ``bold``: outer row labels a style draws in bold; ``header``: the header whose
    width goes to every item's column, and those columns.
    """

    first: int
    buttons: dict[tuple[int, int], int]
    rooms: dict[tuple[int, int], tuple[int, bool]]
    bold: set[tuple[int, int]]
    header: tuple[tuple[int, int], tuple[int, ...]] | None


def _together(table: xlio.PivotTable, fields: Sequence[int]) -> int:
    """Where the last of ``fields`` sharing one column of labels start (compact form)."""
    start = 0
    for k, i in enumerate(fields[:-1]):
        if i >= 0 and not (table.fields[i].compact and table.fields[i].outline):
            start = k + 1
    return start


def fit_of(table: xlio.PivotTable, merged: bool) -> Fit:
    """What Excel fits ``table``'s columns to; ``merged``: labels merged and centered."""
    at = table.location
    r1, c1, _, _ = area(at.ref)
    rows, columns = list(table.row_fields), list(table.column_fields)
    body, beside = r1 + at.first_data_row, c1 + at.first_data_column
    first = beside - 1 if rows else c1
    buttons: dict[tuple[int, int], int] = {}
    rooms: dict[tuple[int, int], tuple[int, bool]] = {}
    bold = set()

    def compact(i: int) -> bool:
        f = table.fields[i] if i >= 0 else None
        return table.compact if f is None else bool(f.compact and f.outline)

    if rows:
        buttons[body - 1, first] = 2 if merged and not compact(rows[-1]) else 1
        start = _together(table, rows)
        for k, line in enumerate(table.row_items):
            depth = line.repeat + len(line.members) - 1
            if line.type in ("grand", "blank") or depth < start or start == len(rows) - 1:
                continue
            rooms[body + k, first] = (depth - start, line.type != "data")
            if depth < min(2, len(rows) - 1):
                bold.add((body + k, first))
    header = None
    if columns:
        top = r1 + at.first_header_row - 1
        if compact(columns[0]):
            buttons[top, beside] = 1
        else:
            for k in range(len(columns)):
                buttons[top, beside + k] = 2 if merged else 1
            if len(columns) == 1 and columns[0] >= 0:
                header = (
                    (top, beside),
                    tuple(
                        beside + k
                        for k, line in enumerate(table.column_items)
                        if line.type == "data"
                    ),
                )
        for k, line in enumerate(table.column_items):
            for depth in range(line.repeat, line.repeat + len(line.members)):
                if line.type == "data" and depth < len(columns) - 1 and columns[depth] >= 0:
                    rooms[top + 1 + depth, beside + k] = (0, False)
    return Fit(first, buttons, rooms, bold, header)
