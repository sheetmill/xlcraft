"""Read-only views of a workbook's pivot tables, in ``add_pivot_table``'s words (private module)."""

from __future__ import annotations

import dataclasses
import datetime as dt
import io
import re
import zipfile
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from typing import Any, Literal

import xlio
import xlrecalc
from xlrecalc import pivot

from xlcraft import _pivots, _reading
from xlcraft._pivot_spec import (
    STYLE_BOXES,
    TABLE_OPTIONS,
    CalculatedItem,
    Item,
    PivotField,
    PivotFilter,
    PivotGroup,
    PivotSort,
    PivotValue,
)
from xlcraft._viewer import Viewer

__all__ = ["PivotTableView", "off_table", "position_of_values", "view_of", "views"]

Form = Literal["compact", "outline", "tabular"]


@dataclass(frozen=True, slots=True)
class PivotTableView:
    """A pivot table, as :attr:`xlcraft.Workbook.pivot_tables` reads it.

    Its fields, values and options go by :meth:`xlcraft.Sheet.add_pivot_table`'s names and mean
    what they mean there, so what is read can be edited (``dataclasses.replace``) and given back.
    A setting the API has no word for is read as near as it goes. A ``number_format`` of ``None`` is
    what Excel gives by itself; one that shows plain numbers where Excel would give a format reads
    ``"General"``.

    Attributes:
        name: Its name.
        sheet: The sheet that shows it.
        range: Its cells, without the report filters above it (``"A3:D12"``).
        source: The range it summarizes (``"Data!A1:D9"``), or the table or defined name
            (``"Sales"``); ``None`` for a source outside the workbook, the data model included.
        rows: The row fields, outermost first, each with all its settings. Dates grouped by periods
            are listed as the table's field list shows them, a field a period (``"Years
            (Date)"``, ``"Months (Date)"``).
        columns: The column fields, likewise.
        pages: The report filters, top first, likewise.
        values: The value fields, each by the name the table shows.
        form: The Report Layout: its fields' where they agree, a field's own ``form`` ``None``
            then; else the one a field added now would take.
        subtotals_at: Where its fields' subtotals go, likewise.
        values_axis: Where Σ Values is (``"columns"`` with fewer than two values).
        values_position: Its place among that axis's fields; ``None`` for last.
        grand_totals_for_rows: The Grand Total column at the right.
        grand_totals_for_columns: The Grand Total row at the bottom.
        empty_text: The text shown in empty cells, or ``None``.
        show_empty: "For empty cells show" on.
        error_text: The text shown for error values; ``None`` where the errors are shown.
        merge_labels: Cells with labels merged and centered.
        style: Its PivotTable style; ``""`` for none.
        calculated_fields: Its calculated fields, each a formula by its name.
        calculated_items: Its calculated items, in the solve order.
        allow_multiple_filters: "Allow multiple filters per field".
        items: The items of each field on the rows, the columns and the report filters, by the
            field's name, in the order the table shows them, the hidden ones among them and those
            no record has any more: what ``hidden_items``, ``page_items`` and the like may
            name. An item is its value (``None``: the blank), whatever name it is shown by.
        groups: What each grouped field's items are grouped by, by the name of the field grouped
            (``"Date"`` where the rows show ``"Months (Date)"``), on the table or not.
        show_values_row: "Show the Values row".
        auto_refresh: "Auto Refresh", its copy of the source data's setting, as the next three are.
        refresh_on_open: "Refresh data when opening the file".
        save_source_data: "Save source data with file".
        missing_items_limit: "Number of items to retain per field": ``None`` for Automatic, 0 for
            None, 1,048,576 for Max.
        row_headers: Row Headers, of the PivotTable Style Options, as the next three.
        column_headers: Column Headers.
        banded_rows: Banded Rows.
        banded_columns: Banded Columns.
        autofit_columns: An option of the PivotTable Options dialog, as the rest are, each as
            :meth:`xlcraft.Sheet.add_pivot_table` takes it.
        preserve_formatting: Likewise.
        compact_indent: Likewise.
        pages_order: Likewise.
        pages_per_line: Likewise.
        sort_using_custom_lists: Likewise.
        show_field_headers: Likewise.
        show_expand_buttons: Likewise.
        show_tooltips: Likewise.
        classic_layout: Likewise.
        sort_field_list: Likewise.
        print_expand_buttons: Likewise.
        print_titles: Likewise.
        repeat_labels_on_pages: Likewise.
        enable_show_details: Likewise.
        alt_title: Likewise.
        alt_text: Likewise.
        row_header_caption: Likewise.
        grand_total_caption: Likewise.
        column_header_caption: Likewise.
    """

    name: str
    sheet: str
    range: str
    source: str | None
    rows: tuple[PivotField, ...]
    columns: tuple[PivotField, ...]
    pages: tuple[PivotField, ...]
    values: tuple[PivotValue, ...]
    form: Form
    subtotals_at: Literal["top", "bottom"]
    values_axis: Literal["columns", "rows"]
    values_position: int | None
    grand_totals_for_rows: bool
    grand_totals_for_columns: bool
    empty_text: str | None
    show_empty: bool
    error_text: str | None
    merge_labels: bool
    style: str
    calculated_fields: Mapping[str, str]
    calculated_items: tuple[CalculatedItem, ...]
    allow_multiple_filters: bool
    items: Mapping[str, tuple[Item | xlrecalc.ErrorValue, ...]]
    groups: Mapping[str, PivotGroup]
    show_values_row: bool
    auto_refresh: bool
    refresh_on_open: bool
    save_source_data: bool
    missing_items_limit: int | None
    row_headers: bool
    column_headers: bool
    banded_rows: bool
    banded_columns: bool
    autofit_columns: bool
    preserve_formatting: bool
    compact_indent: int
    pages_order: Literal["down_then_over", "over_then_down"]
    pages_per_line: int
    sort_using_custom_lists: bool
    show_field_headers: bool
    show_expand_buttons: bool
    show_tooltips: bool
    classic_layout: bool
    sort_field_list: bool
    print_expand_buttons: bool
    print_titles: bool
    repeat_labels_on_pages: bool
    enable_show_details: bool
    alt_title: str | None
    alt_text: str | None
    row_header_caption: str | None
    grand_total_caption: str | None
    column_header_caption: str | None


# the forms that name an item of the base field
_ITEMED = {"percent_of", "difference_from", "percent_difference_from"}


_POSITION = re.compile(rb'<(?:\w+:)?pivotTableDefinition\b[^>]*?\sdataPosition="(\d+)"')


def position_of_values(part: bytes) -> int | None:
    """Where Σ Values last stood among its axis's fields, as a table's part keeps it."""
    found = _POSITION.search(part)
    return None if found is None else int(found[1])


def _source(table: xlio.PivotTable) -> str | None:
    from xlcraft._workbook import _quoted

    source = table.cache.source
    if source is None or source.type != "worksheet":
        return None
    if source.name:
        return source.name
    return f"{_quoted(source.sheet)}!{source.ref}" if source.sheet and source.ref else None


def _form(compact: bool | None, outline: bool | None) -> Form:
    return "tabular" if not outline else "compact" if compact else "outline"


def _data(field: xlio.PivotField) -> list[xlio.PivotItem]:
    """The items of a field, its totals left out."""
    return [i for i in field.items if i.type == "data"]


def _value(item: xlio.PivotItem) -> Any:
    return _pivots._engine(item.value)


def _groups(table: xlio.PivotTable) -> dict[int, PivotGroup]:
    """What each grouped field, by its place in the cache, is grouped by.

    A field's periods each have a field of their own but the finest, in some files, which the
    field itself holds.
    """
    cache = table.cache
    out: dict[int, PivotGroup] = {}
    ranges: dict[int, list[xlio.GroupRange]] = {}
    for k, f in enumerate(cache.fields):
        if f.group is None:
            continue
        base = k if f.group.base is None else f.group.base
        if not 0 <= base < len(cache.fields):
            continue
        if f.group.range is not None:
            ranges.setdefault(base, []).append(f.group.range)
        elif f.group.discrete and base not in out:
            out[base] = _by_hand(table, k, cache.fields[base], f.group)
    for base, held in ranges.items():
        by = [p for p in reversed(_pivots._PERIODS) if p in {r.group_by for r in held}]
        first = held[0]
        start = None if first.auto_start else first.start
        end = None if first.auto_end else first.end
        if not by:
            out[base] = PivotGroup("range", start, end, first.interval)
            continue
        step = first.interval if by == ["days"] and first.interval != 1 else None
        out[base] = PivotGroup(by[0] if len(by) == 1 else tuple(by), start, end, step)
    return out


def _by_hand(
    table: xlio.PivotTable, k: int, base: xlio.CacheField, group: xlio.FieldGroup
) -> PivotGroup:
    """The groups made by hand field ``k`` holds: those of items that are not the item itself."""
    names = {i.index: i.caption for i in _data(table.fields[k]) if i.caption is not None}
    groups: dict[str, list[Any]] = {}
    for n, value in enumerate(group.items):
        members = [base.items[j] for j, at in enumerate(group.discrete)
                   if at == n and j < len(base.items)]  # fmt: skip
        alone = len(members) == 1 and pivot.identity(_pivots._engine(members[0])) == (
            pivot.identity(_pivots._engine(value))
        )
        if members and not alone:
            groups[names.get(n, str(value))] = [_pivots._engine(v) for v in members]
    return PivotGroup("discrete", groups={n: tuple(v) for n, v in groups.items()})


def _criterion(text: Any) -> Any:
    """A comparison's text as the value Excel compares, or itself where it reads as none."""
    if not isinstance(text, str) or re.search(r"[*?~]", text):
        return text
    quoted = text.replace('"', '""')
    found = xlrecalc.evaluate(f'=VALUE("{quoted}")')
    return text if isinstance(found, xlrecalc.ErrorValue) else found


def _filters(table: xlio.PivotTable, names: Sequence[str], values: Sequence[str],
             date1904: bool) -> dict[str, list[PivotFilter]]:  # fmt: skip
    """The label, value and date filters by field; a timeline's, and one not read, left out."""
    out: dict[str, list[PivotFilter]] = {}
    every = set(names)
    for f in table.filters:
        if f.name is not None:  # a timeline's
            continue
        try:
            alone = dataclasses.replace(table, filters=(f,))
            found = _pivots._filters(alone, names, every, (), date1904)
        except ValueError:
            continue
        for name, rules in found.items():
            for r in rules:
                value1, value2 = r.value1, r.value2
                if r.kind.startswith("label_") and not r.match_shown_text:
                    value1, value2 = _criterion(value1), _criterion(value2)
                by = None
                if r.data_field is not None and r.kind.startswith("value_"):
                    by = values[r.data_field] if r.data_field < len(values) else None
                given: Any = (value1, value2)
                out.setdefault(name, []).append(
                    PivotFilter(r.kind, *given, by=by, whole_day=r.whole_day)
                )
    return out


def _pages(table: xlio.PivotTable, k: int) -> Any:
    """A report filter's ``page_items``."""
    items = _data(table.fields[k])
    page = next(p for p in table.page_fields if p.field == k)
    if page.item is not None and 0 <= page.item < len(items):
        one = _value(items[page.item])
        return one if one is not None else (None,)
    shown = [i for i in items if not i.hidden]
    return None if len(shown) == len(items) else tuple(_value(i) for i in shown)


def view_of(
    sheet: str, table: xlio.PivotTable, part: bytes, custom: Mapping[int, str], date1904: bool,
    viewer: Viewer,
) -> PivotTableView:  # fmt: skip
    """A table read; ``part``: its part, ``custom``: the workbook's number formats by id."""
    names = [f.name for f in table.cache.fields]
    values = [d.name for d in table.data_fields]
    groups = _groups(table)
    filters = _filters(table, names, values, date1904)
    pages = [p.field for p in table.page_fields]
    axis = [k for k in (*table.row_fields, *table.column_fields) if k >= 0]
    placed = [k for k in (*axis, *pages) if k < len(table.fields)]
    # a date filter is the dates' own, whichever of their fields is on the table
    for base in groups:
        mine = [k for k in axis if (g := table.cache.fields[k].group) and g.base == base]
        if base not in placed and names[base] in filters and mine:
            filters.setdefault(names[mine[-1]], []).extend(filters.pop(names[base]))
    forms = {_form(table.fields[k].compact, table.fields[k].outline) for k in axis}
    tops = {table.fields[k].subtotal_top for k in axis}
    form = forms.pop() if len(forms) == 1 else _form(table.compact, table.compact or table.outline)
    top = tops.pop() if len(tops) == 1 else True

    def sort(f: xlio.PivotField) -> Any:
        if f.sort_type == "manual":
            return None
        if f.sort_by is None or f.sort_by.data_field >= len(values):
            return f.sort_type
        at: dict[str, Any] = {}
        for i, n in f.sort_by.line:
            items = _data(table.fields[i]) if 0 <= i < len(names) else []
            if n < len(items):
                at[names[i]] = _value(items[n])
        return PivotSort(values[f.sort_by.data_field], f.sort_type == "descending", at or None)

    def code(number_format: int | None) -> str | None:
        return _pivots._code(number_format, custom, viewer)

    def plain(k: int, items: Sequence[xlio.PivotItem]) -> str | None:
        """A field's number format, or the one it shows its items in where it has none.

        Named only where its column has one, which a field built anew would take.
        """
        found = table.fields[k].number_format
        if found is not None or not table.cache.fields[k].number_format:
            return code(found)
        kinds = {type(i.value) for i in items if i.value is not None}
        if not kinds <= {float, int, dt.datetime}:
            return None  # texts: no number format shows
        return "m/d/yyyy" if dt.datetime in kinds else "General"

    def field(k: int, page: bool = False) -> PivotField:
        f = table.fields[k]
        functions = tuple(pivot.FILE_SUBTOTALS[s] for s in f.subtotals if s != "default")
        own: Form = _form(f.compact, f.outline)
        items = _data(f)
        place: Any = "top" if f.subtotal_top else "bottom"
        return PivotField(
            names[k], f.caption, functions or bool(f.subtotals),
            None if page or f.subtotal_top == top else place, sort(f),
            () if page else tuple(_value(i) for i in items if i.hidden),
            groups.get(k), f.repeat_labels, f.blank_line,
            None if page or own == form else own,
            bool(f.show_all), plain(k, items), _pages(table, k) if page else None,
            () if page else tuple(filters.get(names[k], ())),
            tuple(_value(i) for i in items if not i.show_details),
            {_value(i): i.caption for i in items if i.caption is not None},
            include_new_items=f.include_new_items, page_break=f.page_break,
        )  # fmt: skip

    def value(d: xlio.DataField) -> PivotValue:
        shown = pivot.FILE_SHOW_AS.get(d.show_data_as, "no_calculation")
        based = shown in _pivots._BASED and 0 <= d.base_field < len(names)
        item: Any = None
        if based and shown in _ITEMED:
            near = {at: word for word, at in _pivots._PREVIOUS_NEXT.items()}
            items = _data(table.fields[d.base_field])
            item = near.get(d.base_item)
            if item is None and 0 <= d.base_item < len(items):
                item = _value(items[d.base_item])
        usual = shown.startswith("percent") or table.cache.fields[d.field].number_format
        return PivotValue(
            names[d.field], pivot.FILE_DATA_FUNCTIONS[d.function], shown,
            names[d.base_field] if based else None, item, d.name,
            "General" if d.number_format is None and usual else code(d.number_format),
        )  # fmt: skip

    along: Literal["columns", "rows"] = "rows" if -2 in table.row_fields else "columns"
    fields = table.row_fields if along == "rows" else table.column_fields
    last = -2 not in fields or fields[-1] == -2
    boxes: dict[str, Any] = {
        n: bool(getattr(table.style, of, False)) for n, of in STYLE_BOXES.items()
    }
    plain_options: dict[str, Any] = {n: getattr(table, of) for n, of in TABLE_OPTIONS.items()}
    return PivotTableView(
        name=table.name, sheet=sheet, range=table.location.ref, source=_source(table),
        rows=tuple(field(k) for k in table.row_fields if k >= 0),
        columns=tuple(field(k) for k in table.column_fields if k >= 0),
        pages=tuple(field(k, True) for k in pages),
        values=tuple(value(d) for d in table.data_fields),
        form=form, subtotals_at="top" if top else "bottom",
        values_axis=along, values_position=None if last else fields.index(-2),
        style=(table.style.name if table.style is not None else None) or "",
        calculated_fields={f.name: f.formula for f in table.cache.fields if f.formula is not None},
        calculated_items=tuple(
            CalculatedItem(names[c.field], c.name, c.formula) for c in table.calculated_items
        ),
        items={names[k]: tuple(_value(i) for i in _data(table.fields[k])) for k in placed},
        groups={names[k]: g for k, g in groups.items()},
        auto_refresh=table.cache.auto_refresh,
        refresh_on_open=table.cache.refresh_on_load, save_source_data=table.cache.save_data,
        missing_items_limit=table.cache.missing_items_limit,
        pages_order="over_then_down" if table.pages_over_then_down else "down_then_over",
        **boxes, **plain_options,
    )  # fmt: skip


def off_table(
    table: xlio.PivotTable, part: bytes, custom: Mapping[int, str], date1904: bool,
    viewer: Viewer,
) -> dict[str, PivotField]:  # fmt: skip
    """The settings the file keeps of the fields off the table, by name."""
    on = {*table.row_fields, *table.column_fields, *(p.field for p in table.page_fields)}
    left = [k for k, f in enumerate(table.cache.fields) if k not in on and f.formula is None]
    if not left:
        return {}
    alone = dataclasses.replace(table, row_fields=tuple(left), column_fields=(), page_fields=())
    return {f.name: f for f in view_of("", alone, part, custom, date1904, viewer).rows}


def views(data: bytes, *, date1904: bool, viewer: Viewer) -> tuple[PivotTableView, ...]:
    """The workbook's pivot tables, sheet by sheet."""
    with zipfile.ZipFile(io.BytesIO(data)) as z, _reading.shared(data) as book:
        custom = dict(book.styles.number_formats)
        return tuple(
            view_of(sheet.name, table, z.read(table.part.lstrip("/")), custom, date1904, viewer)
            for sheet in book
            for table in sheet.pivot_tables
        )
