"""The labels of a pivot table, which a value written over changes the table by.

Captures ``overwrites`` and ``overwrites_6``, both platforms. Excel takes a text typed over a label
as a change to the table: an item's caption, or the place of another item of the same field named;
the value's caption; the row labels' and column labels' headers; the grand totals' caption; a report
filter's caption or choice. The captures settle these on a table in the compact form with one row
field, at most one column field, one value and report filters one a line: :func:`label_at` reads
only that shape, and other cells or shapes are refused as any cell of a pivot table is.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Literal

import xlformat
import xlio

from xlcraft._viewer import Viewer

Role = Literal[
    "item", "caption", "row_header", "column_header", "grand_total", "page_label", "page_choice"
]


@dataclass(frozen=True, slots=True)
class Label:
    """A label cell of the table ``table``: its role, field and item.

    For an item or a report filter, the field by its index among the table's fields, and for an
    item, the item by its index among the field's items.
    """

    table: str
    role: Role
    field: int | None = None
    item: int | None = None


def _read(table: xlio.PivotTable) -> bool:
    """Whether ``table`` has the shape the captures settle."""
    rows, columns = table.row_fields, table.column_fields
    return (
        table.compact
        and not table.outline
        and not table.data_on_rows
        and len(rows) == 1
        and len(columns) <= 1
        and len(table.data_fields) == 1
        and table.show_field_headers
        and table.pages_per_line in (0, 1)
        and not table.pages_over_then_down
        and all(table.fields[f].compact for f in rows)
    )


def _box(ref: str) -> tuple[int, int, int, int]:
    from xlcraft._refs import area

    return area(ref)


def label_at(table: xlio.PivotTable, row: int, column: int) -> Label | None:
    """The label of ``table`` at (``row``, ``column``).

    ``None``: not a label the captures settle, a value cell, or a table of another shape.
    """
    if not _read(table):
        return None
    r1, c1, r2, c2 = _box(table.location.ref)
    pages = table.page_fields
    if pages and c1 <= column <= c1 + 1 and r1 - 1 - len(pages) <= row < r1 - 1:
        page = pages[row - (r1 - 1 - len(pages))]
        role: Role = "page_label" if column == c1 else "page_choice"
        return Label(table.name, role, field=page.field)
    if not (r1 <= row <= r2 and c1 <= column <= c2):
        return None
    header = r1 + table.location.first_data_row - 1  # the row above the values
    first = c1 + table.location.first_data_column  # the first column of values
    if table.column_fields:
        if (row, column) == (r1, c1):
            return Label(table.name, "caption")
        if (row, column) == (r1, first):
            return Label(table.name, "column_header")
        if row == header and column >= first:
            line = table.column_items[column - first]
            if line.type == "grand":
                return Label(table.name, "grand_total")
            if line.type == "data" and len(line.members) == 1:
                return Label(table.name, "item", table.column_fields[0], line.members[0])
            return None
    elif (row, column) == (header, first):
        return Label(table.name, "caption")
    if (row, column) == (header, c1):
        return Label(table.name, "row_header")
    if column == c1 and row > header:
        line = table.row_items[row - header - 1]
        if line.type == "grand":
            return Label(table.name, "grand_total")
        if line.type == "data" and len(line.members) == 1:
            return Label(table.name, "item", table.row_fields[0], line.members[0])
    return None


def shown(value: Any, viewer: Viewer) -> str:
    """The text a value given to a cell shows, as Excel names a label by it."""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        return xlformat.format_value(value, "General", **viewer.options)
    return str(value)


def item_text(table: xlio.PivotTable, field: int, item: int, viewer: Viewer) -> str:
    """The text an item of a field shows: its caption, or its value's."""
    found = table.fields[field].items[item]
    return (
        found.caption
        if found.caption is not None
        else shown(item_value(table, field, item), viewer)
    )


def item_value(table: xlio.PivotTable, field: int, item: int) -> Any:
    """The value of an item of a field, as :meth:`Sheet.change_pivot_field` names it."""
    return table.fields[field].items[item].value
