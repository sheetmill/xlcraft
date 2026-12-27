"""The fields and values :meth:`xlcraft.Sheet.add_pivot_table` takes (private module).

Each mirrors a setting of Excel's PivotTable Field Settings and Value Field Settings dialogs, with
xlrecalc's names for functions and Show Values As forms. A setting that takes a value or several
takes a ``str`` as one value and only a list or tuple as several.
"""

from __future__ import annotations

import datetime as dt
import enum
from collections.abc import Mapping, Sequence
from dataclasses import KW_ONLY, dataclass, field
from typing import Any, Final, Literal

from xlrecalc import pivot

__all__ = [
    "UNCHANGED",
    "CalculatedItem",
    "PivotField",
    "PivotFilter",
    "PivotGroup",
    "PivotSort",
    "PivotValue",
    "Unchanged",
]


class Unchanged(enum.Enum):
    """The type of :data:`xlcraft.UNCHANGED`."""

    UNCHANGED = "UNCHANGED"

    def __repr__(self) -> str:
        return "UNCHANGED"

    def __bool__(self) -> Literal[False]:
        """False, so that ``new or UNCHANGED`` passes what there is to change."""
        return False


UNCHANGED: Final = Unchanged.UNCHANGED
"""A setting left as the pivot table has it: the default of every one of
:meth:`xlcraft.Sheet.change_pivot_table`'s, to give on purpose (``style=new or UNCHANGED``)."""

Item = str | float | int | bool | dt.datetime | None
"""An item of a field: a value its source column holds."""


def several(given: Any) -> tuple[Any, ...]:
    """``given`` as a tuple: a list or tuple as its values, anything else (a ``str`` too) as one."""
    if isinstance(given, list | tuple):
        return tuple(given)
    return (given,)


@dataclass(frozen=True, slots=True)
class PivotSort:
    """A field's items sorted by a value field's values (More Sort Options > by a value).

    Args:
        by: The value field's name as the table shows it (``"Sum of Amount"``).
        descending: Largest first.
        at: The other axis's items whose values order them, one for each of its fields from the
            outermost (``{"Year": 2024}``): the dialog's "Values in selected column" (or row).
            ``None``: the grand total's.
    """

    by: str
    descending: bool = False
    at: Mapping[str, Item] | None = None


@dataclass(frozen=True, slots=True)
class PivotFilter:
    """A filter on a row or column field (its menu's Label, Value and Date Filters).

    A field takes a label or a date filter and, beside it, a value filter: both apply, the label
    or date filter first. Excel refuses a second one of either (the object model; its menus drop
    the first, which xlcraft never does), a label filter on a field of dates and a date filter on
    a field without any.

    Args:
        kind: What it compares, in xlrecalc's words. Labels: ``"label_equals"``,
            ``"label_begins_with"``, ``"label_contains"``, ``"label_greater_than"``,
            ``"label_between"``, ... Values: ``"value_greater_than"``, ``"value_between"``, ...,
            and Top 10: ``"value_top_items"``, ``"value_top_percent"``, ``"value_top_sum"`` and
            ``"value_bottom_..."``. Dates: ``"date_equals"``, ``"date_before"``,
            ``"date_between"``, ..., or relative to the day it is applied, ``"date_today"``,
            ``"date_this_week"``, ``"date_last_month"``, ``"date_year_to_date"``, ..., or in any
            year ``"date_quarter_1"``, ``"date_january"``, ...
        value1: What it compares with: a text (``*``, ``?`` and ``~`` as wildcards), a number or a
            date for labels, a number for values (a Top 10's count, percentage or sum), a date for
            dates; none for the relative ones. A date and time holds no time zone, as a cell's
            does: a naive ``datetime``.
        value2: The second, for the ``between`` kinds.

            For ``"label_equals"`` the type decides what is compared, a choice Excel's menu guesses
            from what is typed: a text matches the text the table shows (``"50%"`` every item shown
            so), a number or a date the item's value, however it is shown (``0.5``). A
            ``"label_does_not_equal"`` by a number or a date compares values too; by a text, Excel's
            files hold one form alone, which compares by value a text that reads as one (``"50%"``
            as 0.5) and by the text shown any other.

            A text is read by the workbook's regional settings where Excel's dialog reads it so
            (capture ``region_labels``): in Excel for Windows, on a field whose items are numbers
            alone, by the kinds that compare (``"label_greater_than"``, ``"label_between"``,
            ``"label_does_not_equal"``, ...). Under Germany's settings ``"1,5"`` is one and a half
            there. On a field that holds a text or a date too, and in Excel for Mac on any field,
            ``"1,5"`` is compared as a text with the texts shown, without a warning: give a number
            or a date, which are the same in every region. The kinds that match a part of the text
            take a text as given, and look for a number or a date as the region shows it: 1.5 as
            ``1,5``.
        by: For a value or Top 10 filter, the value field whose totals it compares, by the name
            the table shows (``"Sum of Amount"``).
        whole_day: The dialog's "Whole Days": a record's time of day ignored. Off, as the dialog
            opens (xlrecalc's capture ``pivot_whole_day``, both platforms), the dates are compared
            with their times: over dates with times, ``"date_equals"`` keeps a day's midnight
            alone and ``"date_between"`` leaves out the last day's later times. Whole days take
            dates without a time.
    """

    kind: pivot.FilterKind
    value1: str | float | dt.date | None = None
    value2: str | float | dt.date | None = None
    _: KW_ONLY
    by: str | None = None
    whole_day: bool = False


@dataclass(frozen=True, slots=True)
class PivotGroup:
    """A field's items grouped, as PivotTable Analyze > Group Selection makes them.

    The fields grouping adds go where Excel puts them (capture ``pivot_group_build``, both
    platforms): on the grouped field's axis, at its place among that axis's fields. Naming one in
    ``rows``, ``columns`` or ``pages`` puts it there instead, as dragging it would, and sets it.

    - Dates by periods: a field per period, ``Years (Date)``, ``Quarters (Date)``, ``Months
      (Date)``, the coarsest outermost, the finest innermost, the date itself on no axis. The
      :class:`PivotField`'s own settings go to the finest of those it places.
    - By hand: a field named as a repeated header is (``Item2``), just outside the field
      itself, which stays. An item in no group is its own group there.
    - Numbers in steps: no field added; the items are the steps.

    Args:
        by: ``"range"`` (numbers in steps of ``step``), a date period (``"seconds"``,
            ``"minutes"``, ``"hours"``, ``"days"``, ``"months"``, ``"quarters"``, ``"years"``) or
            a tuple of periods, or ``"discrete"`` (items grouped by hand, ``groups``).
        start: The first group's start; ``None`` for the field's smallest value, followed on
            each refresh.
        end: The last group's end; ``None`` for the field's largest value, likewise. A date
            bound holds no time zone, as a cell's date does: a naive ``datetime``.
        step: The step: a number for ``"range"``, a whole number of days for ``"days"`` alone.
        groups: With ``"discrete"``, each group's name and its items (two or more: Excel
            makes no group of one), in the order the groups are made. Excel numbers the groups
            ``Group1``, ``Group2``; another name is kept as the group's caption, as typing over
            it keeps it.
    """

    by: str | tuple[str, ...]
    start: float | dt.datetime | None = None
    end: float | dt.datetime | None = None
    step: float | None = None
    groups: Mapping[str, Sequence[Item]] | None = None


@dataclass(frozen=True, slots=True)
class CalculatedItem:
    """A calculated item: an item of a field computed from others (Insert Calculated Item).

    Args:
        field: The field it is an item of, a row or column field.
        name: Its name, which none of the field's items has.
        formula: Its formula, with or without a leading ``=``, over the field's items by name
            (``"=East+West"``), by field and name (``"Region[East]"``), or by place among the
            items shown (``"Region[1]"``, or from its own, ``"Region[-1]"``).
    """

    field: str
    name: str
    formula: str


@dataclass(frozen=True, slots=True)
class PivotValue:
    """A value field (Value Field Settings).

    Args:
        field: The source column it summarizes (or a calculated field).
        function: How: ``"sum"``, ``"count"``, ``"average"``, ``"max"``, ``"min"``,
            ``"product"``, ``"count_numbers"``, ``"stdev"``, ``"stdevp"``, ``"var"`` or
            ``"varp"`` (``xlrecalc.pivot.SummaryFunction``).
        show_as: Show Values As, in xlrecalc's words (``"no_calculation"``,
            ``"percent_of_grand_total"``, ``"difference_from"``, ...).
        base_field: The base field, for the forms that take one.
        base_item: The base item: one of the base field's items, or ``"(previous)"`` or
            ``"(next)"``, as Excel's list shows them.
        name: The value field's name; ``None`` for Excel's (``"Sum of Amount"``).
        number_format: Its values' number format, a code or a built-in id; ``None`` for what
            Excel gives it (capture ``pivot_show_as_formats``): ``0.00%`` for a form that shows a
            percentage, else the source column's.
    """

    field: str
    function: pivot.SummaryFunction
    show_as: pivot.ShowAs = "no_calculation"
    base_field: str | None = None
    base_item: Item = None
    name: str | None = None
    number_format: str | int | None = None


@dataclass(frozen=True, slots=True)
class PivotField:
    """A row, column or report-filter field with its settings (Field Settings).

    It gives the field's whole settings. Given to :meth:`xlcraft.Sheet.change_pivot_table` for a
    field the table has, ``PivotField("Product", subtotals=False)`` also shows Product's hidden
    items again and drops its sort: what is not given is as a new field has it. To change one
    setting, use :meth:`xlcraft.Sheet.change_pivot_field`; to keep them all, give the field's name
    alone.

    Args:
        name: The source column (or a field grouping adds).
        caption: The field's name in the table; ``None`` for the column's.
        subtotals: ``True`` for automatic, ``False`` for none, or a function or several
            (``"sum"``, ``("sum", "average")``, xlrecalc's names).
        subtotals_at: ``"top"`` or ``"bottom"`` of each group; ``None`` for the table's.
        sort: ``"ascending"`` or ``"descending"`` by its own items, or a :class:`PivotSort` by a
            value field; ``None`` keeps the order Excel builds.
        hidden_items: An item or several filtered out.
        group: Its items grouped (:class:`PivotGroup`).
        repeat_labels: Its item labels repeated on every line.
        blank_line: A blank line after each item.
        form: ``"compact"``, ``"outline"`` or ``"tabular"``; ``None`` for the table's.
        show_items_with_no_data: Items with no data shown, with empty values (groups no record
            falls in too).
        number_format: Its items' number format, a code or a built-in id: a field of numbers
            or dates only (Excel refuses one on a field holding text: ``pivot.number_format``).
        page_items: A report filter's item shown, or several; ``None`` shows all.
        filters: Its label, value and date filters (:class:`PivotFilter`), on a row or column
            field.
        collapsed_items: An item or several whose details are hidden (Expand/Collapse): one line
            with the item's totals. An innermost field has no details, so there it shows nothing
            until a field comes inside it.
        item_captions: Items shown by other names, each by its value (``{"East": "Eastern"}``),
            as typing over one renames it. Filters, sorts and the other settings find the item by
            either name.
        include_new_items: "Include new items in manual filter" (Field Settings): an item new in
            the source is shown at a refresh though others are hidden by hand. Off, as Excel has
            it, such an item is hidden.
        page_break: "Insert page break after each item" (Field Settings > Layout & Print), on an
            outer row field: each group prints on a page of its own.
        item_order: Items in an order by hand, as dragging them sets it: these first, the others
            after them as they are. Not beside ``sort``, which orders them all.
    """

    name: str
    caption: str | None = None
    subtotals: bool | str | Sequence[str] = True
    subtotals_at: Literal["top", "bottom"] | None = None
    sort: Literal["ascending", "descending"] | PivotSort | None = None
    hidden_items: Item | Sequence[Item] = ()
    group: PivotGroup | None = None
    repeat_labels: bool = False
    blank_line: bool = False
    form: Literal["compact", "outline", "tabular"] | None = None
    show_items_with_no_data: bool = False
    number_format: str | int | None = None
    page_items: Item | Sequence[Item] | None = field(default=None)
    filters: Sequence[PivotFilter] = ()
    collapsed_items: Item | Sequence[Item] = ()
    item_captions: Mapping[Item, str] = field(default_factory=dict)
    item_order: Sequence[Item] = ()
    include_new_items: bool = False
    page_break: bool = False


TABLE_OPTIONS = {
    "grand_totals_for_rows": "column_grand_totals",  # the file's names, crossed
    "grand_totals_for_columns": "row_grand_totals",
    "empty_text": "empty_text", "show_empty": "show_empty", "error_text": "error_text",
    "merge_labels": "merge_labels", "allow_multiple_filters": "multiple_field_filters",
    "show_values_row": "show_values_row", "autofit_columns": "autofit_columns",
    "preserve_formatting": "preserve_formatting", "show_field_headers": "show_field_headers",
    "show_expand_buttons": "show_expand_buttons", "show_tooltips": "show_tooltips",
    "classic_layout": "classic_layout", "enable_show_details": "enable_show_details",
    "sort_field_list": "sort_field_list", "sort_using_custom_lists": "custom_list_sort",
    "pages_per_line": "pages_per_line", "compact_indent": "compact_indent",
    "print_expand_buttons": "print_expand_buttons", "print_titles": "print_titles",
    "repeat_labels_on_pages": "repeat_labels_on_pages", "alt_title": "alt_title",
    "alt_text": "alt_text", "row_header_caption": "row_header_caption",
    "grand_total_caption": "grand_total_caption", "column_header_caption": "column_header_caption",
}  # fmt: skip
"""A table's own options, by xlio's names for them; ``pages_order`` beside them."""
STYLE_BOXES = {
    "row_headers": "show_row_headers", "column_headers": "show_column_headers",
    "banded_rows": "show_row_stripes", "banded_columns": "show_column_stripes",
}  # fmt: skip
"""The PivotTable Style Options' boxes, by xlio's names for them."""
