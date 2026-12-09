"""The fields and values :meth:`xlcraft.Sheet.add_pivot_table` takes (private module).

Each mirrors a setting of Excel's PivotTable Field Settings and Value Field Settings dialogs, with
xlrecalc's names for functions and Show Values As forms. A setting that takes a value or several
takes a ``str`` as one value and only a list or tuple as several.
"""

from __future__ import annotations

import datetime as dt
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from typing import Any, Literal

__all__ = ["PivotField", "PivotGroup", "PivotSort", "PivotValue"]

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
    """

    by: str
    descending: bool = False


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
        end: The last group's end; ``None`` for the field's largest value, likewise.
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
class PivotValue:
    """A value field (Value Field Settings).

    Args:
        field: The source column it summarizes (or a calculated field).
        function: How: ``"sum"``, ``"count"``, ``"average"``, ``"max"``, ``"min"``,
            ``"product"``, ``"count_numbers"``, ``"stdev"``, ``"stdevp"``, ``"var"`` or
            ``"varp"``.
        show_as: Show Values As, in xlrecalc's words (``"no_calculation"``,
            ``"percent_of_grand_total"``, ``"difference_from"``, ...).
        base_field: The base field, for the forms that take one.
        base_item: The base item: one of its values, or ``"previous"`` or ``"next"``.
        name: The value field's name; ``None`` for Excel's (``"Sum of Amount"``).
        number_format: Its values' number format, a code or a built-in id; ``None`` for what
            Excel gives it (capture ``pivot_show_as_formats``): ``0.00%`` for a form that shows a
            percentage, else the source column's.
    """

    field: str
    function: str
    show_as: str = "no_calculation"
    base_field: str | None = None
    base_item: Item = None
    name: str | None = None
    number_format: str | int | None = None


@dataclass(frozen=True, slots=True)
class PivotField:
    """A row, column or report-filter field with its settings (Field Settings).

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
        show_items_with_no_data: Items with no data shown (``pivot.shape`` where one has none:
            its lines are not written yet).
        number_format: Its items' number format, a code or a built-in id: a field of numbers
            or dates only (Excel refuses one on a field holding text: ``pivot.number_format``).
        page_items: A report filter's item shown, or several; ``None`` shows all.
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
