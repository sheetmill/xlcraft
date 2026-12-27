"""AutoFilter criteria, for :meth:`xlcraft.Sheet.filter_column`.

One class per kind of criterion in the filter button's menu: the checklist of values
(:class:`Values`), Custom AutoFilter's comparisons (:class:`Compare`), Top 10
(:class:`Top`), Above and Below Average, the date periods (:class:`DateDynamic`) and Filter by
Color (:class:`CellColor`, :class:`FontColor`). Which rows each keeps is Excel's rule, the same
on both platforms (captures ``autofilter_match`` and ``autofilter_record``):

- a cell is matched by its displayed text, leading and trailing spaces (U+0020) removed, where
  the menu lists values (:class:`Values`, :class:`Compare` ``"equal"`` without a wildcard): the
  number 1234.5 under ``#,##0.00`` is ``"1,234.50"``, not ``"1234.5"``; case is ignored and
  accents are not;
- wildcards (``*``, ``?``, ``~`` before either for itself) match text cells only, never a number,
  whatever it shows;
- ``"not_equal"`` without a wildcard and the ordered comparisons compare values as ``COUNTIF``
  does: numbers with numbers (dates are numbers), text with text;
- a merged cell's value counts in its first row only, the merge's other rows are blank.
"""

from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Literal

if TYPE_CHECKING:
    from xlcraft._styles import Color

__all__ = [
    "AboveAverage",
    "BelowAverage",
    "CellColor",
    "Compare",
    "Criterion",
    "DateDynamic",
    "DateGroup",
    "FontColor",
    "Icon",
    "Top",
    "Values",
]

Operator = Literal[
    "equal",
    "not_equal",
    "greater_than",
    "greater_than_or_equal",
    "less_than",
    "less_than_or_equal",
    "begins_with",
    "ends_with",
    "contains",
    "not_contains",
]
Period = Literal[
    "today", "yesterday", "tomorrow", "this_week", "last_week", "next_week", "this_month",
    "last_month", "next_month", "this_quarter", "last_quarter", "next_quarter", "this_year",
    "last_year", "next_year", "year_to_date", "q1", "q2", "q3", "q4", "january", "february",
    "march", "april", "may", "june", "july", "august", "september", "october", "november",
    "december",
]  # fmt: skip


@dataclass(frozen=True, slots=True)
class DateGroup:
    """A tick of the checklist's date tree: a year, a month of a year, or a day.

    Attributes:
        year: The year.
        month: The month (1-12), or ``None`` for the whole year.
        day: The day of the month, or ``None`` for the whole month (needs ``month``).
    """

    year: int
    month: int | None = None
    day: int | None = None


@dataclass(frozen=True, slots=True)
class Values:
    """The checklist: the rows whose cell shows one of ``values`` are kept.

    Attributes:
        values: The texts as the checklist lists them, each a cell's displayed text
            (``"1,234.50"``, ``"TRUE"``, ``"#N/A"``); a number or logical given is its General
            text (``5`` is ``"5"``). Case is ignored; ``*`` and ``?`` are themselves.
        blanks: Keep blank cells too ((Blanks) ticked).
        dates: Date cells (a number under a date format) kept by the date tree; when given,
            date cells are matched by these alone, other cells by ``values``.
    """

    values: Sequence[str | float | bool] = ()
    blanks: bool = False
    dates: Sequence[DateGroup] = field(default=())


@dataclass(frozen=True, slots=True)
class Compare:
    """Custom AutoFilter: one comparison, or two joined by ``join``.

    ``value`` is as typed into the dialog's box (``"5"``, ``"app*"``, ``"3/1/2025"``); ``*`` and
    ``?`` are wildcards for ``"equal"`` and ``"not_equal"``, ``~`` before either makes it itself.
    ``"begins_with"``, ``"ends_with"``, ``"contains"`` and ``"not_contains"`` are those
    comparisons with the wildcards added, as the dialog writes them.

    A text is read by the workbook's regional settings, as the box reads it: under Germany's
    ``"2,5"`` is two and a half and ``"2.5"`` the second of May. A number is the same in every
    region. ``"equal"`` keeps the rows whose cells show the value, and is saved as that text.
    """

    op: Operator
    value: str | float
    op2: Operator | None = None
    value2: str | float | None = None
    join: Literal["and", "or"] = "and"


@dataclass(frozen=True, slots=True)
class Top:
    """Top 10: the ``count`` largest (``bottom=True``: smallest) numbers, or ``count`` percent.

    Ties with the last kept are kept. Over the column's numbers in every row, rows hidden by
    hand included; text, logicals and blanks never kept.
    """

    count: float = 10
    percent: bool = False
    bottom: bool = False


@dataclass(frozen=True, slots=True)
class AboveAverage:
    """Numbers above the mean of the column's numbers (rows hidden by hand counted)."""


@dataclass(frozen=True, slots=True)
class BelowAverage:
    """Numbers below the mean of the column's numbers (rows hidden by hand counted)."""


@dataclass(frozen=True, slots=True)
class DateDynamic:
    """Date Filters' periods: dates (numbers under a date or time format) in ``period``.

    Periods are evaluated on the workbook's clock when the criterion is set (``now=`` of
    :func:`xlcraft.open`, or the system's), as Excel evaluates them when it filters; rows are not
    refiltered later. Weeks run Sunday to Saturday; ``"q1"`` to ``"q4"`` and ``"january"`` to
    ``"december"`` are in any year.
    """

    period: Period


@dataclass(frozen=True, slots=True)
class CellColor:
    """Filter by Color, cell color: the cells whose fill shows ``color``; ``None`` is No Fill.

    The color a cell shows counts: its own fill, or a conditional format's.
    """

    color: Color | None


@dataclass(frozen=True, slots=True)
class FontColor:
    """Filter by Color, font color: the cells whose text shows ``color``.

    ``None`` is Automatic. The color a cell shows counts, a conditional format's included.
    """

    color: Color | None


@dataclass(frozen=True, slots=True)
class Icon:
    """Filter by Color, cell icon: refused for now (``filter.icon``)."""

    icon_set: str
    index: int | None


Criterion = (
    Values
    | Compare
    | Top
    | AboveAverage
    | BelowAverage
    | DateDynamic
    | CellColor
    | FontColor
    | Icon
)
"""Any of the criteria."""
