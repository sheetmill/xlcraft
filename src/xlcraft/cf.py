"""Conditional format rules, for :meth:`xlcraft.Sheet.add_conditional_format`.

One class per kind of rule in Excel's New Formatting Rule dialog. Rules that format the cells
they match take the format as keywords (``font=``, ``fill=``, ``border=``, ``number_format=``,
:class:`xlcraft.Font` and its siblings, as :meth:`xlcraft.Sheet.format` takes them) and
``stop_if_true``; color scales, data bars and icon sets draw instead. Every default is the
dialog's.

Values and formulas given as text are as typed into the dialog, with a leading ``=``
(``"=$B$1"``, ``"=A1>3"``), relative to the range's top-left cell.
"""

from __future__ import annotations

import datetime as dt
from dataclasses import KW_ONLY, dataclass
from typing import TYPE_CHECKING, Literal

if TYPE_CHECKING:
    from xlcraft._styles import Border, Color, Fill, Font

__all__ = [
    "AboveAverage",
    "Blanks",
    "CellIs",
    "ColorScale",
    "DataBar",
    "DateOccurring",
    "Duplicate",
    "Errors",
    "Formula",
    "IconSet",
    "NoBlanks",
    "NoErrors",
    "Rule",
    "Stop",
    "Text",
    "Top10",
    "Unique",
]

Value = float | dt.date | dt.time | str
"""A number, a date or time, or a formula as typed (``"=$B$1"``)."""


@dataclass(frozen=True, kw_only=True)
class Rule:
    """The format a matching rule applies, and whether lower rules are then skipped.

    Attributes:
        font: The font changes; ``None`` changes none.
        fill: The fill, or ``None``.
        border: The borders, or ``None``.
        number_format: The number format's code or built-in id, or ``None``.
        stop_if_true: Lower-priority rules are skipped where this one matches.
    """

    font: Font | None = None
    fill: Fill | Color | None = None
    border: Border | None = None
    number_format: str | int | None = None
    stop_if_true: bool = False


@dataclass(frozen=True)
class CellIs(Rule):
    """Cells whose value compares with ``value`` (and, between, ``value2``) by ``operator``."""

    operator: Literal[
        "between",
        "not_between",
        "equal",
        "not_equal",
        "greater_than",
        "less_than",
        "greater_than_or_equal",
        "less_than_or_equal",
    ]
    value: Value
    value2: Value | None = None


@dataclass(frozen=True)
class Formula(Rule):
    """Cells for which ``formula`` (as typed, ``"=A1>3"``) is true."""

    formula: str


@dataclass(frozen=True)
class Text(Rule):
    """Cells whose text ``operator`` ``text``."""

    operator: Literal["contains", "not_contains", "begins_with", "ends_with"]
    text: str


@dataclass(frozen=True)
class DateOccurring(Rule):
    """Cells whose date falls in ``period``, counted from today."""

    period: Literal[
        "yesterday",
        "today",
        "tomorrow",
        "last_7_days",
        "last_week",
        "this_week",
        "next_week",
        "last_month",
        "this_month",
        "next_month",
    ]


@dataclass(frozen=True)
class Blanks(Rule):
    """Blank cells (empty, or only spaces)."""


@dataclass(frozen=True)
class NoBlanks(Rule):
    """Cells that are not blank."""


@dataclass(frozen=True)
class Errors(Rule):
    """Cells holding an error."""


@dataclass(frozen=True)
class NoErrors(Rule):
    """Cells holding no error."""


@dataclass(frozen=True)
class Duplicate(Rule):
    """Cells whose value appears more than once in the range."""


@dataclass(frozen=True)
class Unique(Rule):
    """Cells whose value appears once in the range."""


@dataclass(frozen=True)
class Top10(Rule):
    """The ``rank`` highest values (``bottom``: lowest; ``percent``: ``rank`` percent of them)."""

    rank: int = 10
    bottom: bool = False
    percent: bool = False


@dataclass(frozen=True)
class AboveAverage(Rule):
    """Values above the range's average (``below``; ``equal`` includes it; ``std_dev`` away)."""

    below: bool = False
    equal: bool = False
    std_dev: int | None = None


StopKind = Literal["min", "max", "number", "percent", "percentile", "formula"]


@dataclass(frozen=True)
class Stop:
    """A point of a color scale, data bar or icon set: how its value is taken, and its color.

    ``kind`` is ``"min"`` or ``"max"`` (the range's lowest or highest value, with no
    ``value``), or ``"number"``, ``"percent"``, ``"percentile"`` or ``"formula"`` with one.
    """

    kind: StopKind
    value: Value | None = None
    color: Color | None = None


@dataclass(frozen=True)
class ColorScale:
    """Cells colored along two or three :class:`Stop` points (a 2-Color or 3-Color Scale).

    A point without a color takes the dialog's color for its place on the workbook's platform.
    """

    stops: tuple[Stop, ...]

    @classmethod
    def two(cls) -> ColorScale:
        """The dialog's 2-Color Scale: lowest value orange, highest light yellow."""
        return cls((Stop("min"), Stop("max")))

    @classmethod
    def three(cls) -> ColorScale:
        """The dialog's 3-Color Scale: lowest, the 50th percentile, highest.

        Its colors are the dialog's on the workbook's platform: red, yellow and green on
        Windows; orange, yellow and light yellow on the Mac. A point without a color takes the
        dialog's color for its place.
        """
        return cls((Stop("min"), Stop("percentile", 50), Stop("max")))


@dataclass(frozen=True)
class DataBar:
    """A bar in each cell, its length from ``min`` to ``max``."""

    _: KW_ONLY
    color: Color = "#638EC6"
    min: Stop | None = None
    max: Stop | None = None
    gradient: bool = False
    border: bool = False
    show_value: bool = True
    direction: Literal["context", "left_to_right", "right_to_left"] = "context"


@dataclass(frozen=True)
class IconSet:
    """An icon in each cell, chosen by thresholds (``stops``, one for each icon after the first)."""

    _: KW_ONLY
    style: str = "3_traffic_lights_1"
    stops: tuple[Stop, ...] | None = None
    reverse: bool = False
    show_value: bool = True
