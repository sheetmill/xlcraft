"""Data validation rules, for :meth:`xlcraft.Sheet.add_data_validation`.

One class per choice of the Allow box in Excel's Data Validation dialog. Every rule takes the
dialog's Input Message and Error Alert settings as keywords, their defaults the dialog's: blanks
allowed, the input message and the error alert shown, the alert a Stop.

Values are numbers, dates and times, or formulas as typed into the dialog, with a leading ``=``
(``"=$B$1"``), relative to the range's top-left cell.
"""

from __future__ import annotations

import datetime as dt
from collections.abc import Sequence
from dataclasses import KW_ONLY, dataclass
from typing import Literal

__all__ = [
    "Custom",
    "Date",
    "Decimal",
    "List",
    "Operator",
    "Rule",
    "TextLength",
    "Time",
    "WholeNumber",
]

Operator = Literal[
    "between",
    "not_between",
    "equal",
    "not_equal",
    "greater_than",
    "less_than",
    "greater_than_or_equal",
    "less_than_or_equal",
]
"""How a value is compared with the rule's bounds; ``"between"`` and ``"not_between"`` take two."""

Value = float | dt.date | dt.time | str
"""A bound: a number, a date or time, or a formula as typed (``"=$B$1"``)."""


@dataclass(frozen=True, kw_only=True)
class Rule:
    """The settings every rule shares: the dialog's Settings, Input Message and Error Alert tabs.

    Attributes:
        allow_blank: An empty cell passes (Ignore blank).
        show_input: The input message shows when a cell is selected.
        input_title: The input message's title (at most 32 characters).
        input_message: Its text (at most 255 characters).
        show_error: The error alert shows when a value fails.
        error_title: The alert's title (at most 32 characters).
        error_message: Its text (at most 225 characters).
        error_style: ``"stop"`` refuses the value, ``"warning"`` and ``"information"`` let the
            person keep it.
    """

    allow_blank: bool = True
    show_input: bool = True
    input_title: str | None = None
    input_message: str | None = None
    show_error: bool = True
    error_title: str | None = None
    error_message: str | None = None
    error_style: Literal["stop", "warning", "information"] = "stop"


@dataclass(frozen=True)
class _Bounded(Rule):
    operator: Operator
    value: Value
    value2: Value | None = None


@dataclass(frozen=True)
class WholeNumber(_Bounded):
    """Whole numbers, bounded by ``operator``, ``value`` and (between) ``value2``."""


@dataclass(frozen=True)
class Decimal(_Bounded):
    """Numbers, bounded by ``operator``, ``value`` and (between) ``value2``."""


@dataclass(frozen=True)
class Date(_Bounded):
    """Dates, bounded by ``operator``, ``value`` and (between) ``value2``."""


@dataclass(frozen=True)
class Time(_Bounded):
    """Times of day, bounded by ``operator``, ``value`` and (between) ``value2``."""


@dataclass(frozen=True)
class TextLength(_Bounded):
    """Texts whose length is bounded by ``operator``, ``value`` and (between) ``value2``."""


@dataclass(frozen=True)
class List(Rule):
    """One of a list: texts (``["Open", "Closed"]``), or a formula naming cells (``"=$A$1:$A$5"``).

    ``in_cell_dropdown`` shows the arrow that lists the values beside the cell.
    """

    values: Sequence[str] | str
    _: KW_ONLY
    in_cell_dropdown: bool = True


@dataclass(frozen=True)
class Custom(Rule):
    """Values for which ``formula`` (as typed, ``"=A1>0"``) is true."""

    formula: str
