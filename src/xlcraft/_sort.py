"""Sorting a range as Data > Sort does: the keys and the order (private module but ``SortKey``)."""

from __future__ import annotations

from collections.abc import Callable, Sequence
from dataclasses import dataclass
from typing import Literal

import xlrecalc

from xlcraft._refs import CellValue, column_number

__all__ = ["SortKey", "order"]

SortBy = Literal["values", "cell_color", "font_color", "icon"]


@dataclass(frozen=True, init=False)
class SortKey:
    """One key of :meth:`Sheet.sort_range`: a column of the sheet (a row with ``by_columns``).

    Args:
        column: The key's column, as a letter (``"B"``) or a number (``2``); with
            ``by_columns``, its row number. A column of the sheet, never a header's text.
        descending: Largest first (Z to A); blanks stay last either way, as in Excel.
        by: What the key orders by: ``"values"`` (the cells' values). ``"cell_color"``,
            ``"font_color"`` and ``"icon"`` are refused for now (``sort.color_key``).
        custom_list: A custom list's items in their order (``["Low", "Medium", "High"]``, or
            Excel's ``Jan`` to ``Dec``): values equal to an item, case aside, sort by its place,
            before every other value.
    """

    column: str | int
    descending: bool
    by: SortBy
    custom_list: tuple[str, ...] | None

    def __init__(
        self,
        column: str | int,
        *,
        descending: bool = False,
        by: SortBy = "values",
        custom_list: Sequence[str] | None = None,
    ) -> None:
        if by not in ("values", "cell_color", "font_color", "icon"):
            raise ValueError(f"by must be values, cell_color, font_color or icon: {by!r}")
        if isinstance(custom_list, str):
            raise ValueError("custom_list is a sequence of items, not one text")
        object.__setattr__(self, "column", column)
        object.__setattr__(self, "descending", bool(descending))
        object.__setattr__(self, "by", by)
        object.__setattr__(self, "custom_list", None if custom_list is None else tuple(custom_list))


def key_line(key: SortKey, by_columns: bool) -> int:
    """The sheet line a key names: a column number, or with ``by_columns`` a row number."""
    given = key.column
    if by_columns:
        if isinstance(given, bool) or not (
            isinstance(given, int) or (isinstance(given, str) and given.isdigit())
        ):
            raise ValueError(f"a key of a sort by columns is a row number: {given!r}")
        return int(given)
    if isinstance(given, bool):
        raise ValueError(f"not a column: {given!r}")
    return column_number(given)


def order(
    count: int,
    keys: Sequence[SortKey],
    value: Callable[[int, SortKey], CellValue],
    *,
    case_sensitive: bool,
    platform: object,
) -> list[int]:
    """The lines (from 0) in the order Data > Sort leaves them, ``value(line, key)`` each value.

    xlrecalc's :func:`~xlrecalc.sort_key` orders the values, with what Data > Sort does apart
    (capture ``sort_order``, both platforms): every error ties with every other, a descending
    key keeps tied values in their order, and blanks go last either way. Keys apply first to
    last: a stable sort by each from the last.
    """
    lines = list(range(count))
    for key in reversed(keys):
        custom = list(key.custom_list) if key.custom_list is not None else None
        values = {line: value(line, key) for line in lines}

        def sort_key(
            line: int,
            custom: list[str] | None = custom,
            values: dict[int, CellValue] = values,
        ) -> tuple[object, ...]:
            v = values[line]
            if isinstance(v, xlrecalc.ErrorValue):
                v = xlrecalc.ErrorValue.NA  # every error ties
            return xlrecalc.sort_key(
                v,
                platform=platform,  # type: ignore[arg-type]
                case_sensitive=case_sensitive,
                custom_list=custom,
            )

        filled = [line for line in lines if values[line] is not None]
        blanks = [line for line in lines if values[line] is None]
        lines = sorted(filled, key=sort_key, reverse=key.descending) + blanks
    return lines
