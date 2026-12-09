"""Sorting a range as Data > Sort does: the keys and the order (private module but ``SortKey``)."""

from __future__ import annotations

import re
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from typing import Literal

import xlrecalc

from xlcraft._refs import CellValue, column_number
from xlcraft._styles import ThemeColor

__all__ = ["SortKey", "order"]

SortBy = Literal["values", "cell_color", "font_color", "icon"]
# Excel's icon sets and their icons' count (Conditional Formatting > Icon Sets)
ICON_SETS = {
    "3Arrows": 3, "3ArrowsGray": 3, "3Flags": 3, "3TrafficLights1": 3, "3TrafficLights2": 3,
    "3Signs": 3, "3Symbols": 3, "3Symbols2": 3, "3Stars": 3, "3Triangles": 3, "4Arrows": 4,
    "4ArrowsGray": 4, "4RedToBlack": 4, "4Rating": 4, "4TrafficLights": 4, "5Arrows": 5,
    "5ArrowsGray": 5, "5Rating": 5, "5Quarters": 5, "5Boxes": 5,
}  # fmt: skip


@dataclass(frozen=True, init=False)
class SortKey:
    """One key of :meth:`Sheet.sort_range`: a column of the sheet (a row with ``by_columns``).

    Args:
        column: The key's column, as a letter (``"B"``) or a number (``2``); with
            ``by_columns``, its row number. A column of the sheet, never a header's text.
        descending: Largest first (Z to A); blanks stay last either way, as in Excel. For a
            key by color or icon, the cells with it go to the bottom instead of the top (Excel's
            "On Bottom"), as the object model's ``Order`` maps it.
        by: What the key orders by: ``"values"`` (the cells' values), ``"cell_color"`` (the
            color a cell's fill shows, a conditional format's included), ``"font_color"`` (its
            font's color) or ``"icon"`` (the icon a conditional format's icon set shows): the
            cells with ``color`` or ``icon`` go on top (or on the bottom), the others after
            them, each group in its order before.
        custom_list: A custom list's items in their order (``["Low", "Medium", "High"]``, or
            Excel's ``Jan`` to ``Dec``): values equal to an item, case aside, sort by its place,
            before every other value.
        color: With ``by="cell_color"`` or ``"font_color"``, the color (``"#FF0000"``), one
            per key, as Data > Sort takes it.
        icon: With ``by="icon"``, the icon: its set as Excel names it and its place in the set
            from 1, the icon of the lowest values (``("3Arrows", 1)``: the red down arrow).
    """

    column: str | int
    descending: bool
    by: SortBy
    custom_list: tuple[str, ...] | None
    color: str | ThemeColor | None
    icon: tuple[str, int] | None

    def __init__(
        self,
        column: str | int,
        *,
        descending: bool = False,
        by: SortBy = "values",
        custom_list: Sequence[str] | None = None,
        color: str | ThemeColor | None = None,
        icon: tuple[str, int] | None = None,
    ) -> None:
        if by not in ("values", "cell_color", "font_color", "icon"):
            raise ValueError(f"by must be values, cell_color, font_color or icon: {by!r}")
        if isinstance(custom_list, str):
            raise ValueError("custom_list is a sequence of items, not one text")
        if by != "values" and custom_list is not None:
            raise ValueError("a custom list goes with a key by values")
        if by in ("cell_color", "font_color"):
            if color is None or icon is not None:
                raise ValueError(f"a key by {by.replace('_', ' ')} takes a color and no icon")
            if isinstance(color, str) and not re.fullmatch(r"#?[0-9A-Fa-f]{6}", color):
                raise ValueError(f"not a color: {color!r} (write '#RRGGBB')")
        elif by == "icon":
            if icon is None or color is not None:
                raise ValueError("a key by icon takes an icon and no color")
            icon = (icon[0], icon[1])
            if icon[0] not in ICON_SETS:
                raise ValueError(f"not an icon set: {icon[0]!r} ({', '.join(ICON_SETS)})")
            if isinstance(icon[1], bool) or not 1 <= icon[1] <= ICON_SETS[icon[0]]:
                raise ValueError(f"{icon[0]} has icons 1 to {ICON_SETS[icon[0]]}: {icon[1]!r}")
        elif color is not None or icon is not None:
            raise ValueError("a key by values takes no color or icon")
        object.__setattr__(self, "column", column)
        object.__setattr__(self, "descending", bool(descending))
        object.__setattr__(self, "by", by)
        object.__setattr__(self, "custom_list", None if custom_list is None else tuple(custom_list))
        object.__setattr__(self, "color", color)
        object.__setattr__(self, "icon", icon)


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
    has: Callable[[int, SortKey], bool] | None = None,
) -> list[int]:
    """The lines (from 0) in the order Data > Sort leaves them, ``value(line, key)`` each value.

    ``has(line, key)``: the line's cell shows a color or icon key's color or icon; those lines
    go first (last when the key is descending), each group in its order before (capture
    ``sort_color``, both platforms).

    xlrecalc's :func:`~xlrecalc.sort_key` orders the values, with what Data > Sort does apart
    (capture ``sort_order``, both platforms): every error ties with every other, a descending
    key keeps tied values in their order, and blanks go last either way. Keys apply first to
    last: a stable sort by each from the last.
    """
    lines = list(range(count))
    for key in reversed(keys):
        if key.by != "values":
            assert has is not None
            hits = {line: has(line, key) for line in lines}
            lines = sorted(lines, key=lambda line: hits[line] == key.descending)
            continue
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


def icons(values: Sequence[object], over: Sequence[object], icon_set: object) -> list[int | None]:
    """The icon (from 0, the lowest values') an icon set shows for each of ``values``.

    ``over``: the values of every cell the conditional format covers, which its percent
    thresholds are taken over. Numbers alone get an icon. Thresholds of types ``percent`` and
    ``num`` only (capture ``sort_color``: percent).

    Raises:
        ValueError: A threshold of another type, or custom icons.
    """
    rule = icon_set
    if getattr(rule, "custom", False):
        raise ValueError("an icon set with icons chosen one by one")
    numbers = [v for v in over if isinstance(v, int | float) and not isinstance(v, bool)]
    low, high = (min(numbers), max(numbers)) if numbers else (0.0, 0.0)
    limits: list[tuple[float, bool]] = []
    for cfvo in getattr(rule, "cfvos", ()):
        if cfvo.type not in ("percent", "num"):
            raise ValueError(f"an icon set threshold of type {cfvo.type}")
        given = float(cfvo.value or 0)
        at = low + (high - low) * given / 100 if cfvo.type == "percent" else given
        limits.append((at, cfvo.gte))
    count = len(limits)
    out: list[int | None] = []
    for v in values:
        if not isinstance(v, int | float) or isinstance(v, bool):
            out.append(None)
            continue
        k = 0
        for i, (at, gte) in enumerate(limits[1:], start=1):
            if v >= at if gte else v > at:
                k = i
        out.append(count - 1 - k if getattr(rule, "reverse", False) else k)
    return out
