"""Rows, columns and blocks of values as callers give them (private)."""

from __future__ import annotations

import datetime as dt
import re
from collections.abc import Iterable, Iterator

import xlformat
import xlrecalc

__all__ = [
    "MAX_COLUMN",
    "MAX_ROW",
    "CellValue",
    "Line",
    "PlatformName",
    "Rows",
    "address",
    "area",
    "cell_position",
    "column_number",
    "row_number",
    "rows_of",
    "split_sheet",
]

MAX_ROW = 1_048_576
MAX_COLUMN = 16_384

CellValue = int | float | str | bool | dt.datetime | dt.date | dt.time | xlrecalc.ErrorValue | None
"""A value a cell can be given: a number, a text, a logical, a date or time, an error, or
``None`` for an empty cell."""

Rows = Iterable[Iterable[CellValue]]
"""A block of values: any iterable of rows, each any iterable of values (generators included).
A row that is itself a ``str`` is refused."""

Line = int | str
"""A row or a column: a number from 1 (``8``, ``3``) or its text (``"8"``, ``"C"``)."""

PlatformName = str | xlformat.Platform | None
"""Which Excel: ``"windows"`` (the default), ``"mac"``, or an :class:`xlformat.Platform`."""


def row_number(row: Line) -> int:
    """The row ``row`` names, from 1.

    Raises:
        ValueError: Not a row of a sheet (``0``, ``"A"``, past row 1,048,576).
        TypeError: Neither an ``int`` nor a ``str``.
    """
    if isinstance(row, bool) or not isinstance(row, int | str):
        raise TypeError(f"a row is an int or a str, not {type(row).__name__}")
    if isinstance(row, str):
        text = row.strip()
        if not text.isdigit() or not text.isascii():
            raise ValueError(f"not a row: {row!r}")
        number = int(text)
    else:
        number = row
    if not 1 <= number <= MAX_ROW:
        raise ValueError(f"a row is from 1 to {MAX_ROW:,}: {row!r}")
    return number


def column_number(column: Line) -> int:
    """The column ``column`` names, from 1 (``"A"`` and ``1`` are the first).

    A text may be the column's letters, in either case, or its number (``"3"``).

    Raises:
        ValueError: Not a column of a sheet (``0``, ``"A1"``, past column XFD).
        TypeError: Neither an ``int`` nor a ``str``.
    """
    if isinstance(column, bool) or not isinstance(column, int | str):
        raise TypeError(f"a column is an int or a str, not {type(column).__name__}")
    if isinstance(column, int):
        number = column
    else:
        text = column.strip()
        if text.isascii() and text.isdigit():
            number = int(text)
        elif text.isascii() and text.isalpha() and len(text) <= 3:
            number = 0
            for letter in text.upper():
                number = number * 26 + ord(letter) - ord("A") + 1
        else:
            raise ValueError(f"not a column: {column!r}")
    if not 1 <= number <= MAX_COLUMN:
        raise ValueError(f"a column is from 1 (A) to {MAX_COLUMN:,} (XFD): {column!r}")
    return number


def rows_of(rows: Rows) -> Iterator[Iterator[CellValue]]:
    """Each row of ``rows`` as an iterator, read lazily.

    Raises:
        TypeError: ``rows`` is a ``str``, or one of its rows is (a ``str`` is a value, so a row
            of text would otherwise be split into its characters).
    """
    if isinstance(rows, str | bytes):
        raise TypeError("rows must be an iterable of rows, not a str")
    for index, row in enumerate(rows):
        if isinstance(row, str | bytes):
            raise TypeError(
                f"row {index} is a str, not an iterable of values: write [{row!r}] for one cell"
            )
        yield iter(row)


_CELL = re.compile(r"\$?([A-Za-z]{1,3})\$?([0-9]{1,7})")


def cell_position(ref: str) -> tuple[int, int]:
    """A cell's (row, column), from 1, from its address (``"B2"``, ``"$B$2"``).

    Raises:
        ValueError: Not the address of one cell of a sheet.
    """
    m = _CELL.fullmatch(ref.strip()) if isinstance(ref, str) else None
    if m is None:
        raise ValueError(f"not a cell: {ref!r}")
    return row_number(m[2]), column_number(m[1])


def area(ref: str) -> tuple[int, int, int, int]:
    """A range's first and last (row, column), from 1: ``"B2:D10"``, ``"B2"``, ``"B:D"``, ``"3:5"``.

    A whole column runs over every row, a whole row over every column.

    Raises:
        ValueError: Not a range of a sheet.
    """
    if not isinstance(ref, str):
        raise ValueError(f"not a range: {ref!r}")
    first, _, last = ref.strip().partition(":")
    last = last or first
    try:
        (r1, c1), (r2, c2) = cell_position(first), cell_position(last)
    except ValueError:
        try:
            c1, c2 = column_number(first.strip("$")), column_number(last.strip("$"))
            if first.strip("$").isdigit():
                raise ValueError(ref) from None
            r1, r2 = 1, MAX_ROW
        except ValueError:
            try:
                r1, r2 = row_number(first.strip("$")), row_number(last.strip("$"))
            except (ValueError, TypeError):
                raise ValueError(f"not a range: {ref!r}") from None
            c1, c2 = 1, MAX_COLUMN
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


def split_sheet(ref: str) -> tuple[str | None, str]:
    """A reference's sheet name (``None`` when it names none) and its cells: ``"'Q 1'!B2"``.

    Raises:
        ValueError: A sheet name that is not written as Excel writes one.
    """
    if not isinstance(ref, str) or "!" not in ref:
        return None, ref
    ref = ref.strip()
    if ref.startswith("'"):
        end = ref.rfind("'!")
        if end < 1:
            raise ValueError(f"not a reference: {ref!r}")
        name, cells = ref[1:end], ref[end + 2 :]
        if "'" in name.replace("''", ""):
            raise ValueError(f"not a sheet name: {ref!r}")
        return name.replace("''", "'"), cells
    name, _, cells = ref.rpartition("!")
    if not name or "'" in name or "!" in name:
        raise ValueError(f"not a reference: {ref!r}")
    return name, cells


def address(row: int, column: int) -> str:
    """The A1 address of (row, column)."""
    letters = ""
    while column:
        column, rem = divmod(column - 1, 26)
        letters = chr(ord("A") + rem) + letters
    return f"{letters}{row}"
