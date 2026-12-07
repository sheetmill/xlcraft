"""Data frames as cells, laid out as pandas' ``DataFrame.to_excel`` lays them out.

A frame is read through its own public methods, never by importing its package: a pandas frame
by ``columns``, ``index`` and ``itertuples``, a Polars frame by ``columns`` and ``iter_rows``.
Values convert as pandas 3.1 converts them for its Excel writers (``ExcelWriter._value_with_fmt``
and ``ExcelFormatter``): a missing value is an empty cell, an infinity the text ``inf`` or
``-inf``, a date ``YYYY-MM-DD``, a date and time ``YYYY-MM-DD HH:MM:SS``, a duration its days
under the format ``0``, a time and any other value its ``str``. The header row is unstyled, as
pandas 3 writes it.
"""

from __future__ import annotations

import datetime as dt
import math
from collections.abc import Iterator, Sequence
from decimal import Decimal
from typing import Any

from xlcraft._errors import UnsupportedError

DATE_FORMAT = "YYYY-MM-DD"
DATETIME_FORMAT = "YYYY-MM-DD HH:MM:SS"
DURATION_FORMAT = "0"

Cell = tuple[Any, str | None]  # a value and its number format


def _plain(value: Any) -> Any:
    """A NumPy scalar as the Python value it holds; anything else as it is."""
    if type(value).__module__ == "numpy" and hasattr(value, "item"):
        return value.item()
    return value


def cell(value: Any, na_rep: str = "", inf_rep: str = "inf") -> Cell:
    """A frame's value as pandas writes it into a cell, with its number format.

    A missing value is ``na_rep`` (empty: no value), an infinity ``inf_rep`` or ``-`` and it.

    Raises:
        ValueError: A date and time with a time zone, which pandas refuses for Excel.
    """
    value = _plain(value)
    missing = (None, None) if na_rep == "" else (na_rep, None)
    if value is None or type(value).__name__ in ("NAType", "NaTType"):
        return missing
    if isinstance(value, bool):
        return value, None
    if isinstance(value, int):
        return value, None
    if isinstance(value, float | Decimal):
        number = float(value)
        if math.isnan(number):
            return missing
        if math.isinf(number):
            return (inf_rep if number > 0 else f"-{inf_rep}"), None
        return (value if isinstance(value, float) else number), None
    if isinstance(value, dt.datetime):
        if value.tzinfo is not None:
            raise ValueError(
                "Excel does not support datetimes with timezones: remove the time zone first"
            )
        plain = dt.datetime(
            value.year, value.month, value.day, value.hour, value.minute, value.second,
            value.microsecond,
        )  # fmt: skip
        return plain, DATETIME_FORMAT
    if isinstance(value, dt.date):
        return dt.date(value.year, value.month, value.day), DATE_FORMAT
    if isinstance(value, dt.timedelta):
        return value.total_seconds() / 86400, DURATION_FORMAT
    return str(value), None


def _is_pandas(frame: Any) -> bool:
    return all(hasattr(frame, a) for a in ("columns", "index", "itertuples"))


def _is_polars(frame: Any) -> bool:
    return hasattr(frame, "columns") and hasattr(frame, "iter_rows")


def frame_cells(
    frame: Any,
    *,
    index: bool,
    header: bool,
    na_rep: str = "",
    inf_rep: str = "inf",
    index_label: str | None = None,
    columns: Sequence[Any] | None = None,
    sheet: str | None = None,
) -> tuple[int, int, Iterator[list[Cell]]]:
    """The frame's rows of cells as pandas lays them out, with the block's height and width.

    A pandas frame: the header row (``index_label``, else the index's name, over the index,
    then the column labels), then each row (its index value, then its values). A Polars frame
    has no index: the column names, then the rows. ``columns`` picks the columns written, in
    its order.

    Raises:
        KeyError: A name in ``columns`` the frame does not have, as pandas raises.
        TypeError: Not a pandas or Polars frame.
        UnsupportedError: ``frame.multi_index``: a pandas frame with several levels of columns
            or index, which pandas writes with merged cells and xlcraft does not yet.
    """

    def one(value: Any) -> Cell:
        return cell(value, na_rep, inf_rep)

    if columns is not None:
        if not _is_pandas(frame) and not _is_polars(frame):
            raise TypeError(f"not a pandas or Polars data frame: {type(frame).__name__}")
        names = list(frame.columns)
        if any(name not in names for name in columns):
            raise KeyError("Not all names specified in 'columns' are found")
        frame = (
            frame.reindex(columns=list(columns)) if _is_pandas(frame)
            else frame.select(list(columns))
        )  # fmt: skip
    if _is_pandas(frame):
        labels, rows_index = frame.columns, frame.index
        if getattr(labels, "nlevels", 1) > 1 or getattr(rows_index, "nlevels", 1) > 1:
            raise UnsupportedError(
                "frame.multi_index",
                "a frame with several levels of columns or index, which pandas writes with "
                "merged cells and xlcraft does not yet: nothing was changed",
                sheet=sheet,
            )
        labels = list(labels)
        corner = index_label if index_label else rows_index.names[0]
        height = len(rows_index) + (1 if header else 0)
        width = len(labels) + (1 if index else 0)

        def pandas_rows() -> Iterator[list[Cell]]:
            if header:
                # an index without a name or label leaves its corner empty, as pandas does
                first: list[Cell] = [(one(corner) if corner else (None, None))] if index else []
                yield first + [one(label) for label in labels]
            for values in frame.itertuples(index=True, name=None):
                own = values if index else values[1:]
                yield [one(v) for v in own]

        return height, width, pandas_rows()
    if _is_polars(frame):
        names = list(frame.columns)
        height = int(frame.height) + (1 if header else 0)

        def polars_rows() -> Iterator[list[Cell]]:
            if header:
                yield [one(name) for name in names]
            for values in frame.iter_rows():
                yield [one(v) for v in values]

        return height, len(names), polars_rows()
    raise TypeError(f"not a pandas or Polars data frame: {type(frame).__name__}")


def new_sheet_name(name: str, names: list[str]) -> str:
    """The name pandas' openpyxl engine gives a sheet when ``name`` is taken.

    The name followed by one more than the highest number any taken name of that form ends in
    (``Data`` taken: ``Data1``; ``Data1`` taken too: ``Data2``), ignoring case, spelled as given.
    """
    folded = name.casefold()
    highest = 0
    for taken in names:
        if taken.casefold().startswith(folded):
            rest = taken[len(name) :]
            if rest.isdigit():
                highest = max(highest, int(rest))
    return f"{name}{highest + 1}"
