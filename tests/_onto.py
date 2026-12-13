"""The whole destination of a block copied as a capture's job copies it, onto one cell."""

from __future__ import annotations

from xlcraft._refs import address, area, split_sheet


def onto(ref: str, at: str = "Data!A1") -> str:
    """``at`` grown to the size of the block ``ref``: the cells the paste replaces, given whole.

    A copy given one cell as its destination says which filled cells it replaced
    (``copy.replaces_cells``); the tests that copy a capture's changed source over the old
    one name the destination whole, as nobody needs telling there.
    """
    r1, c1, r2, c2 = area(split_sheet(ref)[1])
    sheet, cell = split_sheet(at)
    row, column = area(cell)[:2]
    end = address(row + r2 - r1, column + c2 - c1)
    return f"{sheet}!{address(row, column)}:{end}" if sheet else f"{address(row, column)}:{end}"
