"""Where Excel asks before an edit, xlcraft makes the edit as given and says so (capture
``overwrites_5``, Excel for Windows): a sort beside filled lines, a copy that grows from one cell.
"""

from __future__ import annotations

import pytest

import xlcraft


def _said(book: xlcraft.Workbook, code: str) -> list[xlcraft.Notice]:
    return [n for n in book.notices if n.code == code]


@pytest.mark.parametrize(("given", "by_columns", "neighbors"), [
    ("A2:A4", False, "B"),  # data in the next column, as the capture's Sort Warning
    ("B2:B4", False, "A C"),
    ("A2:C4", False, None),  # the whole list
    ("A1:C1", True, "2"),  # a row's columns, data in the row below
])  # fmt: skip
def test_a_sort_beside_filled_lines(given: str, by_columns: bool, neighbors: str | None) -> None:
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [[3, "c", 30], [1, "a", 10], [2, "b", 20], [4, "d", 40]])
        sheet.sort_range(given, [1 if by_columns else given[0]], by_columns=by_columns)
        said = _said(book, "sort.neighbor")
        assert [n.context["neighbors"] for n in said] == ([neighbors] if neighbors else [])
        if neighbors:
            assert said[0].outcome == "kept"
            assert said[0].cells == (given,)


def test_the_neighbors_stay_as_they_were() -> None:
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [[3, "c"], [1, "a"], [2, "b"]])
        sheet.sort_range("A1:A3", ["A"])
        assert sheet.values("A1:B3") == [[1, "c"], [2, "a"], [3, "b"]]


@pytest.mark.parametrize(("destination", "told"), [
    ("B2", True),  # one cell: the block takes B2:B3, filled
    ("B2:B3", False),  # the whole destination given
    ("D9", False),  # one cell, nothing filled there
])  # fmt: skip
def test_a_copy_grown_from_one_cell(destination: str, told: bool) -> None:
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [[1, "x"], [2, "y"], [3, "z"]])
        sheet.copy_range("A1:A2", destination)
        said = _said(book, "copy.replaces_cells")
        assert bool(said) == told
        if told:
            assert (said[0].cells, said[0].count, said[0].outcome) == (("B2", "B3"), 2, "changed")
            assert sheet.values("B2:B3") == [[1], [2]]


def test_one_cell_copied_onto_one_cell_says_nothing() -> None:
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [[1, "x"]])
        sheet.copy_range("A1", "B1")
        assert _said(book, "copy.replaces_cells") == []
