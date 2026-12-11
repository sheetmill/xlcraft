"""A pivot table of more values than xlio writes is refused, and nothing changes."""

import pytest

import xlcraft

COUNT = 2_240  # a side: 5,017,600 value cells, all but 2,240 of them empty


def test_too_many_values():
    with xlcraft.new(platform="windows") as book:
        rows = [["R", "C", "N"], *([f"r{k}", f"c{k}", k] for k in range(COUNT))]
        book["Sheet1"].set_values("A1", rows)
        sheet = book.create_sheet("P")
        source = f"Sheet1!A1:C{COUNT + 1}"
        sheet.add_pivot_table(source, "A3", rows=["R"], values=[("N", "sum")], name="PT")
        before = book.pivot_tables
        for edit in (
            lambda: sheet.change_pivot_table("PT", columns=["C"]),
            lambda: sheet.add_pivot_table(source, "H3", rows=["R"], columns=["C"],
                                          values=[("N", "sum")]),
        ):  # fmt: skip
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                edit()
            assert caught.value.code == "pivot.size"
            assert book.pivot_tables == before
