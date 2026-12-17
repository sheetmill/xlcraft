"""A date and time with a time zone is refused up front, as a cell's value is."""

from __future__ import annotations

import datetime as dt

import pytest

import xlcraft

AWARE = dt.datetime(2026, 1, 5, 12, 0, tzinfo=dt.UTC)
NAIVE = dt.datetime(2026, 1, 5, 12, 0)


def _book(path):
    with xlcraft.new() as book:
        book["Sheet1"].set_values(
            "A1", [["Date", "Amount"]] + [[dt.datetime(2026, m, 3), m * 10] for m in range(1, 7)]
        )
        book.save(path)


@pytest.mark.parametrize("when", [NAIVE, AWARE], ids=["naive", "aware"])
def test_open_and_new_take_a_naive_clock_only(tmp_path, when):
    path = tmp_path / "data.xlsx"
    _book(path)
    if when.tzinfo is None:
        with xlcraft.open(path, now=when) as book:
            book.save(tmp_path / "out.xlsx")
        with xlcraft.new(now=when) as book:
            book.save(tmp_path / "new.xlsx")
        return
    with pytest.raises(ValueError, match="no time zone: give now= as a naive datetime"):
        xlcraft.open(path, now=when)
    with pytest.raises(ValueError, match="no time zone: give now= as a naive datetime"):
        xlcraft.new(now=when)


GROUP = ("group", lambda when: xlcraft.PivotGroup("months", start=when), "a group's bound")
FILTER = ("filters", lambda when: [xlcraft.PivotFilter("date_after", when)], "a filter's date")


@pytest.mark.parametrize(("setting", "given", "what"), [GROUP, FILTER], ids=["group", "filter"])
def test_a_pivot_table_takes_naive_dates_only(tmp_path, setting, given, what):
    path = tmp_path / "data.xlsx"
    _book(path)
    with xlcraft.open(path, on_notice="ignore") as book:
        sheet = book["Sheet1"]
        field = xlcraft.PivotField("Date", **{setting: given(AWARE)})
        with pytest.raises(ValueError, match=f"{what} holds no time zone"):
            sheet.add_pivot_table("Sheet1!A1:B7", "E3", rows=[field], values=[("Amount", "sum")])
        assert book.pivot_tables == ()  # nothing was made
        sheet.add_pivot_table(
            "Sheet1!A1:B7", "E3", rows=["Date"], values=[("Amount", "sum")], name="PT"
        )
        with pytest.raises(ValueError, match=f"{what} holds no time zone"):
            sheet.change_pivot_field("PT", "Date", **{setting: given(AWARE)})
        sheet.change_pivot_field("PT", "Date", **{setting: given(NAIVE)})
        book.save(tmp_path / "out.xlsx")
