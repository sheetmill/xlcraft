"""The PivotTable Options of a table's copy of the source data, its cache."""

from __future__ import annotations

import pytest

import xlcraft
from xlcraft import UnsupportedError

ROWS = [["Region", "Amount"], ["East", 1], ["West", 2], ["North", 3]]


def _book():
    book = xlcraft.new()
    book["Sheet1"].set_values("A1", ROWS)
    book.create_sheet("P")
    return book


def _add(book, cell="A3", **given):
    values = [("Amount", "sum")]
    return book["P"].add_pivot_table("Sheet1!A1:B4", cell, rows=["Region"], values=values, **given)


def _options(book):
    return [
        (t.refresh_on_open, t.save_source_data, t.missing_items_limit) for t in book.pivot_tables
    ]


def test_they_are_excels_by_default_and_kept_in_the_file(tmp_path):
    with _book() as book:
        _add(book)
        assert _options(book) == [(False, True, None)]
        book["P"].change_pivot_table("PivotTable1", refresh_on_open=True, missing_items_limit=0)
        book.save(tmp_path / "out.xlsx")
    with xlcraft.open(tmp_path / "out.xlsx") as book:
        assert _options(book) == [(True, True, 0)]
        book["P"].change_pivot_table("PivotTable1", missing_items_limit=None)
        assert _options(book) == [(True, True, None)]


def test_a_table_is_built_with_them():
    with _book() as book:
        _add(book, refresh_on_open=True, save_source_data=False, missing_items_limit=1_048_576)
        assert _options(book) == [(True, False, 1_048_576)]
        assert book["P"].values("A3:B7")[-1] == ["Grand Total", 6.0]


def test_a_new_table_shares_a_copy_only_with_the_options_it_asks_for():
    with _book() as book:
        _add(book, refresh_on_open=True)
        _add(book, "D3")  # as the copy has it
        _add(book, "G3", refresh_on_open=True)
        _add(book, "J3", refresh_on_open=False)
        assert [o[0] for o in _options(book)] == [True, True, True, False]
        book["P"].change_pivot_table("PivotTable1", refresh_on_open=False, missing_items_limit=0)
        assert _options(book) == [(False, True, 0)] * 3 + [(False, True, None)]


def test_a_table_saved_without_its_data_is_changed_after_a_refresh():
    with _book() as book:
        name = _add(book, save_source_data=False)
        with pytest.raises(UnsupportedError) as caught:
            book["P"].change_pivot_table(name, form="tabular")
        assert caught.value.code == "pivot.source"
        book.refresh_pivots()
        assert _options(book) == [(False, False, None)]


@pytest.mark.parametrize(("limit", "kept"), [(0, False), (None, True)])
def test_items_gone_from_the_source_are_kept_to_the_limit(limit, kept):
    with _book() as book:
        _add(book, missing_items_limit=limit)
        book["Sheet1"].set("A4", "South")
        book.refresh_pivots()
        (table,) = book.pivot_tables
        assert ("North" in table.items["Region"]) is kept


@pytest.mark.parametrize("limit", [-1, 1_048_577])
def test_a_limit_out_of_range_is_refused(limit):
    with _book() as book:
        with pytest.raises(ValueError, match="missing_items_limit"):
            _add(book, missing_items_limit=limit)
        assert book.pivot_tables == ()


def test_the_notice_of_an_old_table_names_the_option(tmp_path):
    with _book() as book:
        _add(book)
        book["Sheet1"].set("B2", 10)
        with pytest.warns(xlcraft.EditNoticeWarning, match="refresh_on_open=True"):
            book.save(tmp_path / "out.xlsx")
        book["P"].change_pivot_table("PivotTable1", refresh_on_open=True)
        book.save(tmp_path / "out.xlsx")
        assert [n.code for n in book.notices] == ["pivot.left_to_excel"]
