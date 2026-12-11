"""The PivotTable Options dialog's settings and the Style Options' boxes, in a build, a change and
the view. How a refresh follows them is xlio's capture ``pivot_table_options``, both platforms."""

from __future__ import annotations

import pytest

import xlcraft
from xlcraft import PivotField, RefusedError

# each option set against Excel's default
OPTIONS = {
    "row_headers": (False, True), "column_headers": (False, True), "banded_rows": (True, False),
    "banded_columns": (True, False), "autofit_columns": (False, True),
    "preserve_formatting": (False, True), "compact_indent": (3, 1),
    "pages_order": ("over_then_down", "down_then_over"), "pages_per_line": (2, 0),
    "sort_using_custom_lists": (False, True), "show_field_headers": (False, True),
    "show_expand_buttons": (False, True), "show_tooltips": (False, True),
    "classic_layout": (True, False), "sort_field_list": (True, False),
    "print_expand_buttons": (True, False), "print_titles": (True, False),
    "repeat_labels_on_pages": (False, True), "enable_show_details": (False, True),
    "alt_title": ('Sales & "more"', None), "alt_text": ("By region", None),
}  # fmt: skip


def _book(**given):
    book = xlcraft.new()
    rows = [["Region", "Month", "Channel", "Amount"], ["East", "Jan", "Web", 1],
            ["West", "Feb", "Shop", 2], ["East", "Apr", "Web", 3]]  # fmt: skip
    book["Sheet1"].set_values("A1", rows)
    book.create_sheet("P")
    given = {"rows": ["Region", PivotField("Month", sort="ascending")], **given}
    book["P"].add_pivot_table("Sheet1!A1:D4", "A6", values=[("Amount", "sum")], **given)
    return book


@pytest.mark.parametrize("option", OPTIONS)
def test_an_option_is_set_by_a_build_and_by_a_change_alike(tmp_path, option):
    value, default = OPTIONS[option]
    with _book(**{option: value}) as built, _book() as changed:
        assert getattr(changed.pivot_tables[0], option) == default
        changed["P"].change_pivot_table("PivotTable1", **{option: value})
        for book, name in ((built, "built"), (changed, "changed")):
            book.refresh_pivots()
            book.save(tmp_path / f"{name}.xlsx")
            assert book.notices == ()
    found = []
    for name in ("built", "changed"):
        with xlcraft.open(tmp_path / f"{name}.xlsx") as book:
            (table,) = book.pivot_tables
            assert getattr(table, option) == value
            found.append((table, book["P"].values("A1:F16")))
            book["P"].change_pivot_table("PivotTable1", **{option: default})
            assert getattr(book.pivot_tables[0], option) == default
    assert found[0] == found[1]


def test_custom_lists_order_the_months_unless_turned_off():
    plain = {"sort_using_custom_lists": False}
    for given, months in (({}, ["Jan", "Apr"]), (plain, ["Apr", "Jan"])):
        with _book(**given) as book:
            assert [r[0] for r in book["P"].values("A8:A9")] == months


def test_report_filters_run_over_then_down():
    pages = ["Region", "Month", "Channel"]
    with _book(rows=[], pages=pages, pages_order="over_then_down", pages_per_line=2) as book:
        at = {v: k for k, r in enumerate(book["P"].values("A1:H8")) for v in r if v in pages}
        rows = [at[n] for n in pages]
        assert rows[0] == rows[1] != rows[2]


def test_the_classic_layout_is_tabular():
    with _book(classic_layout=True) as book:
        assert book.pivot_tables[0].form == "tabular"
    with _book() as book:
        sheet = book["P"]
        with pytest.raises(ValueError, match="classic layout"):
            sheet.change_pivot_table("PivotTable1", classic_layout=True, form="outline")
        sheet.change_pivot_table("PivotTable1", classic_layout=True)
        assert book.pivot_tables[0].form == "tabular"


def test_show_details_is_refused_where_the_table_turns_it_off():
    with _book(enable_show_details=False) as book:
        with pytest.raises(RefusedError) as caught:
            book["P"].show_details("B7")
        assert caught.value.code == "pivot.drill_disabled"


def test_a_page_break_after_each_item():
    with _book(rows=[PivotField("Region", page_break=True), "Month"]) as book:
        assert [f.page_break for f in book.pivot_tables[0].rows] == [True, False]
        book["P"].change_pivot_field("PivotTable1", "Region", page_break=False)
        assert [f.page_break for f in book.pivot_tables[0].rows] == [False, False]


@pytest.mark.parametrize(
    "given", [{"compact_indent": 128}, {"compact_indent": -1}, {"pages_per_line": 1.5},
              {"pages_order": "across"}],
)  # fmt: skip
def test_a_setting_out_of_its_range_is_refused(given):
    with _book() as book:
        before = book.pivot_tables
        for call in (
            lambda: book["P"].change_pivot_table("PivotTable1", **given),
            lambda: book["P"].add_pivot_table(
                "Sheet1!A1:D4", "H6", rows=["Region"], values=[("Amount", "sum")], **given
            ),
        ):
            with pytest.raises(ValueError, match=next(iter(given))):
                call()
        assert book.pivot_tables == before
