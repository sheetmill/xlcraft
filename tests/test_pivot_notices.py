"""What a pivot table's change reports: what it took with it, the cells in its way; and the new
items it does not leave out silently."""

from __future__ import annotations

import re
import zipfile

import pytest
from capture import archives
from capture.pivot_add_values import BUILT, CASES, table

import xlcraft
from xlcraft import PivotField, PivotFilter, PivotSort, PivotValue

ROWS = [
    ["Region", "Product", "Amount"],
    ["East", "A", 1], ["West", "B", 2], ["East", "C", 3], ["North", "A", 4],
]  # fmt: skip
SUM = "Sum of Amount"


def _book(rows, values=(("Amount", "sum"), ("Amount", "max"))):
    book = xlcraft.new(platform="windows")
    book["Sheet1"].set_values("A1", ROWS)
    sheet = book.create_sheet("P")
    sheet.add_pivot_table("Sheet1!A1:C5", "A3", rows=rows, values=list(values), name="PT")
    return book, sheet


def _dressed():
    top = PivotFilter("value_top_items", 2, by=SUM)
    return _book([
        PivotField("Region", filters=[top]), PivotField("Product", sort=PivotSort(SUM)),
    ])  # fmt: skip


def test_a_value_removed_names_the_sorts_and_filters_that_go_with_it():
    book, sheet = _dressed()
    with book:
        last = book.pivot_tables[0].values[1].name
        sheet.change_pivot_table("PT", values=[last])
        (notice,) = book.notices
        assert (notice.code, notice.outcome, notice.sheet) == ("pivot.lost", "changed", "P")
        assert notice.count == 2
        assert notice.context["lost"] == (
            "the sort of 'Product' by 'Sum of Amount'; the filter of 'Region' by 'Sum of Amount'"
        )
        found = book.pivot_tables[0]
        assert found.rows[0].filters == ()
        assert found.rows[1].sort is None


def test_what_the_caller_names_is_not_reported():
    book, sheet = _dressed()
    with book:
        last = book.pivot_tables[0].values[1].name
        sheet.change_pivot_table("PT", rows=[PivotField("Region"), "Product"])
        assert book.notices == ()
        sheet.change_pivot_table("PT", rows=["Region", PivotField("Product")], values=[last])
        assert book.notices == ()


def test_a_second_change_adds_its_losses_to_the_first():
    book, sheet = _book(
        [PivotField("Region", sort=PivotSort(SUM)), PivotField("Product")],
        [("Amount", "sum"), ("Amount", "max"), ("Amount", "min")],
    )
    with book:
        names = [v.name for v in book.pivot_tables[0].values]
        sheet.change_pivot_field("PT", "Product", sort=PivotSort(names[1]))
        sheet.change_pivot_table("PT", values=names[1:])
        sheet.change_pivot_table("PT", values=names[2:])
        (notice,) = book.notices
        assert notice.count == 2
        assert "'Region' by 'Sum of Amount'" in notice.message
        assert f"'Product' by {names[1]!r}" in notice.message


def test_on_notice_is_called_for_each_change():
    seen = []
    book, sheet = _dressed()
    book._on_notice = seen.append
    with book:
        sheet.change_pivot_table("PT", values=[book.pivot_tables[0].values[1].name])
        assert [n.code for n in seen] == ["pivot.lost"]


@pytest.mark.parametrize("again", ["refresh", "change"])
def test_filled_cells_collapse_the_table_until_they_are_cleared(again):
    book, sheet = _book(["Region"], [("Amount", "sum")])
    with book:
        sheet.set("D5", "in the way")
        wanted = [SUM, ("Amount", "max"), ("Product", "count")]
        assert sheet.change_pivot_table("PT", values=wanted) == "A3"
        assert str(sheet.value("A3")) == "#SPILL!"
        assert sheet.value("D5") == "in the way"
        (notice,) = book.notices
        assert (notice.code, notice.cells, notice.count) == ("pivot.blocked", ("D5",), 1)
        assert notice.context == {"table": "PT", "range": "A3:D7"}
        assert sheet.refresh_pivot("PT") == "A3"
        assert len(book.notices) == 1
        sheet.clear("D5")
        if again == "refresh":
            assert sheet.refresh_pivot("PT") == "A3:D7"
        else:
            assert sheet.change_pivot_table("PT", values=wanted[:1]) == "A3:B7"


def _takes_new(path, on):
    """The workbook with "Include new items in manual filter" on for Region."""
    with zipfile.ZipFile(path) as old:
        held = {n: old.read(n) for n in old.namelist()}
    part = next(n for n in held if n.startswith("xl/pivotTables/pivotTable"))
    if on:
        held[part] = re.sub(
            rb"<pivotField ", b'<pivotField includeNewItemsInFilter="1" ', held[part], count=1
        )
    with zipfile.ZipFile(path, "w") as new:
        for name, data in held.items():
            new.writestr(name, data)


@pytest.mark.parametrize(
    ("on", "hidden", "shown"),
    [(True, ["West"], True), (True, [], True), (False, ["West"], False)],
)
@pytest.mark.parametrize("how", ["file", "build", "change"])
def test_new_items_beside_a_manual_filter(tmp_path, on, hidden, shown, how):
    """Shown where Field Settings' "Include new items in manual filter" is on."""
    field = PivotField("Region", hidden_items=hidden, include_new_items=on and how == "build")
    book, sheet = _book([field], [("Amount", "sum")])
    path = tmp_path / "in.xlsx"
    with book:
        if how == "change" and on:
            sheet.change_pivot_field("PT", "Region", include_new_items=True)
        book.save(path)
    if how == "file":
        _takes_new(path, on)
    with xlcraft.open(path) as book:
        assert book.pivot_tables[0].rows[0].include_new_items is on
        book["Sheet1"].set("A2", "South")
        book["P"].refresh_pivot("PT")
        (view,) = book.pivot_tables
        assert ("South" in [r[0].value for r in book["P"].cells(view.range)]) is shown


FUNCTIONS = {"Region": "count", "Item": "count", "Num": "sum"}


@pytest.mark.parametrize("case", list(CASES))
def test_a_field_on_an_axis_is_added_to_the_values(tmp_path, case):
    """As the field list's Add to Values adds it (capture ``pivot_add_values``, Windows)."""
    recorded = (archives.CAPTURES / "windows" / "pivot_add_values.tsv").read_text(encoding="utf-8")
    lines = [x.split("\t", 1)[1] for x in recorded.splitlines() if x.startswith(f"{case}\t")]
    with xlcraft.open(BUILT) as book:
        sheet = book["Pivot"]
        name = book.pivot_tables[0].name
        added = [(f, FUNCTIONS[f]) for f in CASES[case]]
        sheet.change_pivot_table(name, values=[SUM, *added])
        assert book.notices == ()
        book.save(tmp_path / "out.xlsx")
    ours = table(tmp_path / "out.xlsx")
    assert ours == lines[1:]


def test_a_field_the_source_lost_is_named():
    book, sheet = _book([PivotField("Region"), PivotField("Product")], [("Amount", "sum")])
    with book:
        book["Sheet1"].set("B1", "Article")
        sheet.refresh_pivot("PT")
        (notice,) = book.notices
        assert (notice.code, notice.count) == ("pivot.lost", 1)
        assert notice.context["lost"] == "'Product' from the table, which its source no longer has"


def test_a_table_given_another_source_says_which_slicer_it_leaves():
    book, sheet = _book(["Region"], [("Amount", "sum")])
    with book:
        book["Sheet1"].set_values("A11", ROWS)
        sheet.add_slicer("PT", "Region", "H3", name="Pick")
        sheet.change_pivot_table("PT", source="Sheet1!A11:C15", grand_totals_for_columns=False)
        linked = [s for s in book.slicers if s.tables]
        lost = [n.context["lost"] for n in book.notices]
        assert lost == ([] if linked else ["its connection to the slicer 'Pick'"])


def test_labels_of_dates_with_times_show_them():
    """A date, a date with a time and a time of day, as Excel labels them (xlio's captures
    ``pivot_refresh`` and ``pivot_old_headers``)."""
    with xlcraft.new(platform="windows") as book:
        data = book["Sheet1"]
        data.set_values("A1", [["When", "What", "Amount"], [1.5, "a", 1], [45000, "b", 2],
                               [0.6875, "a", 3]])  # fmt: skip
        for cell, code in (("A2", "m/d/yyyy h:mm"), ("A3", "m/d/yyyy"), ("A4", "h:mm")):
            data.format(cell, number_format=code)
        sheet = book.create_sheet("P")
        fields = [PivotField("When", subtotals_at="bottom"), "What"]
        sheet.add_pivot_table(
            "Sheet1!A1:C4", "A3", rows=fields, values=[("Amount", "sum")], form="tabular"
        )
        totals = [r[0].value for r in sheet.cells("A4:A10") if str(r[0].value).endswith("Total")]
        assert totals == ["4:30:00 PM Total", "1/1/1900 12:00 Total", "3/15/2023 Total",
                          "Grand Total"]  # fmt: skip


def test_a_new_value_beside_a_calculated_one():
    with xlcraft.new(platform="windows") as book:
        book["Sheet1"].set_values("A1", ROWS)
        sheet = book.create_sheet("P")
        sheet.add_pivot_table(
            "Sheet1!A1:C5", "A3", rows=["Region"], values=[("Twice", "sum")], name="PT",
            calculated_fields={"Twice": "=Amount*2"},
        )  # fmt: skip
        held = book.pivot_tables[0].values[0].name
        added = PivotValue("Amount", "count", name="Records")
        sheet.change_pivot_table("PT", values=[held, ("Region", "count"), added])
        assert [v.name for v in book.pivot_tables[0].values] == [
            held, "Count of Region", "Records",
        ]  # fmt: skip


@pytest.mark.parametrize(("gone", "now"), [("North", "West"), ("West", "East")])
def test_a_report_filter_whose_item_left_the_source_is_named(gone, now):
    """Excel shows the next item with records (xlrecalc's capture ``pivot_gone``, Windows)."""
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [["Region", "Amount"], ["East", 1], ["North", 2], ["West", 3]])
        book.create_sheet("P")
        pages = [PivotField("Region", page_items=gone)]
        book["P"].add_pivot_table("Sheet1!A1:B4", "A3", values=[("Amount", "sum")], pages=pages)
        book.refresh_pivots()
        assert book.notices == ()
        sheet.set("A3" if gone == "North" else "A4", "East")
        book.refresh_pivots()
        (notice,) = book.notices
        assert (notice.code, notice.outcome) == ("pivot.lost", "changed")
        assert f"showed {gone!r}" in notice.message
        assert f"shows {now!r} now" in notice.message
        assert book.pivot_tables[0].pages[0].page_items == now
