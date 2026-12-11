"""``Workbook.pivot_tables``: every captured table read, and made again from what was read.

A table refreshed, read, deleted and built with :meth:`xlcraft.Sheet.add_pivot_table` from its view
reads the same again. Where it does not, the API has no word for something the table holds
(:data:`APART`).
"""

from __future__ import annotations

import dataclasses
import datetime as dt
import shutil
from pathlib import Path

import pytest
from capture import archives

import xlcraft
from xlcraft import PivotField, PivotFilter, PivotGroup, PivotSort, PivotValue

CAPTURES = Path(__file__).parent / "captures"
FILES = CAPTURES / "xlio" / "files"
SUITES = [
    "pivot_build_options", "pivot_calc_items", "pivot_changes", "pivot_fields", "pivot_filters",
    "pivot_functions", "pivot_header_labels", "pivot_items_gone", "pivot_label_formats",
    "pivot_layouts", "pivot_options", "pivot_outline", "pivot_pages", "pivot_shapes",
    "pivot_tabular_formats", "pivot_tabular_functions", "pivot_three_fields", "pivot_totals",
]  # fmt: skip
CASES = [
    f"{suite}/{path.name}"
    for suite in SUITES
    for path in sorted(archives.folder(FILES / suite).glob("*.xlsx"))
    if ".after" not in path.name
]
APART = {
    # a slicer leaves records out by a field on no axis
    "pivot_calc_items/slicer_beside.xlsx", "pivot_changes/label_add.xlsx",
    "pivot_changes/label_source.xlsx",
}  # fmt: skip
SETTINGS = (
    "values", "form", "subtotals_at", "values_axis", "values_position", "grand_totals_for_rows",
    "grand_totals_for_columns", "empty_text", "show_empty", "error_text", "merge_labels",
    "calculated_fields", "calculated_items", "allow_multiple_filters", "name",
    "show_values_row", "auto_refresh", "refresh_on_open", "save_source_data",
    "missing_items_limit", "row_headers", "column_headers", "banded_rows", "banded_columns",
    "autofit_columns", "preserve_formatting", "compact_indent", "pages_order", "pages_per_line",
    "sort_using_custom_lists", "show_field_headers", "show_expand_buttons", "show_tooltips",
    "classic_layout", "sort_field_list", "print_expand_buttons", "print_titles",
    "repeat_labels_on_pages", "enable_show_details", "alt_title", "alt_text",
)  # fmt: skip


def _ordered(field, view):
    """The field with its items in the order the table shows them, the build's otherwise."""
    if field.sort is not None:
        return field
    return dataclasses.replace(field, item_order=view.items[field.name])


@pytest.mark.parametrize("case", CASES)
def test_a_table_made_again_from_its_view(case):
    with xlcraft.open(
        archives.workbook(FILES / case), platform="windows", on_notice="ignore"
    ) as book:
        for name, sheet in [(t.name, t.sheet) for t in book.pivot_tables]:
            try:
                book[sheet].refresh_pivot(name)
            except xlcraft.UnsupportedError:
                continue
            (view,) = [t for t in book.pivot_tables if (t.name, t.sheet) == (name, sheet)]
            if not view.values or view.groups:
                continue
            book[sheet].delete_pivot_table(name)
            areas = {
                area: [_ordered(f, view) for f in getattr(view, area)]
                for area in ("rows", "columns", "pages")
            }
            options = {k: getattr(view, k) for k in SETTINGS}
            try:
                book[sheet].add_pivot_table(
                    view.source, view.range.partition(":")[0], style=view.style or None,
                    **areas, **options,
                )  # fmt: skip
            except (xlcraft.UnsupportedError, xlcraft.RefusedError):
                continue
            (again,) = [t for t in book.pivot_tables if (t.name, t.sheet) == (name, sheet)]
            if case in APART:
                again = dataclasses.replace(again, range=view.range)
            assert dataclasses.replace(again, style=view.style) == view


def _view(path, name="PT", **options):
    with xlcraft.open(path, **options) as book:
        (view,) = [t for t in book.pivot_tables if t.name == name]
    return view


def test_fields_values_and_options():
    view = _view(archives.workbook(FILES / "pivot_changes" / "add_to_two.xlsx"))
    assert (view.sheet, view.range, view.source) == ("Pivot", "A3:G20", "Data!A1:D16")
    assert [f.name for f in view.rows] == ["Region", "Product"]
    assert view.columns == (PivotField("Year"),)
    assert view.pages == ()
    assert view.values == (
        PivotValue("Amount", "sum", name="Sum of Amount"),
        PivotValue("Amount", "count", name="Count of Amount2"),
    )
    assert view.items["Region"] == ("East", "North", "West")
    assert (view.form, view.style) == ("compact", "PivotStyleLight16")
    assert (view.values_axis, view.values_position, view.groups) == ("columns", None, {})


def test_settings_given_are_the_settings_read(tmp_path):
    shutil.copyfile(
        archives.workbook(FILES / "pivot_changes" / "add_to_two.xlsx"), tmp_path / "in.xlsx"
    )
    region = PivotField(
        "Region", caption="Area", subtotals=("sum", "average"), item_captions={"East": "E1"},
        sort=PivotSort("Total", True, at={"Year": 2024}), filters=[
            PivotFilter("label_does_not_equal", "x"),
            PivotFilter("value_top_items", 2, by="Total"),
        ],
    )  # fmt: skip
    given = {
        "rows": [region, PivotField("Product", subtotals=False, collapsed_items="A")],
        "columns": ["Year"],
        "values": [PivotValue("Amount", "sum", show_as="percent_of", base_field="Region",
                              base_item="West", name="Total", number_format="0.0%")],
        "form": "tabular", "grand_totals_for_rows": False, "empty_text": 'a "b" <c>',
        "error_text": "", "merge_labels": True, "style": "PivotStyleMedium9", "name": "New",
    }  # fmt: skip
    with xlcraft.open(tmp_path / "in.xlsx", platform="windows") as book:
        book.create_sheet("My Report")
        book["My Report"].add_pivot_table("Data!A1:D16", "B2", **given)
        (view,) = [t for t in book.pivot_tables if t.name == "New"]
    assert view.sheet == "My Report"
    assert view.rows == (
        dataclasses.replace(region, filters=tuple(region.filters)),
        PivotField("Product", subtotals=False, collapsed_items=("A",)),
    )
    for k in given.keys() - {"rows", "columns", "values"}:
        assert getattr(view, k) == given[k], k
    assert view.values == tuple(given["values"])


def test_report_filters_and_equals_filters(tmp_path):
    with xlcraft.open(
        archives.workbook(FILES / "pivot_changes" / "add_to_two.xlsx"), platform="windows"
    ) as book:
        for k, (chosen, read) in enumerate([
            (None, None), ("A", "A"), (["A", "C"], ("A", "C")), (["B"], ("B",)),
        ]):  # fmt: skip
            book.create_sheet(f"R{k}")
            year = [PivotFilter("label_equals", 2024 if k else "2024")]
            book[f"R{k}"].add_pivot_table(
                "Data!A1:D16", "A5", rows=[PivotField("Year", filters=year)],
                pages=[PivotField("Product", page_items=chosen)], values=[("Amount", "sum")],
            )  # fmt: skip
            (view,) = [t for t in book.pivot_tables if t.sheet == f"R{k}"]
            assert view.pages[0].page_items == read
            assert view.rows[0].filters == tuple(year)


def test_grouped_dates_are_listed_as_the_table_shows_them():
    folder = archives.folder(CAPTURES / "windows" / "pivot_group_build")
    with xlcraft.open(folder / "date.xlsx", platform="windows") as book:
        sheet = book.create_sheet("R")
        group = PivotGroup(("years", "months"), start=dt.datetime(2024, 1, 1))
        sheet.add_pivot_table(
            "Data!A1:E13", "A3", values=[("Amount", "sum")],
            rows=[PivotField("Date", group=group, sort="descending"), "Item"],
            columns=[PivotField("Num", group=PivotGroup("range", step=25))],
        )  # fmt: skip
        (view,) = [t for t in book.pivot_tables if t.sheet == "R"]
    assert [f.name for f in view.rows] == ["Years (Date)", "Months (Date)", "Item"]
    assert [f.group for f in view.rows] == [None, None, None]
    assert view.rows[1].sort == "descending"
    assert view.groups == {"Date": group, "Num": PivotGroup("range", step=25)}
    assert view.columns[0].group == view.groups["Num"]
    assert "Jan" in view.items["Months (Date)"]


def test_groups_made_by_hand():
    folder = archives.folder(CAPTURES / "windows" / "pivot_group_build")
    groups = {"Fruit": ("apple", "fig"), "Group2": ("date", None)}
    with xlcraft.open(folder / "item.xlsx", platform="windows") as book:
        sheet = book.create_sheet("R")
        sheet.add_pivot_table(
            "Data!A1:E13", "A3", values=[("Amount", "sum")],
            rows=[PivotField("Item", group=PivotGroup("discrete", groups=groups))],
        )  # fmt: skip
        (view,) = [t for t in book.pivot_tables if t.sheet == "R"]
    assert [f.name for f in view.rows] == ["Item2", "Item"]
    assert view.rows[1].group == view.groups["Item"]
    assert view.groups["Item"].by == "discrete"
    assert view.groups["Item"].groups == groups


def test_a_filter_on_grouped_dates_is_their_field_s():
    folder = archives.folder(CAPTURES / "windows" / "pivot_group_build")
    after = PivotFilter("date_after", dt.datetime(2024, 2, 1))
    with xlcraft.open(folder / "date.xlsx", platform="windows") as book:
        sheet = book.create_sheet("R")
        months = PivotField("Date", group=PivotGroup("months"), filters=[after])
        sheet.add_pivot_table("Data!A1:E13", "A3", rows=[months], values=[("Amount", "sum")])
        (view,) = [t for t in book.pivot_tables if t.sheet == "R"]
    assert view.rows == (PivotField("Months (Date)", filters=(after,)),)


def test_a_view_edited_and_given_back():
    with xlcraft.open(
        archives.workbook(FILES / "pivot_changes" / "add.xlsx"), platform="windows"
    ) as book:
        (view,) = book.pivot_tables
        rows = [dataclasses.replace(f, sort="descending") for f in view.rows]
        sheet = book.create_sheet("R")
        sheet.add_pivot_table(view.source, "A3", rows=rows, values=view.values)
        assert sheet.values("A4:A5") == [["West"], ["D"]]


def test_tables_of_a_cache_beside_a_slicer_left_alone():
    """A slicer whose items are chosen, its table deleted: the cache's others are refused."""
    with xlcraft.open(archives.workbook(FILES / "pivot_slicers" / "timeline_beside.xlsx")) as book:
        first, second = book.pivot_tables
        book[first.sheet].delete_pivot_table(first.name)
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            book[second.sheet].refresh_pivot(second.name)
    assert caught.value.code == "pivot.slicer"


def test_a_workbook_without_pivot_tables():
    with xlcraft.new() as book:
        assert book.pivot_tables == ()
