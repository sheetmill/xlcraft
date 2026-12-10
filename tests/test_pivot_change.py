"""An existing pivot table changed, as Excel changes it (xlio's capture ``pivot_changes``).

Excel for Windows changed the settings and the values by the object model, Excel for Mac the items
and the source by AppleScript. Each change is made here through
:meth:`xlcraft.Sheet.change_pivot_table`, :meth:`~xlcraft.Sheet.change_pivot_field` and
:meth:`~xlcraft.Sheet.change_pivot_value`; the pivot, slicer and timeline parts and the cells come
out as Excel's.
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path
from typing import Any

import pytest
from capture.pivot_import import driven_records

import xlcraft
from tests.test_pivot_driven import _plain
from xlcraft import PivotField, PivotSort

CAPTURES = Path(__file__).parent / "captures" / "xlio"
FILES = CAPTURES / "files" / "pivot_changes"
SUM, COUNT = "Sum of Amount", "Count of Amount2"
Call = tuple[str, tuple[Any, ...], dict[str, Any]]


def _t(**given: Any) -> Call:
    return "change_pivot_table", (), given


def _f(field: str, **given: Any) -> Call:
    return "change_pivot_field", (field,), given


def _v(value: str, **given: Any) -> Call:
    return "change_pivot_value", (value,), given


WINDOWS: dict[str, list[Call]] = {
    "tabular": [_t(form="tabular")],
    "outline": [_t(form="outline")],
    "row_grand": [_t(grand_totals_for_rows=False)],
    "column_grand": [_t(grand_totals_for_columns=False)],
    "no_grand": [_t(grand_totals_for_rows=False, grand_totals_for_columns=False)],
    "null_string": [_t(empty_text="-")],
    "null_off": [_t(show_empty=False)],
    "error_string": [_t(error_text="err")],
    "merge": [_t(form="tabular"), _t(merge_labels=True)],
    "style": [_t(style="PivotStyleMedium9")],
    "style_none": [_t(style="")],
    "values_rows": [_t(values_axis="rows")],
    "values_first": [_t(values_position=0)],
    "no_subtotals": [_f("Region", subtotals=False)],
    "subtotals_two": [_f("Region", subtotals=["sum", "average"])],
    "subtotals_inner": [_f("Product", subtotals="max")],
    "subtotals_bottom": [_f("Region", subtotals_at="bottom")],
    "subtotals_back": [_f("Region", subtotals="sum"), _f("Region", subtotals=True)],
    "field_outline": [_f("Region", form="outline")],
    "repeat": [_t(form="tabular"), _f("Region", repeat_labels=True)],
    "blank_line": [_f("Region", blank_line=True)],
    "show_all": [_f("Product", show_items_with_no_data=True)],
    "caption": [_f("Region", caption="Area")],
    "descending": [_f("Region", sort="descending")],
    "ascending": [_f("Product", sort="ascending")],
    "by_value": [_f("Product", sort=PivotSort(SUM, descending=True))],
    "columns_descending": [_f("Year", sort="descending")],
    "add": [_t(values=[SUM, ("Amount", "max")])],
    "add_to_two": [_t(values=[SUM, COUNT, ("Amount", "average")])],
    "function": [_v(SUM, function="max")],
    "function_caption": [_v(SUM, function="count", name="How many")],
    "name": [_v(SUM, name="Total")],
    "format": [_v(SUM, number_format="0.00")],
    "format_custom": [_v(SUM, number_format='#,##0.0" u"')],
    "of_total": [_v(SUM, show_as="percent_of_grand_total")],
    "of_column": [_v(SUM, show_as="percent_of_column_total")],
    "running": [_v(SUM, show_as="running_total_in", base_field="Product")],
    "difference": [_v(SUM, show_as="difference_from", base_field="Year", base_item="(previous)")],
    "of_east": [_v(SUM, show_as="percent_of", base_field="Region", base_item="East")],
    "rank": [_v(SUM, show_as="rank_largest_to_smallest", base_field="Product")],
    "of_parent": [_v(SUM, show_as="percent_of_parent_row_total")],
    "shown_back": [_v(SUM, show_as="percent_of_grand_total"), _v(SUM, show_as="no_calculation")],
    "page_item": [_f("Product", page_items="Apple")],
    "page_back": [_f("Product", page_items="Apple"), _f("Product", page_items=None)],
    "fmt_tabular": [_t(form="tabular")],
    "fmt_no_grand": [_t(grand_totals_for_rows=False, grand_totals_for_columns=False)],
    "fmt_no_subtotals": [_f("Region", subtotals=False)],
    "fmt_subtotals": [_f("Region", subtotals=["sum", "average"])],
    "fmt_descending": [_f("Region", sort="descending")],
    "fmt_add": [_t(values=[SUM, ("Amount", "max")])],
    "fmt_add_rows": [_t(values=[SUM, ("Amount", "max")]), _t(values_axis="rows")],
    "fmt_function": [_v(SUM, function="max")],
    "label_tabular": [_t(form="tabular")],
    "label_descending": [_f("Region", sort="descending")],
    "label_add": [_t(values=[SUM, ("Amount", "max")])],
    "label_caption": [_f("Region", caption="Area")],
    "slicer_tabular": [_t(form="tabular")],
    "slicer_descending": [_f("Region", sort="descending")],
    "slicer_add": [_t(values=[SUM, ("Amount", "max")])],
    "slicer_caption": [_f("Region", caption="Area")],
    "shared_tabular": [_t(form="tabular")],
    "shared_add": [_t(values=[SUM, ("Amount", "max")])],
    "shared_add_code": [_t(values=[SUM, ("Code", "max")])],
    "shared_caption": [_f("Region", caption="Area")],
}
MAC: dict[str, list[Call]] = {
    "hide": [_f("Region", hidden_items="North")],
    "hide_inner": [_f("Product", hidden_items="B")],
    "hide_column": [_f("Year", hidden_items=2023)],
    "hide_two": [_f("Product", hidden_items="B"), _f("Product", hidden_items=["B", "C"])],
    "hide_show": [_f("Region", hidden_items="North"), _f("Region", hidden_items=())],
    "rename": [_f("Region", item_captions={"East": "E1"})],
    "rename_back": [_f("Region", item_captions={"East": "E1"}), _f("Region", item_captions={})],
    "collapse": [_f("Region", collapsed_items="East")],
    "collapse_expand": [_f("Region", collapsed_items="East"), _f("Region", collapsed_items=())],
    "collapse_field": [_f("Region", collapsed_items=["East", "North", "West"])],
    "move_first": [_f("Region", item_order=["North"])],
    "move_last": [_f("Product", item_order=["B", "C", "D", "A"])],
    "move_column": [_f("Year", item_order=[2024])],
    "remove_value": [_t(values=[SUM])],
    "remove_first_value": [_t(values=[COUNT])],
    "remove_only_value": [_t(values=[])],
    "move_value": [_t(values=[COUNT, SUM])],
    "fmt_hide": [_f("Region", hidden_items="North")],
    "fmt_rename": [_f("Region", item_captions={"East": "E1"})],
    "fmt_collapse": [_f("Region", collapsed_items="East")],
    "fmt_move": [_f("Region", item_order=["North"])],
    "label_rename": [_f("Region", item_captions={"West": "W1"})],
    "label_hide": [_f("Region", hidden_items="West")],
    "slicer_hide": [_f("Region", hidden_items="East")],
    "slicer_rename": [_f("Region", item_captions={"West": "W1"})],
    "shared_rename": [_f("Region", item_captions={"West": "W1"})],
    "shared_hide": [_f("Region", hidden_items="West")],
    "page_hide": [_f("Product", page_items=["Banana", "Cherry"])],
    "source_longer": [_t(source="Data!A1:D18")],
    "source_shorter": [_t(source="Data!A1:D10")],
    "source_other": [_t(source="Data!G1:J6")],
    "source_headers": [_t(source="Data!L1:O6")],
    "source_table": [_t(source="Sales")],
    "source_name": [_t(source="Span")],
    "fmt_source": [_t(source="Data!A1:D18")],
    "label_source": [_t(source="Data!A1:E14")],
    "slicer_source": [_t(source="Data!A1:E14")],
    "shared_source": [_t(source="Data!A1:E14")],
}
CASES = [*(("windows", c) for c in WINDOWS), *(("mac", c) for c in MAC)]


def _alike(lines: list[str], case: str) -> list[str]:
    """Lines alike however a save orders attributes and numbers revisions, formats and caches."""

    def ordered(m: re.Match[str]) -> str:
        return f"<{m[1]} " + " ".join(sorted(re.findall(r'[\w:]+="[^"]*"', m[2]))) + m[3]

    def number(m: re.Match[str]) -> str:
        return f"\t{float(m[1]):.15g}\tn\t"

    out = []
    for x in _plain(lines, case):
        if case == "page_hide":  # several chosen by AppleScript, without the menu's check box
            x = x.replace(' multipleItemSelectionAllowed="1"', "")
        if "_source" in case:  # dates among numbers: a known deviation of xlio's
            x = re.sub(r' (?:min|max)Date="[^"]*"', "", x)
        if "Pivot (2)" in x:
            x = re.sub(r' (applyNumberFormat|pivotButton)="1"', "", x)
        x = re.sub(r' xr:uid="[^"]*"| dxfId="\d+"', "", x)
        x = re.sub(r"</reference>", "", re.sub(r"(<reference\b[^>]*)/>", r"\1>", x))
        x = re.sub(r'(<reference\b[^>]*?) count="\d+"', r"\1", x)
        x = re.sub(r"\t(-?[\d.]+(?:e-?\d+)?)\tn\t", number, x)
        out.append(re.sub(r'<([\w:]+)((?:\s[\w:]+="[^"]*")+)\s*(/?>)', ordered, x))
    return sorted(out)


def _workbook(case: str) -> str:
    rows = (FILES / "cases.tsv").read_text(encoding="utf-8").splitlines()
    return dict(r.split("\t") for r in rows)[case]


def _changed(path: Path, platform: str, calls: list[Call]) -> list[str]:
    with xlcraft.open(path, platform=platform, author="user", on_notice="ignore") as book:
        for method, args, given in calls:
            getattr(book["Pivot"], method)("PT", *args, **given)
        book.save(path, recalculate="off")
    return driven_records(path.read_bytes())


@pytest.mark.parametrize(("platform", "case"), CASES, ids=[c for _, c in CASES])
def test_changed_as_excel_changes_it(tmp_path, platform, case):
    shutil.copyfile(FILES / _workbook(case), tmp_path / "book.xlsx")
    calls = (WINDOWS if platform == "windows" else MAC)[case]
    ours = _changed(tmp_path / "book.xlsx", platform, calls)
    name = "windows/pivot_changes.tsv" if platform == "windows" else "pivot_changes.tsv"
    lines = (CAPTURES / name).read_text(encoding="utf-8").splitlines()
    excel = [x.removeprefix(f"{case}\t") for x in lines if x.startswith(f"{case}\t")]
    assert _alike(ours, case) == _alike(excel, case)


@pytest.mark.parametrize("values", [[SUM, ("Region", "count")], [SUM, ("Year", "count")]])
def test_a_value_over_a_field_on_an_axis_waits(values):
    """The object model takes the field off its axis; what dragging it does is not captured."""
    with xlcraft.open(FILES / "add.xlsx") as book:
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            book["Pivot"].change_pivot_table("PT", values=values)
        assert caught.value.code == "pivot.change"


def test_what_waits_for_its_writer_is_refused():
    group = xlcraft.PivotGroup("range", step=2)
    with xlcraft.open(FILES / "add_to_two.xlsx") as book:
        sheet = book["Pivot"]
        before = book.pivot_tables
        for call in (
            lambda: sheet.change_pivot_table("PT", columns=["Product"], rows=["Region"]),
            lambda: sheet.change_pivot_table("PT", rows=["Product", "Region"]),
            lambda: sheet.change_pivot_table("PT", rows=["Region"]),
            lambda: sheet.change_pivot_table("PT", cell="H3"),
            lambda: sheet.change_pivot_table("PT", name="Sales"),
            lambda: sheet.change_pivot_field("PT", "Year", group=group),
        ):
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                call()
            assert caught.value.code == "pivot.change"
        assert book.pivot_tables == before


def test_settings_that_make_no_sense():
    with xlcraft.open(FILES / "add_to_two.xlsx") as book:
        sheet = book["Pivot"]
        before = book.pivot_tables
        for call, error, message in (
            (lambda: sheet.change_pivot_table("PX", form="tabular"), KeyError, "PX"),
            (lambda: sheet.change_pivot_table("PT", rows=None), TypeError, "rows=None"),
            (lambda: sheet.change_pivot_table("PT", rows="Region"), TypeError, "a list"),
            (lambda: sheet.change_pivot_table("PT", values=SUM), TypeError, "a list"),
            (lambda: sheet.change_pivot_table("PT", values=["Sum"]), ValueError, "no value field"),
            (lambda: sheet.change_pivot_table("PT", values=[SUM, SUM]), ValueError, "twice"),
            (lambda: sheet.change_pivot_table("PT", rows=["Regio"]), ValueError, "no field"),
            (lambda: sheet.change_pivot_table("PT", source="Nothing"), ValueError, "the source"),
            (lambda: sheet.change_pivot_table("PT", values_position=5), ValueError, "position"),
            (lambda: sheet.change_pivot_field("PT", "Amount", caption="A"), ValueError, "shows no"),
            (lambda: sheet.change_pivot_field("PT", "Region", hidden_items="x"), ValueError,
             "no item"),
            (lambda: sheet.change_pivot_field("PT", "Region", page_items="East"), ValueError,
             "not a report filter"),
            (lambda: sheet.change_pivot_value("PT", "Amount", function="max"), ValueError, "value"),
            (lambda: sheet.change_pivot_value("PT", SUM, function="most"), ValueError, "most"),
        ):  # fmt: skip
            with pytest.raises(error, match=message):
                call()
        assert book.pivot_tables == before


def test_what_a_field_s_whole_settings_take_away():
    """A name keeps a field's settings; a ``PivotField`` gives them all."""
    with xlcraft.open(FILES / "add_to_two.xlsx") as book:
        sheet = book["Pivot"]
        sheet.change_pivot_field("PT", "Product", hidden_items="B", sort="descending")
        sheet.change_pivot_table("PT", rows=["Region", "Product"], form=xlcraft.UNCHANGED)
        (table,) = book.pivot_tables
        assert table.rows[1] == PivotField("Product", hidden_items=("B",), sort="descending")
        sheet.change_pivot_field("PT", "Product", subtotals=False)
        (table,) = book.pivot_tables
        assert table.rows[1].hidden_items == ("B",)
        sheet.change_pivot_table("PT", rows=["Region", PivotField("Product", subtotals=False)])
        (table,) = book.pivot_tables
        assert table.rows[1] == PivotField("Product", subtotals=False)


def test_a_view_given_back_changes_nothing(tmp_path):
    for name in sorted({_workbook(c) for _, c in CASES if not c.startswith("fmt_")}):
        # (the formats of fmt_*'s were written into its table, not drawn on its cells)
        shutil.copyfile(FILES / name, tmp_path / name)
        before = driven_records((tmp_path / name).read_bytes())
        with xlcraft.open(tmp_path / name, platform="windows", on_notice="ignore") as book:
            view = book.pivot_tables[0]
            book[view.sheet].change_pivot_table(
                view.name, rows=view.rows, columns=view.columns, pages=view.pages,
                values=view.values, values_axis=view.values_axis,
                values_position=view.values_position, style=view.style,
                empty_text=view.empty_text, error_text=view.error_text,
            )  # fmt: skip
            assert book.pivot_tables[0] == view
            book.save(tmp_path / name, recalculate="off")
        assert _alike(driven_records((tmp_path / name).read_bytes()), name) == _alike(before, name)


def test_unchanged_reads_as_its_name():
    assert repr(xlcraft.UNCHANGED) == "UNCHANGED"
    assert (None or xlcraft.UNCHANGED) is xlcraft.UNCHANGED
    assert not xlcraft.UNCHANGED
