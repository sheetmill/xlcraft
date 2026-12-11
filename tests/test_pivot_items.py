"""Tables built with settings of single items, against tables Excel gave the same settings.

Excel for Mac changed the items of an existing table (xlio's capture ``pivot_changes``: an item
hidden, renamed, collapsed or moved) and Excel for Windows showed its values relative to one; both
refreshed tables sorted at one item of the other axis (``pivot_options``). Each table is built anew
here with :meth:`xlcraft.Sheet.add_pivot_table` over the records Excel's table held, in its place,
the setting given in xlcraft's words: the same cells and the same items come out.
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path

import pytest
import xlio
from capture import archives
from capture.pivot_import import driven_records

import xlcraft
from xlcraft import PivotField, PivotSort, PivotValue

CAPTURES = Path(__file__).parent / "captures" / "xlio"
BOTH = ["Region", "Product"]
TWO = [("Amount", "sum"), PivotValue("Amount", "count", name="Count of Amount2")]


def _region(**given):
    return {"rows": [PivotField("Region", **given), "Product"]}


def _product(**given):
    return {"rows": ["Region", PivotField("Product", **given)]}


def _year(**given):
    return {"columns": [PivotField("Year", **given)]}


def _one(**given):
    return {"values": [PivotValue("Amount", "sum", **given)]}


MAC = {
    "hide": _region(hidden_items="North"),
    "hide_inner": _product(hidden_items=["B"]),
    "hide_column": _year(hidden_items=2023),
    "hide_two": _product(hidden_items=["B", "C"]),
    "rename": _region(item_captions={"East": "E1"}),
    "collapse": _region(collapsed_items="East"),
    "collapse_field": _region(collapsed_items=["East", "North", "West"]),
    "move_first": _region(item_order=["North"]),
    "move_last": _product(item_order=["B", "C", "D", "A"]),
    "move_column": _year(item_order=[2024]),
}
WINDOWS = {
    "of_east": _one(show_as="percent_of", base_field="Region", base_item="East"),
    "difference": _one(show_as="difference_from", base_field="Year", base_item="(previous)"),
}
SORTED = {
    "sort_region_at_year": _region(sort=PivotSort("Sum of Amount", True, at={"Year": 2024})),
    "sort_at_empty_down": _product(sort=PivotSort("Sum of Amount", True, at={"Year": 2023})),
    "sort_at_empty_up": _product(sort=PivotSort("Sum of Amount", at={"Year": 2023})),
}


def _rebuilt(path, platform, options):
    """The workbook with its pivot table made anew over the records its cache holds."""
    with xlio.open(path) as book:
        (table,) = book.sheet("Pivot").pivot_tables
        records = list(table.cache.records())
        corner = table.location.ref.partition(":")[0]
        box = table.cache.source.ref
    with xlcraft.open(path, platform=platform, author="user", on_notice="ignore") as book:
        data = book["Data"]
        data.set_values("A2", [list(r) for r in records])  # an amount was changed since
        book["Pivot"].delete_pivot_table("PT")
        given = {"rows": BOTH, "columns": ["Year"], "values": TWO, **options}
        book["Pivot"].add_pivot_table(f"Data!{box}", corner, name="PT", **given)
        book.save(path, recalculate="off")
    return driven_records(path.read_bytes())


def _shown(value):
    """A cell's value, a number to 15 digits: a collapsed item's total over several columns is
    added up in another order, its last bit apart (``collapse``: 55.099999999999994)."""
    try:
        return f"{float(value):.15g}"
    except ValueError:
        return value


def _cells(records):
    """The cells that show something: where, and the value."""
    cells = [r.split("\t") for r in records if r.startswith("cell\t")]
    return sorted({(c[1].rpartition("!")[2], _shown(c[2])) for c in cells if c[2] != "None"})


def _items(records):
    """Each field's items as the table part holds them: shared item, name, state.

    Not its total's state: Excel marks that collapsed too where the whole field is collapsed at
    once, which shows nothing.
    """
    (part,) = [r for r in records if r.startswith("part\txl/pivotTables/pivotTable")]
    part = part.replace('<item t="default" sd="0"/>', '<item t="default"/>')
    return [
        [sorted(re.findall(r' (\w+)="([^"]*)"', i)) for i in re.findall(r"<item\b[^>]*>", f)]
        for f in re.findall(r"<pivotField\b.*?(?:</pivotField>|/>(?=<pivotField|</pivotFields))",
                            part)
    ]  # fmt: skip


def _recorded(name, case):
    lines = (CAPTURES / name).read_text(encoding="utf-8").splitlines()
    return [x.removeprefix(f"{case}\t") for x in lines if x.startswith(f"{case}\t")]


@pytest.mark.parametrize("case", [*MAC, *WINDOWS])
def test_built_as_excel_changes_one(tmp_path, case):
    folder = archives.folder(CAPTURES / "files" / "pivot_changes")
    rows = [x.split("\t") for x in (folder / "cases.tsv").read_text().splitlines()]
    shutil.copyfile(folder / dict(rows)[case], tmp_path / "book.xlsx")
    if case in MAC:
        ours = _rebuilt(tmp_path / "book.xlsx", "mac", MAC[case])
        excel = _recorded("pivot_changes.tsv", case)
    else:
        ours = _rebuilt(tmp_path / "book.xlsx", "windows", WINDOWS[case])
        excel = _recorded("windows/pivot_changes.tsv", case)
    assert _cells(ours) == _cells(excel)
    assert _items(ours) == _items(excel)


@pytest.mark.parametrize("case", SORTED)
def test_sorted_at_an_item_of_the_other_axis(tmp_path, case):
    shutil.copyfile(
        archives.folder(CAPTURES / "files" / "pivot_options") / f"{case}.xlsx",
        tmp_path / "book.xlsx",
    )
    ours = _rebuilt(tmp_path / "book.xlsx", "windows", SORTED[case])
    excel = _recorded("windows/pivot_options.tsv", case)
    assert _cells(ours) == _cells(excel)
    assert _items(ours) == _items(excel)


def test_settings_of_items_the_field_has_not(tmp_path):
    folder = archives.folder(CAPTURES / "files" / "pivot_changes")
    for k, (given, message) in enumerate([
        (_region(hidden_items="Nort"), "no item 'Nort'"),
        (_region(collapsed_items=["East", "Nort"]), "no item 'Nort'"),
        (_region(item_captions={"East": "west"}), "a name no other item has"),
        (_region(item_order=["West", "West"]), "named twice"),
        (_region(item_order=["West"], sort="ascending"), "both a sort and an order"),
        (_one(show_as="percent_of", base_field="Region", base_item="previous"), "no item"),
        (_one(show_as="percent_of", base_item="East"), "no base field"),
        (_region(sort=PivotSort("Sum of Amount", at={"Product": "A"})), "the other axis"),
    ]):  # fmt: skip
        with xlcraft.open(folder / "add_to_two.xlsx") as book:
            before = {"rows": BOTH, "columns": ["Year"], "values": TWO, **given}
            if "values" in given:
                before["values"] = given["values"]
            with pytest.raises(ValueError, match=message):
                book["Data"].add_pivot_table("Data!A1:D16", f"H{30 + k}", **before)


def test_an_item_goes_by_either_name(tmp_path):
    shutil.copyfile(
        archives.folder(CAPTURES / "files" / "pivot_changes") / "add.xlsx", tmp_path / "book.xlsx"
    )
    given = {"item_captions": {"East": "E1"}, "collapsed_items": "E1", "item_order": ["West"]}
    _rebuilt(tmp_path / "book.xlsx", "windows", {**_region(**given), **_one()})
    with xlcraft.open(tmp_path / "book.xlsx") as book:
        shown = [r[0] for r in book["Pivot"].values("A5:A16")]
    assert shown[0] == "West"
    assert shown[shown.index("E1") + 1] == "North"
