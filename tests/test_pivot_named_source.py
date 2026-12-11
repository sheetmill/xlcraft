"""Pivot tables whose source is a table or a defined name, refreshed as Excel refreshes them
(xlio's capture ``pivot_source``, both platforms)."""

from __future__ import annotations

import shutil
from pathlib import Path

import pytest
import xlio
from capture import archives
from capture.pivot_import import records

import xlcraft
from tests.test_pivot_source_change import _plain, _rows

FILES = archives.folder(Path(__file__).parent / "captures" / "xlio" / "files" / "pivot_source")


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", ["table", "name"])
def test_refreshed_as_excel_refreshes_it(tmp_path, case, platform):
    base = tmp_path / "base.xlsx"
    shutil.copyfile(FILES / f"{case}.xlsx", base)
    with xlcraft.open(base, platform=platform, author="user", on_notice="ignore") as book:
        # the capture's change, cell by cell: a table's range takes no paste here
        book["Data"].set_values("A2", book["Next"].values("A2:D9"))
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx")
    ours = records((tmp_path / "out.xlsx").read_bytes())
    assert _plain(ours) == _plain(_rows(platform, "pivot_source", case))


def test_the_pivot_table_follows_the_name(tmp_path):
    """The name moved to a longer range: the next refresh reads it, the cache names it still."""
    with xlcraft.open(FILES / "name.xlsx", on_notice="ignore") as book:
        before = book["Pivot"].value("E8")
        book["Data"].set_values("A10", [["East", "Apples", 1000, 1]])
        book["Pivot"].refresh_pivot("PT")
        assert book["Pivot"].value("E8") == before
        book.define_name("Src", "=Data!$A$1:$D$10")
        ref = book["Pivot"].refresh_pivot("PT")
        assert ref is not None
        rows = book["Pivot"].values(ref)
        assert rows[-1][-1] == before + 1000
        book.save(tmp_path / "out.xlsx")
    with xlio.open(tmp_path / "out.xlsx") as read:
        (table,) = read["Pivot"].pivot_tables
        assert table.cache.source is not None
        assert (table.cache.source.name, table.cache.source.ref) == ("Src", None)


def test_a_name_gone_is_refused():
    with xlcraft.open(FILES / "name.xlsx", on_notice="ignore") as book:
        book.delete_name("Src")
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            book["Pivot"].refresh_pivot("PT")
    assert caught.value.code == "pivot.source"


# Built on a table or a name ----------------------------------------------------------------------

_OPTIONS = {"rows": ["Region"], "columns": ["Product"], "values": [("Amount", "sum")]}


def _built(tmp_path: Path, case: str, source: str) -> xlio.PivotTable:
    with xlcraft.open(FILES / f"{case}.xlsx", on_notice="ignore") as book:
        made = book.create_sheet("New").add_pivot_table(source, "A3", **_OPTIONS)
        book["New"].refresh_pivot(made)
        book.save(tmp_path / f"{case}.xlsx")
    with xlio.open(tmp_path / f"{case}.xlsx") as read:
        (table,) = read["New"].pivot_tables
        list(read["New"].cells())
        return table


@pytest.mark.parametrize(
    ("case", "given", "written"),
    [("table", "sales", "Sales"), ("name", "Src", "Src")],
)
def test_built_on_a_table_or_a_name(tmp_path, case, given, written):
    """The table built on its range, but for the source, which is the name."""
    named = _built(tmp_path, case, given)
    ranged = _built(tmp_path, case, "Data!A1:D9")
    assert named.cache.source is not None
    assert (named.cache.source.name, named.cache.source.ref) == (written, None)
    assert named.row_items == ranged.row_items
    assert named.column_items == ranged.column_items
    assert named.fields == ranged.fields
    assert named.cache.fields == ranged.cache.fields
    assert named.location == ranged.location


def test_built_on_a_name_made_just_before():
    with xlcraft.open(FILES / "table.xlsx", on_notice="ignore") as book:
        book.define_name("Some", "=Data!$A$1:$D$5")
        sheet = book.create_sheet("New")
        sheet.add_pivot_table("Some", "A3", rows=["Region"], values=[("Amount", "count")])
        assert sheet.value("B3") == "Count of Amount"
        ref = sheet.refresh_pivot("PivotTable1")
        assert sheet.values(ref)[-1][-1] == 4


@pytest.mark.parametrize("source", ["Nothing", "A1:D9", "Formula"])
def test_a_source_that_is_no_range(source):
    with xlcraft.open(FILES / "name.xlsx", on_notice="ignore") as book:
        book.define_name("Formula", "=SUM(Data!$A$1:$D$9)")
        sheet = book.create_sheet("New")
        with pytest.raises(ValueError, match="is no range with its sheet"):
            sheet.add_pivot_table(source, "A3", **_OPTIONS)
        assert sheet.value("A3") is None


def test_a_header_repeated_is_numbered():
    with xlcraft.new() as book:
        data = book["Sheet1"]
        data.set_values("A1", [["Item", "Units", "units"], ["a", 1, 10], ["b", 2, 20]])
        sheet = book.create_sheet("P")
        sheet.add_pivot_table("Sheet1!A1:C3", "A3", rows=["Item"], values=[("units2", "sum")])
        assert sheet.values("A4:B6") == [["a", 10.0], ["b", 20.0], ["Grand Total", 30.0]]
        data.clear("B1")
        with pytest.raises(ValueError, match="without a header"):
            sheet.add_pivot_table("Sheet1!A1:C3", "G3", rows=["Item"], values=[("Item", "count")])
