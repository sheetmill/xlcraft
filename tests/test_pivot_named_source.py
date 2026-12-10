"""Pivot tables whose source is a table or a defined name, refreshed as Excel refreshes them
(xlio's capture ``pivot_source``, both platforms)."""

from __future__ import annotations

import shutil
from pathlib import Path

import pytest
import xlio
from capture.pivot_import import records

import xlcraft
from tests.test_pivot_source_change import _plain, _rows

FILES = Path(__file__).parent / "captures" / "xlio" / "files" / "pivot_source"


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
