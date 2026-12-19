"""Rows and columns edited beside a pivot table that is one cell, as a blocked one is."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest

import xlcraft

BASE = Path(__file__).parent / "captures" / "windows" / "overwrites_base.xlsx"


def test_lines_deleted_and_inserted_beside_it(tmp_path: Path) -> None:
    path, out = tmp_path / "a.xlsx", tmp_path / "out.xlsx"
    with zipfile.ZipFile(BASE) as held, zipfile.ZipFile(path, "w") as made:
        for name in held.namelist():
            data = held.read(name)
            if name.startswith("xl/pivotTables/pivotTable"):
                data, n = re.subn(rb'(<location ref=")B4:E9"', rb'\1B4"', data)
                assert n == 1
            made.writestr(name, data)
    with xlcraft.open(path) as book:
        book["Pivot"].insert_rows(1, 2)
        with pytest.raises(xlcraft.RefusedError) as refused:  # not its report filters above
            book["Pivot"].delete_rows(6)
        assert refused.value.code == "rows.pivot_table"
        book.save(out)
    with zipfile.ZipFile(out) as z:
        name = next(n for n in z.namelist() if n.startswith("xl/pivotTables/pivotTable"))
        assert re.search(rb'<location ref="B6(?::B6)?"', z.read(name))


def test_a_deletion_of_a_whole_table_takes_it() -> None:
    """Rows over the whole table, its report filters too: it goes (capture pivot_whole)."""
    with xlcraft.open(BASE) as book:
        book["Pivot"].delete_rows(1, 12)
        assert book.pivot_tables == ()
        assert [n.code for n in book.notices] == ["pivot.lost"]


@pytest.mark.parametrize(("rows", "error", "code"), [
    ((4, 6), xlcraft.RefusedError, "rows.pivot_table"),  # its body: Excel makes no such deletion
    ((2, 1), xlcraft.RefusedError, "rows.pivot_table"),  # a report filter (capture overwrites)
])  # fmt: skip
def test_a_deletion_never_leaves_a_table_without_cells(
    rows: tuple[int, int], error: type[xlcraft.EditError], code: str
) -> None:
    with xlcraft.open(BASE) as book:
        with pytest.raises(error) as refused:
            book["Pivot"].delete_rows(*rows)
        assert refused.value.code == code
        book["Pivot"].delete_rows(10, 3)
        book["Pivot"].delete_rows(1)
        assert book["Pivot"].value("B3") == "Sum of Amount"
