"""A pivot table whose file lists no items for a field, as a program may write one."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import xlcraft

ROWS = [["Name", "Side", "Amount"], ["pear", "y", 1], ["fig", "x", 2], ["apple", "y", 4],
        ["pear", "x", 8]]  # fmt: skip


def _stripped(path: Path) -> None:
    """The table's fields with no item but the subtotal's."""
    with xlcraft.new() as book:
        book["Sheet1"].set_values("A1", ROWS)
        sheet = book.create_sheet("P", activate=False)
        sheet.add_pivot_table("Sheet1!A1:C5", "A3", rows=["Name"], values=[("Amount", "sum")])
        book.save(path)
    with zipfile.ZipFile(path) as held:
        parts = {n: held.read(n) for n in held.namelist()}
    name = next(n for n in parts if re.fullmatch(r"xl/pivotTables/\w+\.xml", n))
    xml, n = re.subn(rb"<items\b.*?</items>", b'<items count="1"><item t="default"/></items>',
                     parts[name], flags=re.S)  # fmt: skip
    assert n == 1
    parts[name] = xml
    with zipfile.ZipFile(path, "w") as out:
        for part, data in parts.items():
            out.writestr(part, data)


def test_its_items_come_as_the_source_first_shows_them(tmp_path: Path) -> None:
    # xlrecalc's capture pivot_unlisted, both platforms
    _stripped(tmp_path / "a.xlsx")
    with xlcraft.open(tmp_path / "a.xlsx") as book:
        book["P"].refresh_pivot(book.pivot_tables[0].name)
        assert [r[0] for r in book["P"].values("A4:A7")] == ["pear", "fig", "apple", "Grand Total"]


def test_a_field_put_on_the_table_comes_sorted(tmp_path: Path) -> None:
    _stripped(tmp_path / "a.xlsx")
    with xlcraft.open(tmp_path / "a.xlsx") as book:
        name = book.pivot_tables[0].name
        book["P"].refresh_pivot(name)
        book["P"].change_pivot_table(name, rows=["Side"])
        assert [r[0] for r in book["P"].values("A4:A6")] == ["x", "y", "Grand Total"]
