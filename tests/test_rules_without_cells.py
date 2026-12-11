"""A conditional format with no range, through every edit that moves cells.

Excel writes one for a pivot table's rule whose items have left the table (xlio's capture
``pivot_conditions``, ``one_shrunk``: ``<conditionalFormatting pivot="1">``), and gives it its cells
again when they come back. No edit fails on it or takes it away.
"""

from __future__ import annotations

import re
import zipfile

import pytest

import xlcraft

RULE = (
    '<conditionalFormatting pivot="1"><cfRule type="colorScale" priority="8"><colorScale>'
    '<cfvo type="min"/><cfvo type="max"/><color rgb="FFFF7128"/><color rgb="FFFFEF9C"/>'
    "</colorScale></cfRule></conditionalFormatting>"
)
OWN = (
    '<conditionalFormatting sqref="A2:A5"><cfRule type="expression" priority="9"><formula>A2&gt;1'
    "</formula></cfRule></conditionalFormatting>"
)
EDITS = {
    "copy": lambda b: b["One"].copy_range("A1:B2", "F1"),
    "copy_across": lambda b: b["One"].copy_range("A1:B2", "Two!F1"),
    "move": lambda b: b["One"].move_range("A1:B2", "F1"),
    "insert_rows": lambda b: b["One"].insert_rows(2),
    "delete_rows": lambda b: b["One"].delete_rows(2),
    "insert_columns": lambda b: b["One"].insert_columns("B"),
    "insert_cells": lambda b: b["One"].insert_cells("B2", shift="down"),
    "rename": lambda b: b.rename_sheet("Two", "Other"),
    "delete_sheet": lambda b: b.delete_sheet("Two"),
    "copy_sheet": lambda b: b.copy_sheet("Two", after="Two"),
}


@pytest.fixture(scope="module")
def path(tmp_path_factory):
    folder = tmp_path_factory.mktemp("rules")
    with xlcraft.new() as book:
        book.rename_sheet("Sheet1", "One")
        book["One"].set_values("A1", [[k, k * 2] for k in range(6)])
        book.create_sheet("Two")
        book.save(folder / "plain.xlsx")
    part = "xl/worksheets/sheet1.xml"
    with (
        zipfile.ZipFile(folder / "plain.xlsx") as old,
        zipfile.ZipFile(folder / "rules.xlsx", "w") as new,
    ):
        for info in old.infolist():
            data = old.read(info)
            if info.filename == part:
                data = data.replace(b"</sheetData>", f"</sheetData>{RULE}{OWN}".encode())
            new.writestr(info, data)
    return folder / "rules.xlsx"


@pytest.mark.parametrize("edit", EDITS.values(), ids=EDITS)
def test_kept_by_every_edit(tmp_path, path, edit):
    with xlcraft.open(path) as book:
        edit(book)
        book.save(tmp_path / "out.xlsx")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        text = z.read("xl/worksheets/sheet1.xml").decode()
    assert RULE in text
    assert len(re.findall("<conditionalFormatting ", text)) >= 2
    assert "<!--" not in text
