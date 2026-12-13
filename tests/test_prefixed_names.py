"""Workbooks whose parts name their elements with a prefix (``<x:row>``), as some programs do."""

from __future__ import annotations

import re
import zipfile
from collections.abc import Callable
from pathlib import Path

import pytest

import xlcraft

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
EDITS: dict[str, Callable[[xlcraft.Workbook], object]] = {
    "rows deleted": lambda b: b["Data"].delete_rows(3),
    "rows inserted": lambda b: b["Data"].insert_rows(3, 2),
    "columns deleted": lambda b: b["Data"].delete_columns("B"),
    "cells moved": lambda b: b["Data"].move_range("A2:A3", "H2"),
    "cells copied": lambda b: b["Data"].copy_range("A2:B3", "H2"),
    "table row": lambda b: b["Data"].delete_cells("D3:E3", shift="up"),
    "header named": lambda b: b["Data"].set("E1", "New"),
    "column named": lambda b: b.rename_table_column("T", "Qty", "New"),
    "table converted": lambda b: b.convert_to_range("T"),
    "column filled": lambda b: b["Data"].enter("F2", "=[@Qty]*2"),
    "sheet renamed": lambda b: b.rename_sheet("Data", "Renamed"),
    "sheet copied": lambda b: b.copy_sheet("Other", after="Data"),
    "sheet deleted": lambda b: b.delete_sheet("Data"),
}


def _made(path: Path) -> None:
    with xlcraft.new() as book:
        book.rename_sheet("Sheet1", "Data")
        sheet = book["Data"]
        sheet.set_values("A1", [[r * c for c in range(1, 3)] for r in range(1, 6)])
        sheet.set_values("D1", [["Key", "Qty", "Twice"], [1, 10, None], [2, 20, None]])
        sheet.add_table("D1:F3", name="T")
        other = book.create_sheet("Other", activate=False)
        other.set_formula("A1", "=SUM(Data!A2:A4)+Data!B4")
        other.set_formula("A2", "=SUM(T[Qty])")
        book.define_name("Here", "=Data!$A$4")
        book.save(path)


def _prefixed(path: Path, inner: bytes = b"") -> None:
    """The same workbook, the sheets', tables' and workbook's elements named ``x:``."""
    with zipfile.ZipFile(path) as held:
        parts = {n: held.read(n) for n in held.namelist()}
    for name, xml in parts.items():
        if re.fullmatch(r"xl/(workbook|worksheets/\w+|tables/\w+)\.xml", name):
            xml = re.sub(rb"<(/?)(?![\w.]+:)([A-Za-z])", rb"<\1x:\2", xml)
            xml = xml.replace(f' xmlns="{MAIN}"'.encode(), f' xmlns:x="{MAIN}"'.encode(), 1)
            parts[name] = xml.replace(b"<x:sheetData>", b"<x:sheetData" + inner + b">")
    with zipfile.ZipFile(path, "w") as out:
        for name, xml in parts.items():
            out.writestr(name, xml)


def _seen(path: Path) -> dict[str, object]:
    with xlcraft.open(path) as book:
        return {
            s.name: [
                s.values("A1:J8"),
                [s.formula(f"{c}{r}") for c in "AF" for r in range(1, 5)],
            ]
            for s in book.sheets
        }


@pytest.mark.parametrize("edit", EDITS.values(), ids=EDITS)
def test_edited_as_the_same_workbook_without(
    tmp_path: Path, edit: Callable[[xlcraft.Workbook], object]
) -> None:
    found = []
    for prefixed in (False, True):
        path, out = tmp_path / f"{prefixed}.xlsx", tmp_path / "out.xlsx"
        _made(path)
        if prefixed:
            _prefixed(path)
        before = _seen(path)
        with xlcraft.open(path, on_notice="ignore") as book:
            edit(book)
            book.save(out)
        found.append(_seen(out))
        assert found[-1] != before
    assert found[0] == found[1]


def test_a_prefix_bound_again_inside_the_part(tmp_path: Path) -> None:
    """The deletion is made as in the workbook without prefixes."""
    found = []
    for inner in (None, f' xmlns:x="{MAIN}"'.encode()):
        path, out = tmp_path / "a.xlsx", tmp_path / "out.xlsx"
        _made(path)
        if inner is not None:
            _prefixed(path, inner=inner)
        with xlcraft.open(path, on_notice="ignore") as book:
            book["Data"].delete_rows(2)
            book.save(out)
        found.append(_seen(out))
    assert found[0] == found[1]
    assert found[0] != _seen_made(tmp_path / "plain.xlsx")


def _seen_made(path: Path) -> dict[str, object]:
    _made(path)
    return _seen(path)
