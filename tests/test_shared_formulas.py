"""Edits of cells whose formula a file keeps once for a whole filled column (shared formulas)."""

from __future__ import annotations

import re
import zipfile

import pytest

import xlcraft


def _file(path, last=6):
    """B1:B6 ``=A1*2`` filled down, kept as Excel keeps it: the formula in B1, the others to it."""
    with xlcraft.new(platform="windows") as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [[n] for n in range(1, last + 1)])
        for n in range(1, last + 1):
            sheet.set_formula(f"B{n}", f"=A{n}*2")
        book.save(path)
    with zipfile.ZipFile(path) as old:
        held = {n: old.read(n) for n in old.namelist()}
    part = "xl/worksheets/sheet1.xml"
    text = held[part].decode()
    text = text.replace("<f>A1*2</f>", f'<f t="shared" ref="B1:B{last}" si="0">A1*2</f>')
    held[part] = re.sub(r"<f>A\d+\*2</f>", '<f t="shared" si="0"/>', text).encode()
    with zipfile.ZipFile(path, "w") as new:
        for name, data in held.items():
            new.writestr(name, data)


def _column(path):
    with xlcraft.open(path) as book:
        sheet = book["Sheet1"]
        return [sheet.formula(f"B{n}") or sheet.value(f"B{n}") for n in range(1, 7)], [
            r[0] for r in sheet.values("B1:B6")
        ]


FILLED = [f"=A{n}*2" for n in range(1, 7)]


@pytest.mark.parametrize("recalculate", ["excel", "off"])
@pytest.mark.parametrize("read", [False, True])
def test_the_first_cell_set(tmp_path, recalculate, read):
    path, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    _file(path)
    with xlcraft.open(path) as book:
        sheet = book["Sheet1"]
        sheet.set("B1", "a value")
        sheet.set("B4", 40)
        if read:
            assert sheet.value("B3") == 6.0
            assert sheet.formula("B3") == "=A3*2"
        book.save(out, recalculate=recalculate)
    formulas, values = _column(out)
    assert formulas == ["a value", *FILLED[1:3], 40.0, *FILLED[4:]]
    assert values == ["a value", 4.0, 6.0, 40.0, 10.0, 12.0]


def test_the_first_cell_cleared_entered_over_and_pasted_over(tmp_path):
    path, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    for edit, first in (
        (lambda s: s.clear("B1"), None),
        (lambda s: s.enter("B1", "=A1+1"), "=A1+1"),
        (lambda s: s.set_formula("B1", "=A1*3"), "=A1*3"),
        (lambda s: s.copy_range("A1", "B1"), 1.0),
        (lambda s: s.set_values("B1", [[7], [8]]), 7.0),
    ):
        _file(path)
        with xlcraft.open(path) as book:
            edit(book["Sheet1"])
            book["Sheet1"].set("A6", 60)
            book.save(out)
        formulas, values = _column(out)
        assert formulas[0] == first
        assert formulas[2:] == FILLED[2:]
        assert values[5] == 120.0


def test_after_rows_moved(tmp_path):
    path, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    _file(path, last=400)
    with xlcraft.open(path) as book:
        sheet = book["Sheet1"]
        sheet.insert_rows(1)
        sheet.set("B2", "x")
        sheet.set("A3", 100)
        book.save(out)
    with xlcraft.open(out) as book:
        sheet = book["Sheet1"]
        assert [sheet.value(f"B{n}") for n in (1, 2, 3, 401)] == [None, "x", 200.0, 800.0]
        assert sheet.formula("B401") == "=A401*2"


@pytest.mark.parametrize("how", ["copy_range", "move_range"])
@pytest.mark.parametrize("target", ["B1", "B1:B2", "A1"])
def test_a_paste_over_the_first_cell_keeps_the_others(tmp_path, how, target):
    path, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    _file(path)
    said: list[xlcraft.Notice] = []
    with xlcraft.open(path, on_notice=said.append) as book:
        sheet = book["Sheet1"]
        sheet.set_values("F1", [[70, 80], [90, 100]])
        sheet.set("B5", "mine")
        source = {"B1": "F1", "B1:B2": "F1:F2", "A1": "F1:G2"}[target]
        replace = {"replace": True} if how == "move_range" else {}
        getattr(sheet, how)(source, target.partition(":")[0], **replace)
        book.save(out)
    grew = how == "copy_range" and ":" in source  # a block given one cell, over filled cells
    assert {n.code for n in said} - {"references.lost"} == (
        {"copy.replaces_cells"} if grew else set()
    )
    formulas, values = _column(out)
    assert formulas[0] == (80.0 if target == "A1" else 70.0)
    assert formulas[2:4] == FILLED[2:4]
    assert formulas[4:] == ["mine", FILLED[5]]
    assert (formulas[1] == FILLED[1]) is (target == "B1")
    assert values[2:] == [6.0, 8.0, "mine", 12.0]


def test_rows_sorted(tmp_path):
    path, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    _file(path)
    with xlcraft.open(path) as book:
        book["Sheet1"].sort_range("A1:B6", [xlcraft.SortKey("A", descending=True)], header=False)
        book.save(out)
    formulas, values = _column(out)
    assert formulas == FILLED
    assert values == [12.0, 10.0, 8.0, 6.0, 4.0, 2.0]


def _plain(path):
    """:func:`_file`'s workbook with each formula written out, as no shared one."""
    _file(path)
    with zipfile.ZipFile(path) as old:
        held = {n: old.read(n) for n in old.namelist()}
    part = "xl/worksheets/sheet1.xml"
    row = iter(range(1, 100))
    held[part] = re.sub(
        r'<f t="shared"[^>]*?(?:/>|>[^<]*</f>)', lambda _: f"<f>A{next(row)}*2</f>",
        held[part].decode(),
    ).encode()  # fmt: skip
    with zipfile.ZipFile(path, "w") as new:
        for name, data in held.items():
            new.writestr(name, data)


EDITS = {
    "a later cell copied": ("copy_range", "B2", "F2"),
    "later cells copied below": ("copy_range", "B2:C3", "B7"),
    "a later cell copied over several": ("copy_range", "B3", "F1:F4"),
    "a later cell copied to another sheet": ("copy_range", "B5:C5", "Other!F4"),
    "later cells copied over the first": ("copy_range", "B3:B4", "B1"),
    "the first cells copied": ("copy_range", "B1:B3", "F1:F6"),
    "all copied": ("copy_range", "A1:B6", "Other!A1"),
    "the first cell moved": ("move_range", "B1", "F1"),
    "the first cells moved": ("move_range", "A1:B2", "D8"),
    "the first cell moved to another sheet": ("move_range", "B1", "Other!F1"),
    "a later cell moved": ("move_range", "B4", "F1"),
    "later cells moved to another sheet": ("move_range", "B2:B4", "Other!E1"),
    "later cells moved over the first": ("move_range", "B3:B4", "B1"),
    "all moved": ("move_range", "B1:B6", "Other!E1"),
    "the cells read moved": ("move_range", "A2:A3", "E1"),
    "the first cells merged": ("merge_cells", "B1:C2", None),
    "later cells merged": ("merge_cells", "A3:B4", None),
    "the first cell merged": ("merge_cells", "B1:C1", None),
}


@pytest.mark.parametrize("edit", EDITS.values(), ids=EDITS)
def test_an_edit_leaves_the_formulas_written_out_ones_do(tmp_path, edit):
    method, box, to = edit
    found = []
    for make in (_plain, _file):
        path, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
        make(path)
        said: list[xlcraft.Notice] = []
        with xlcraft.open(path, on_notice=said.append) as book:
            book.create_sheet("Other")
            if to is None:
                book["Sheet1"].merge_cells(box, discard=True)
            else:
                replace = {"replace": True} if method == "move_range" else {}
                getattr(book["Sheet1"], method)(box, to, **replace)
            book.save(out)
        # a block given one cell over filled cells is said; formulas that lose cells are counted
        assert {n.code for n in said} <= {"copy.replaces_cells", "references.lost"}
        with xlcraft.open(out) as book:
            cells = [f"{c}{r}" for c in "ABCDEFG" for r in range(1, 12)]
            found.append(
                {(s, a): (book[s].formula(a), book[s].value(a)) for s in ("Sheet1", "Other")
                 for a in cells}
            )  # fmt: skip
    assert found[1] == found[0]
    assert not any("#REF!" in (f or "") for f, _ in found[0].values())
