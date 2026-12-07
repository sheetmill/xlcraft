"""convert_to_range: a table turned back into cells, formulas naming it rewritten."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

import xlcraft

CAPTURES = Path(__file__).parent / "captures"


def _book() -> xlcraft.Workbook:
    book = xlcraft.new()
    sheet = book["Sheet1"]
    sheet.set_values("A1", [["Item", "Qty"], ["a", 1], ["b", 2]])
    sheet.add_table("A1:B3")
    return book


@pytest.mark.parametrize(
    ("where", "formula"),
    [("Sheet1", "D1"), ("Other", "A1")],
)
def test_a_formula_naming_the_table_names_its_cells_after(tmp_path, where, formula):
    """Convert to Range: the reference becomes the cells, the table's sheet named and every
    part absolute (xlrecalc's capture ``structure_table_names``, both platforms)."""
    book = _book()
    sheet = book.create_sheet("Other") if where == "Other" else book["Sheet1"]
    sheet.set_formula(formula, "=SUM(table1[Qty])")
    book.convert_to_range("Table1")
    out = tmp_path / "converted.xlsx"
    book.save(out)
    with xlcraft.open(out) as again:
        cell = again[where].cells(formula)[0][0]
        assert (cell.formula, cell.value) == ("=SUM(Sheet1!$B$2:$B$3)", 3)


def test_a_this_row_reference_reads_its_own_row_after(tmp_path):
    book = xlcraft.new(fill_table_columns=False)
    sheet = book["Sheet1"]
    sheet.set_values("A1", [["Item", "Qty", "Twice"], ["a", 1, None], ["b", 2, None]])
    sheet.add_table("A1:C3", name="Tb")
    sheet.set_formula("C2", "=[@Qty]*2")
    sheet.set_formula("C3", "=[@Qty]*2")
    book.convert_to_range("Tb")
    out = tmp_path / "converted.xlsx"
    book.save(out)
    with xlcraft.open(out) as again:
        cells = again["Sheet1"].cells("C2:C3")
        assert [(c[0].formula, c[0].value) for c in cells] == [
            ("=Sheet1!$B2*2", 2),
            ("=Sheet1!$B3*2", 4),
        ]


def test_a_plain_table_converts_and_an_unknown_one_is_refused(tmp_path):
    book = _book()
    book["Sheet1"].set_formula("D1", '="Table1[Qty]"&SUM(B2:B3)')  # in a text: not a reference
    with pytest.raises(ValueError, match="no table"):
        book.convert_to_range("Nope")
    book.convert_to_range("TABLE1")
    out = tmp_path / "converted.xlsx"
    book.save(out)
    with zipfile.ZipFile(out) as z:
        names = z.namelist()
        sheet = z.read("xl/worksheets/sheet1.xml")
    assert not [n for n in names if "/tables/" in n]
    assert b"tablePart" not in sheet
    with xlcraft.open(out) as again:
        assert again["Sheet1"].values("A1:B3") == [["Item", "Qty"], ["a", 1], ["b", 2]]


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_filled_column_converts_as_excel_converts_it(tmp_path, platform):
    """Capture ``table_convert_calc``: the table goes, its formulas name the cells, and every cell
    keeps its own number format; the column's data format is not drawn into the cells. Excel's
    save then drops the unused ``dxf``, which is kept here (a known deviation)."""
    from capture.table_convert_calc import CASES, _name, state

    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    capture = folder / f"table_convert_calc{'_mac' if platform == 'mac' else ''}.tsv"
    rows = [line for line in capture.read_text("utf-8").splitlines() if not line.startswith("#")]
    for case in CASES:
        out = tmp_path / f"{case}.xlsx"
        with xlcraft.open(folder / _name(case, platform), platform=platform) as book:
            book.convert_to_range("Sales")
            book.save(out)
        expected = [r.split("\t", 1)[1] for r in rows if r.startswith(f"{case}\t")]
        ours = state(out)
        assert [line for line in ours if not line.startswith("dxfs")] == [
            line for line in expected if not line.startswith("dxfs")
        ], case
