import re
import zipfile

import pytest
import xlrecalc

import xlcraft
from tests.workbooks import write


def _xml(path):
    with zipfile.ZipFile(path) as z:
        return z.read("xl/worksheets/sheet1.xml").decode()


def test_set_formula_as_typed_in_the_formula_bar(tmp_path):
    with xlcraft.open(write(tmp_path / "in.xlsx", "")) as book:
        sheet = book["Data"]
        sheet.set_values("A1", [[1], [2], [3]])
        sheet.set_formula("B1", "=sum(a1:a3)")
        sheet.set_formula("C1", "=A1:A3*10")
        for bad in ("SUM(A1)", "=1+", "=IF(1)", "=SUM(A1:A3"):  # nothing is completed
            with pytest.raises(xlrecalc.FormulaError):
                sheet.set_formula("D1", bad)
        assert sheet.formula("B1") == "=SUM(A1:A3)"
        assert sheet.values("B1:C3") == [[6.0, 10.0], [None, 20.0], [None, 30.0]]
        sheet.set_formula("E1", "=123456789012*10")
        book.save(tmp_path / "out.xlsx")
    xml = _xml(tmp_path / "out.xlsx")
    assert '<c r="C1" cm="1"><f t="array" ref="C1:C3">A1:A3*10</f>' in xml
    assert "<cols>" not in xml  # a script's formula never widens a column
    assert "D1" not in xml


def test_set_array_formula_fills_its_range(tmp_path):
    with xlcraft.open(write(tmp_path / "in.xlsx", "")) as book:
        sheet = book["Data"]
        sheet.set_values("A1", [[1, "x"], [2, "y"], [3, "z"]])
        sheet.set_array_formula("B1:B3", "=A1:A3*2")
        assert sheet.values("B1:B3") == [[2.0], [4.0], [6.0]]
        book.save(tmp_path / "out.xlsx")
    xml = _xml(tmp_path / "out.xlsx")
    assert '<f t="array" ref="B1:B3">A1:A3*2</f>' in xml
    assert "cm=" not in xml  # a legacy array, not a dynamic one


def test_clear_as_excels_clear_menu(tmp_path):
    with xlcraft.open(write(tmp_path / "in.xlsx", "")) as book:
        sheet = book["Data"]
        for row in (1, 2, 3):
            sheet.set_values(f"A{row}", [[5, "t"]])
            sheet.format(f"A{row}:B{row}", font=xlcraft.Font(bold=True))
        sheet.clear("A1:B1")
        sheet.clear("A2:B2", "formats")
        sheet.clear("A3:B3", "all")
        sheet.clear("A1:B3", "notes")  # nothing to clear
        assert sheet.values("A1:B3") == [[None, None], [5.0, "t"], [None, None]]
        assert sheet.cell_format("A1").font.bold
        assert not sheet.cell_format("A2").font.bold
        with pytest.raises(ValueError, match="what must be"):
            sheet.clear("A1", "everything")  # type: ignore[arg-type]
        book.save(tmp_path / "out.xlsx")
    xml = _xml(tmp_path / "out.xlsx")
    assert 'r="A3"' not in xml


def test_clear_formats_cuts_conditional_formats(tmp_path):
    rows = '<row r="1"><c r="A1"><v>1</v></c></row>'
    source = write(tmp_path / "in.xlsx", rows)
    with zipfile.ZipFile(source) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].replace(
        b"</sheetData>",
        b'</sheetData><conditionalFormatting sqref="A1:B2"><cfRule type="cellIs" priority="1" '
        b'operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>',
    )
    with zipfile.ZipFile(source, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    with xlcraft.open(source) as book:
        sheet = book["Data"]
        sheet.clear("A1")  # contents leave conditional formats alone
        sheet.clear("C3", "formats")  # a range no format covers
        sheet.clear("B2", "formats")
        book.save(tmp_path / "out.xlsx")
    assert re.search(r'sqref="[^"]*"', _xml(tmp_path / "out.xlsx"))[0] == 'sqref="A1:B1 A2"'


def test_array_formula_cells_hold_their_values(tmp_path):
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        for row in (1, 2, 3):
            sheet.set(f"A{row}", row)
        sheet.set("D2", "old")
        sheet.set_array_formula("D1:D3", "=A1:A3*2")
        book.save(tmp_path / "out.xlsx")
    xml = _xml(tmp_path / "out.xlsx")
    assert re.findall(r'<c r="D[23]"[^>]*><v>([^<]*)</v>', xml) == ["4", "6"]
