"""Calculated columns and table renames, as xlrecalc makes them from Excel's captures.

The behavior rests on xlrecalc's capture ``structure_table_names`` (both platforms, typed and
through the object model): a formula entered in a table's data row fills its column when the
column's other data cells are empty or it is a calculated column; renames follow every reference.
"""

from __future__ import annotations

import io
import re
import zipfile

import pytest
import xlrecalc

import xlcraft


def _book(**options: bool) -> xlcraft.Workbook:
    book = xlcraft.new(**options)
    sheet = book["Sheet1"]
    sheet.set_values(
        "A1", [["Item", "Amount", "Twice"], ["a", 1, None], ["b", 2, None], ["c", 3, None]]
    )
    sheet.add_table("A1:C4", name="Tb")
    return book


def _parts(path) -> tuple[bytes, bytes]:
    with zipfile.ZipFile(path) as z:
        return z.read("xl/worksheets/sheet1.xml"), z.read("xl/tables/table1.xml")


def _formulas(sheet_xml: bytes) -> dict[str, str]:
    return {
        m[0].decode(): m[1].decode()
        for m in re.findall(rb'<c r="([A-Z]+\d+)"[^>]*>\s*<f[^>]*>([^<]*)</f>', sheet_xml)
    }


@pytest.mark.parametrize("recalculate", ["excel", "off"])
@pytest.mark.parametrize("how", ["set_formula", "enter"])
def test_a_formula_entered_in_a_table_fills_its_column(tmp_path, how, recalculate):
    book = _book()
    getattr(book["Sheet1"], how)("C3", "=[@amount]*2")
    out = tmp_path / "filled.xlsx"
    book.save(out, recalculate=recalculate)
    sheet_xml, table_xml = _parts(out)
    assert _formulas(sheet_xml) == {f"C{r}": "Tb[[#This Row],[Amount]]*2" for r in (2, 3, 4)}
    assert b"<calculatedColumnFormula>Tb[[#This Row],[Amount]]*2</calculatedColumnFormula>" in (
        table_xml
    )
    if recalculate == "excel":
        with xlcraft.open(out) as again:
            assert again["Sheet1"].values("C2:C4") == [[2], [4], [6]]


def test_with_the_option_off_only_the_cell_is_set(tmp_path):
    book = _book(fill_table_columns=False)
    book["Sheet1"].set_formula("C3", "=[@Amount]*2")
    out = tmp_path / "one.xlsx"
    book.save(out)
    sheet_xml, table_xml = _parts(out)
    assert _formulas(sheet_xml) == {"C3": "Tb[[#This Row],[Amount]]*2"}
    assert b"calculatedColumnFormula" not in table_xml


def test_a_column_holding_a_value_is_not_filled(tmp_path):
    book = _book()
    book["Sheet1"].set("C4", 9)
    book["Sheet1"].set_formula("C2", "=[@Amount]*2")
    out = tmp_path / "one.xlsx"
    book.save(out)
    sheet_xml, _ = _parts(out)
    assert _formulas(sheet_xml) == {"C2": "Tb[[#This Row],[Amount]]*2"}


def test_a_formula_outside_a_table_is_only_the_cell(tmp_path):
    book = _book()
    book["Sheet1"].set_formula("E2", "=SUM(tb[amount])")
    out = tmp_path / "outside.xlsx"
    book.save(out)
    sheet_xml, _ = _parts(out)
    assert _formulas(sheet_xml) == {"E2": "SUM(Tb[Amount])"}


def test_a_new_formula_in_a_calculated_column_refills_it(tmp_path):
    book = _book()
    book["Sheet1"].set_formula("C2", "=[@Amount]*2")
    book["Sheet1"].set_formula("C4", "=[@Amount]*3")
    out = tmp_path / "refilled.xlsx"
    book.save(out)
    sheet_xml, _ = _parts(out)
    assert set(_formulas(sheet_xml).values()) == {"Tb[[#This Row],[Amount]]*3"}
    with xlcraft.open(out) as again:
        assert again["Sheet1"].values("C2:C4") == [[3], [6], [9]]


def test_a_renamed_table_is_named_anew_everywhere(tmp_path):
    book = _book()
    other = book.create_sheet("Other")
    other.set_formula("A1", "=SUM(Tb[Amount])")
    other.set_formula("A2", '=INDIRECT("Tb[Amount]")')
    book.rename_table("tb", "Sales")
    out = tmp_path / "renamed.xlsx"
    book.save(out)
    with xlcraft.open(out) as again:
        assert again["Other"].cells("A1")[0][0].formula == "=SUM(Sales[Amount])"
        assert again["Other"].cells("A2")[0][0].formula == '=INDIRECT("Tb[Amount]")'
    _, table_xml = _parts(out)
    assert b'name="Sales"' in table_xml
    assert b'displayName="Sales"' in table_xml


@pytest.mark.parametrize(
    ("new", "code"), [("A1", "table.name_invalid"), ("TB", "table.name_taken")]
)
def test_a_rename_excel_refuses_is_refused(new, code):
    book = _book()
    with pytest.raises(xlcraft.RefusedError) as e:
        book.rename_table("Tb", new)
    assert e.value.code == code


def test_a_renamed_column_is_named_anew_with_its_header(tmp_path):
    book = _book()
    book["Sheet1"].set_formula("C2", "=[@Amount]*2")
    book["Sheet1"].set_formula("E1", "=SUM(Tb[Amount])")
    book.rename_table_column("Tb", "Amount", "Price")
    out = tmp_path / "column.xlsx"
    book.save(out)
    sheet_xml, table_xml = _parts(out)
    formulas = _formulas(sheet_xml)
    assert formulas["E1"] == "SUM(Tb[Price])"
    assert formulas["C3"] == "Tb[[#This Row],[Price]]*2"
    assert b'name="Price"' in table_xml
    assert b"<calculatedColumnFormula>Tb[[#This Row],[Price]]*2" in table_xml
    with xlcraft.open(out) as again:
        assert again["Sheet1"].values("B1") == [["Price"]]


@pytest.mark.parametrize(
    ("new", "code"), [("Item", "table.column_taken"), ("", "table.column_empty")]
)
def test_a_column_rename_excel_changes_otherwise_is_refused(new, code):
    book = _book()
    with pytest.raises(xlcraft.RefusedError) as e:
        book.rename_table_column("Tb", "Amount", new)
    assert e.value.code == code


def test_the_workbook_finds_a_table_on_any_sheet(tmp_path):
    book = xlcraft.new()
    other = book.create_sheet("Other")
    other.set_values("B2", [["Name", "Qty"], ["a", 1], ["b", 2]])
    other.add_table("B2:C4", name="Stock")
    book["Sheet1"].set_formula("A1", "=SUM(Stock[Qty])")
    book.rename_table_column("stock", "Qty", "Count")
    book.rename_table("STOCK", "Store")
    with pytest.raises(ValueError, match="no table"):
        book.convert_to_range("Stock")
    book.convert_to_range("store")
    out = tmp_path / "found.xlsx"
    book.save(out)
    with xlcraft.open(out) as again:
        cell = again["Sheet1"].cells("A1")[0][0]
        assert (cell.formula, cell.value) == ("=SUM(Other!$C$3:$C$4)", 3)
        assert again["Other"].values("C2") == [["Count"]]


def test_a_formula_is_stored_naming_its_table_when_it_is_set():
    """Before any save, the part holds the form Excel stores (xlrecalc's ``structure.qualify``)."""
    book = _book(fill_table_columns=False)
    book["Sheet1"].set_formula("C3", "=[@amount]*2")
    book["Sheet1"].enter("E1", "=sum(tb[amount])")
    with zipfile.ZipFile(io.BytesIO(book._rebase())) as z:
        formulas = _formulas(z.read("xl/worksheets/sheet1.xml"))
    assert formulas == {"C3": "Tb[[#This Row],[Amount]]*2", "E1": "SUM(Tb[Amount])"}


def test_a_this_row_reference_outside_a_table_is_refused_as_excel_refuses_it():
    book = _book()
    with pytest.raises(xlrecalc.FormulaError):
        book["Sheet1"].set_formula("E3", "=[@Amount]")
