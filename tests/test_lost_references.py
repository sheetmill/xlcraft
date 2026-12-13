"""What an edit leaves reading cells that are gone is reported: ``references.lost``."""

from __future__ import annotations

import io
import re
import zipfile
from collections.abc import Callable, Iterator
from pathlib import Path

import pytest

import xlcraft
from tests.test_shared_formulas import _file

CAPTURES = Path(__file__).parent / "captures"
Edit = Callable[[xlcraft.Workbook], object]
NONE = {
    "formulas": 0, "names": 0, "charts": 0, "conditional_formats": 0, "data_validations": 0,
    "sparklines": 0, "pivot_tables": 0,
}  # fmt: skip


@pytest.fixture
def book() -> Iterator[xlcraft.Workbook]:
    with xlcraft.new() as made:
        sheet = made["Sheet1"]
        sheet.set_values("A1", [[r * c for c in range(1, 6)] for r in range(1, 7)])
        reader = made.create_sheet("Read er", activate=False)
        reader.set_formula("A1", "=Sheet1!A2")
        reader.set_formula("A2", "=SUM(Sheet1!A1:A4)")
        reader.set_formula("A3", '="#REF!"&Sheet1!B5')
        reader.set_formula("A4", "=#REF!+Sheet1!C2")
        reader.set_formula("A5", "=#REF!+Sheet1!C5")
        sheet.set_formula("G2", "=E2")  # goes with row 2
        sheet.set_formula("G5", "=E2+E5")
        made.define_name("Two", "=Sheet1!$B$2")
        made.define_name("Five", "=Sheet1!$B$5")
        yield made


def lost(book: xlcraft.Workbook) -> list[xlcraft.Notice]:
    return [n for n in book.notices if n.code == "references.lost"]


def test_a_deleted_row(book: xlcraft.Workbook) -> None:
    book["Sheet1"].delete_rows(2)
    (notice,) = lost(book)
    assert notice.sheet == "Sheet1"
    assert notice.outcome == "changed"
    assert notice.cells == ("Sheet1!G4", "'Read er'!A1", "'Read er'!A4")
    assert dict(notice.context) == NONE | {"formulas": 3, "names": 1}
    assert notice.count == 4
    assert notice.message == (
        "3 formulas and 1 name lost cells they read (#REF!): Sheet1!G4, 'Read er'!A1, 'Read er'!A4"
    )


def test_nothing_is_said_where_nothing_broke(book: xlcraft.Workbook) -> None:
    book["Sheet1"].delete_rows(3)
    book["Sheet1"].insert_rows(1)
    book["Read er"].delete_rows(4)  # itself broken before, and gone
    book["Sheet1"].copy_range("A1:B2", "J1")
    book.rename_sheet("Sheet1", "Other")
    assert lost(book) == []


def test_two_edits_add_up(book: xlcraft.Workbook) -> None:
    book["Sheet1"].delete_rows(5)
    book["Sheet1"].delete_rows(2)
    (notice,) = lost(book)
    assert dict(notice.context) == NONE | {"formulas": 4, "names": 2}
    assert notice.count == 6
    assert notice.message.endswith(" and 1 more")


def test_a_deleted_sheet(book: xlcraft.Workbook) -> None:
    book.delete_sheet("Sheet1")
    (notice,) = lost(book)
    assert notice.sheet == "Sheet1"
    assert dict(notice.context) == NONE | {"formulas": 5, "names": 2}


@pytest.mark.parametrize(
    "edit",
    [
        lambda b: b["Sheet1"].delete_columns("B"),
        lambda b: b["Sheet1"].delete_cells("B5", shift="up"),
        lambda b: b["Sheet1"].move_range("J1", "B5", replace=True),
    ],
)
def test_a_text_that_reads_ref_is_no_lost_reference(edit: Edit, book: xlcraft.Workbook) -> None:
    edit(book)
    (notice,) = lost(book)
    assert "'Read er'!A3" in notice.cells
    book["Read er"].delete_rows(6)
    assert len(lost(book)) == 1


def test_a_broken_formula_moved_is_not_counted_again(book: xlcraft.Workbook) -> None:
    book["Read er"].move_range("A4:A5", "C9")
    book["Read er"].insert_columns("A")
    book["Read er"].delete_rows(1)
    book["Read er"].delete_columns("A")
    assert lost(book) == []


def test_rules_and_sparklines(book: xlcraft.Workbook) -> None:
    sheet = book["Read er"]
    sheet.add_conditional_format("C1:C9", xlcraft.cf.Formula("=Sheet1!$B$2>1", fill="#FF0000"))
    sheet.add_data_validation("D1:D9", xlcraft.dv.List("=Sheet1!$A$2:$C$2"))
    sheet.add_sparklines("E1", "Sheet1!A2:E2")
    book["Sheet1"].delete_rows(2)
    (notice,) = lost(book)
    assert dict(notice.context) == NONE | {
        "formulas": 3, "names": 1, "conditional_formats": 1, "data_validations": 1,
        "sparklines": 1,
    }  # fmt: skip
    sheet.delete_rows(8)  # the broken rules shrink: nothing more is lost
    context = dict(lost(book)[0].context)
    assert (context["conditional_formats"], context["data_validations"]) == (1, 1)


def test_a_sparkline_kept_without_data(book: xlcraft.Workbook) -> None:
    """Excel keeps it, without data (xlrecalc's capture ``structure_sparklines``): it is told."""
    sheet = book["Read er"]
    sheet.add_sparklines("E1", "Sheet1!A2:E2")
    sheet.add_sparklines("F1", "Sheet1!A3:E3")
    book["Sheet1"].delete_rows(2)
    assert dict(lost(book)[0].context)["sparklines"] == 1
    with zipfile.ZipFile(io.BytesIO(book._rebase())) as saved:
        xml = "".join(saved.read(n).decode() for n in saved.namelist() if "worksheets/sheet" in n)
    assert set(re.findall(r"<x14:sparkline>(.*?)</x14:sparkline>", xml)) == {
        "<xm:sqref>E1</xm:sqref>", "<xm:f>Sheet1!A2:E2</xm:f><xm:sqref>F1</xm:sqref>",
    }  # fmt: skip
    book["Sheet1"].delete_rows(5)  # it reads nothing now: nothing more is lost
    assert dict(lost(book)[0].context)["sparklines"] == 1


def _sparklines(book: xlcraft.Workbook) -> set[str]:
    with zipfile.ZipFile(io.BytesIO(book._rebase())) as saved:
        xml = "".join(saved.read(n).decode() for n in saved.namelist() if "worksheets/sheet" in n)
    return {re.sub(r"</?xm:\w+>", " ", x).strip() for x in re.findall(
        r"<x14:sparkline>(.*?)</x14:sparkline>", xml)}  # fmt: skip


def test_sparklines_copied_and_moved(book: xlcraft.Workbook) -> None:
    """As xlrecalc's capture ``structure_sparklines``: a copy reads from where it is, a move keeps
    its data, one moved to another sheet goes, and none of it is a sparkline that lost its data."""
    sheet = book["Sheet1"]
    sheet.add_sparklines("G1:G2", "A1:E2")
    sheet.copy_range("G1", "H6")
    sheet.move_range("G2", "J9")
    sheet.move_range("G1", "'Read er'!J1")
    assert _sparklines(book) == {"Sheet1!B6:F6  H6", "Sheet1!A2:E2  J9"}
    assert lost(book) == []


def test_a_pivot_tables_source(book: xlcraft.Workbook) -> None:
    book["Sheet1"].set_values("A1", [["One", "Two"]])
    table = book.create_sheet("Pivot", activate=False)
    table.add_pivot_table("Sheet1!A1:B4", "A3", rows=["One"], values=[("Two", "sum")])
    book["Sheet1"].delete_rows(3)
    assert lost(book) == []
    book.delete_sheet("Sheet1")
    assert dict(lost(book)[0].context)["pivot_tables"] == 1


def test_moved_cells_take_their_readers_along(book: xlcraft.Workbook) -> None:
    book["Sheet1"].move_range("A2:C2", "A20")
    assert lost(book) == []
    book["Sheet1"].move_range("A1", "A20", replace=True)
    (notice,) = lost(book)
    assert notice.cells == ("'Read er'!A1",)


def test_the_callers_own_handler() -> None:
    said: list[xlcraft.Notice] = []
    with xlcraft.new(on_notice=said.append) as book:
        book["Sheet1"].set_formula("B1", "=A2")
        book["Sheet1"].delete_rows(2)
    assert [n.code for n in said] == ["references.lost"]


def test_a_chart_whose_series_read_the_cells() -> None:
    with xlcraft.open(CAPTURES / "structure_objects_base.xlsx") as book:
        book["S"].move_range("Z2:Z10", "B2", replace=True)
        (notice,) = lost(book)
    assert dict(notice.context)["charts"] == 1


def test_a_formula_filled_down_counts_in_each_cell(tmp_path: Path) -> None:
    path = tmp_path / "filled.xlsx"
    _file(path)  # B1:B6 =A1*2, kept once
    with xlcraft.open(path) as book:
        book["Sheet1"].delete_columns("A")
        (notice,) = lost(book)
    assert notice.cells == tuple(f"Sheet1!A{n}" for n in range(1, 7))


def test_a_deleted_name(book: xlcraft.Workbook) -> None:
    """Formulas and names that use it read nothing: ``#NAME?`` (capture ``overwrites_5``)."""
    reader = book["Read er"]
    reader.set_formula("B1", "=Two*2")
    reader.set_formula("B2", '="Two"&1')  # a text, not the name
    book.define_name("Twice", "=Two*2")
    book.delete_name("Two")
    (notice,) = lost(book)
    assert notice.sheet is None
    assert (notice.context["formulas"], notice.context["names"]) == (1, 1)
    assert notice.cells == ("'Read er'!B1",)
    assert "lost the name Two" in notice.message
    assert "#NAME?" in notice.message


def test_a_deleted_pivot_table_read_by_getpivotdata(book: xlcraft.Workbook) -> None:
    """``#REF!`` where ``GETPIVOTDATA`` names one of its cells (capture ``overwrites_5``)."""
    book["Sheet1"].set_values("A1", [["One", "Two"]])
    table = book.create_sheet("Pivot", activate=False)
    table.add_pivot_table("Sheet1!A1:B4", "A3", rows=["One"], values=[("Two", "sum")], name="PT")
    table.set_formula("F1", '=GETPIVOTDATA("Two",$A$3)')
    book["Read er"].set_formula("B1", '=GETPIVOTDATA("Two",Pivot!$A$3)')
    book["Read er"].set_formula("B2", '=GETPIVOTDATA("Two",$A$3)')  # its own sheet's A3
    table.delete_pivot_table("PT")
    (notice,) = lost(book)
    assert (notice.sheet, notice.context["formulas"]) == ("Pivot", 2)
    assert set(notice.cells) == {"Pivot!F1", "'Read er'!B1"}


def test_a_deleted_source_names_its_tables(book: xlcraft.Workbook) -> None:
    book["Sheet1"].set_values("A1", [["One", "Two"]])
    table = book.create_sheet("Pivot", activate=False)
    table.add_pivot_table("Sheet1!A1:B4", "A3", rows=["One"], values=[("Two", "sum")], name="PT")
    book.delete_sheet("Sheet1")
    (notice,) = lost(book)
    assert notice.context["pivot_table_names"] == "Pivot!PT"
    assert "Pivot!PT" in notice.message
