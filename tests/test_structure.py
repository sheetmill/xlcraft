"""Structural edits: rows, columns, cells shifted, sheets renamed and deleted."""

import re
import zipfile

import pytest

import xlcraft
from xlcraft._structure import Lines


def _book():
    book = xlcraft.new()
    sheet = book["Sheet1"]
    for row in (1, 2, 3):
        sheet.set(f"A{row}", row)
    sheet.set_formula("B1", "=SUM(A1:A3)")
    sheet.set_formula("B4", "=ROW()")
    other = book.create_sheet("Other")
    other.set_formula("A1", "=Sheet1!A3*10")
    book.define_name("Top", "=Sheet1!$A$1:$A$3")
    return book


def test_lines_move_cells_as_the_edit_does():
    down = Lines(True, 3, 2)
    assert (down.cell(2, 1), down.cell(3, 1), down.line(7)) == ((2, 1), (5, 1), 9)
    up = Lines(True, 3, -2)
    assert (up.cell(3, 1), up.cell(4, 9), up.cell(5, 1)) == (None, None, (3, 1))
    shifted = Lines(False, 2, 1, span=(4, 6))
    assert (shifted.cell(4, 2), shifted.cell(7, 2)) == ((4, 3), (7, 2))


def test_rows_inserted_move_formulas_names_and_values(tmp_path):
    with _book() as book:
        sheet = book["Sheet1"]
        sheet.insert_rows(2, 2)
        assert sheet.values("A1:B6") == [
            [1.0, 6.0], [None, None], [None, None], [2.0, None], [3.0, None], [None, 6.0],
        ]  # fmt: skip
        assert book["Other"].formula("A1") == "=Sheet1!A5*10"
        book.save(tmp_path / "out.xlsx")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        workbook = z.read("xl/workbook.xml").decode()
        assert "xl/calcChain.xml" not in z.namelist()
    assert '<definedName name="Top">Sheet1!$A$1:$A$5</definedName>' in workbook


def test_sheet_renamed_and_deleted():
    with _book() as book:
        book.rename_sheet("Sheet1", "Data")
        assert book["Other"].formula("A1") == "=Data!A3*10"
        assert [s.name for s in book.sheets] == ["Data", "Other"]
        with pytest.raises(xlcraft.RefusedError) as caught:
            book.rename_sheet("Other", "data")
        assert caught.value.code == "sheets.name_taken"
        for bad in ("", "a" * 32, "a:b", "'x", "History"):
            with pytest.raises(xlcraft.RefusedError) as caught:
                book.rename_sheet("Other", bad)
            assert caught.value.code == "sheets.name_invalid"
        book.delete_sheet("Data")
        assert book["Other"].formula("A1") == "=#REF!*10"
        assert [s.name for s in book.sheets] == ["Other"]
        with pytest.raises(xlcraft.RefusedError) as caught:
            book.delete_sheet("Other")
        assert caught.value.code == "sheets.last_visible"


def test_refusals_change_nothing():
    with _book() as book:
        sheet = book["Sheet1"]
        sheet.set_array_formula("D1:D3", "=A1:A3*2")
        with pytest.raises(xlcraft.RefusedError) as caught:
            sheet.insert_rows(2)
        assert caught.value.code == "rows.legacy_array"
        with pytest.raises(xlcraft.RefusedError) as caught:
            sheet.delete_cells("D2:E2", shift="up")
        assert caught.value.code == "cells.legacy_array"
        sheet.set("C1048576", 1)
        with pytest.raises(xlcraft.RefusedError) as caught:
            sheet.insert_rows("5")
        assert caught.value.code == "rows.off_grid"
        assert book["Other"].formula("A1") == "=Sheet1!A3*10"
        with pytest.raises(ValueError, match="whole rows"):
            sheet.insert_cells("3:4", shift="down")


def test_cells_shifted_down_keep_other_columns():
    with _book() as book:
        sheet = book["Sheet1"]
        sheet.insert_cells("A2:A3", shift="down")
        assert sheet.values("A1:A5") == [[1.0], [None], [None], [2.0], [3.0]]
        assert sheet.formula("B4") == "=ROW()"
        assert sheet.value("B1") == 6.0  # SUM(A1:A5)
        assert book["Other"].formula("A1") == "=Sheet1!A5*10"


def test_own_records_move_with_their_cells(tmp_path):
    with _book() as book:
        sheet = book["Sheet1"]
        sheet.enter("C5", "=A3+1")
        sheet.insert_rows(1)
        assert sheet.entered == {(2, 2): "=SUM(A2:A4)", (5, 2): "=ROW()", (6, 3): "=A4+1"}
        assert sheet.value("C6") == 4.0
        sheet.delete_columns("C")
        assert sheet.entered == {(2, 2): "=SUM(A2:A4)", (5, 2): "=ROW()"}
        book.save(tmp_path / "out.xlsx")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    assert not re.search(r'<c r="C6"[^>]*><f>', xml)


def test_notes_move_and_a_part_not_moved_yet_refuses_the_edit(tmp_path):
    from tests.test_captures import CAPTURES

    base = CAPTURES / "clear_mac_base.xlsx"  # notes in C1, C3, ...
    with xlcraft.open(base, platform="mac") as book:
        book.sheets[0].insert_rows(2)
        book.save(tmp_path / "out.xlsx")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        comments = z.read("xl/comments1.xml").decode()
        vml = z.read("xl/drawings/vmlDrawing1.vml").decode()
    assert re.findall(r'<comment ref="([^"]+)"', comments)[:2] == ["C1", "C4"]
    assert re.findall(r"<x:Row>(\d+)</x:Row>", vml)[:2] == ["0", "3"]
    # a sheet's custom views hold places xlrecalc does not move yet: refused, nothing changed
    with xlcraft.new() as book:
        book["Sheet1"].set("A1", 1)
        book.save(tmp_path / "views.xlsx")
    with zipfile.ZipFile(tmp_path / "views.xlsx") as z:
        parts = {n: z.read(n) for n in z.namelist()}
    view = b'<customSheetViews><customSheetView guid="{00000000-0000-0000-0000-000000000001}">'
    view += b'<selection activeCell="B3" sqref="B3"/></customSheetView></customSheetViews>'
    parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].replace(
        b"<pageMargins", view + b"<pageMargins"
    )
    with zipfile.ZipFile(tmp_path / "views.xlsx", "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    with xlcraft.open(tmp_path / "views.xlsx") as book:
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            book["Sheet1"].insert_rows(1)
        assert caught.value.code == "structure.custom_views"
        assert book["Sheet1"].value("A1") == 1


def test_arguments_are_checked():
    with _book() as book:
        sheet = book["Sheet1"]
        with pytest.raises(ValueError, match="one row"):
            sheet.insert_rows("2:3")
        with pytest.raises(ValueError, match="count"):
            sheet.delete_columns("B", 0)
        with pytest.raises(ValueError, match="shift"):
            sheet.insert_cells("A1", shift="up")  # type: ignore[arg-type]
        with pytest.raises(KeyError):
            book.delete_sheet("Nowhere")
        sheet.insert_columns(2, count=2)
        assert sheet.formula("D1") == "=SUM(A1:A3)"


# Copies and moves ---------------------------------------------------------------------------


def test_copy_and_move_take_excels_refusals_and_change_nothing(tmp_path):
    book = _book()
    sheet = book["Sheet1"]
    sheet.set_array_formula("D1:D3", "=A1:A3*2")
    with pytest.raises(xlcraft.RefusedError) as e:
        sheet.copy_range("A1", "D2")
    assert e.value.code == "range.legacy_array"
    with pytest.raises(xlcraft.RefusedError) as e:
        sheet.move_range("D2", "F1")
    assert e.value.code == "range.legacy_array"
    with pytest.raises(xlcraft.RefusedError) as e:
        sheet.copy_range("A1:A3", "A1048575")
    assert e.value.code == "range.off_grid"
    with pytest.raises(ValueError, match="several areas"):
        sheet.copy_range("A1,A3", "C1")
    with pytest.raises(KeyError):
        sheet.copy_range("A1", "Nowhere!A1")
    assert sheet.formula("D1") == "=A1:A3*2"
    assert sheet.value("A1") == 1


def test_a_copy_fills_a_whole_multiple_and_a_move_follows_its_references(tmp_path):
    book = _book()
    sheet = book["Sheet1"]
    sheet.copy_range("A1:A2", "C1:D4")  # the block twice down, twice across
    assert [sheet.value(f"{c}{r}") for r in (1, 3) for c in "CD"] == [1, 1, 1, 1]
    sheet.copy_range("A1:A2", "F1:F3")  # not a multiple: once, at the top-left
    assert (sheet.value("F2"), sheet.value("F3")) == (2, None)
    sheet.move_range("A3", "Other!C3")
    assert book["Other"].formula("A1") == "=Other!C3*10"
    assert book["Other"].value("C3") == 3
    assert sheet.value("A3") is None
    out = tmp_path / "moved.xlsx"
    book.save(out)
    with xlcraft.open(out) as again:
        assert again["Other"].value("A1") == 30
        assert again["Sheet1"].value("B1") == 3  # A3 moved out of the sum's range


def test_parts_not_copied_yet_refuse_before_any_change():
    from tests.test_captures import CAPTURES

    with xlcraft.open(CAPTURES / "windows" / "structure_notes_base.xlsx") as book:
        data = book["Data"]
        with pytest.raises(xlcraft.UnsupportedError) as e:
            data.move_range("B9", "Other!Z1")  # a threaded comment moved to another sheet
        assert e.value.code == "copy.threaded_comments"
        with pytest.raises(xlcraft.UnsupportedError) as e:
            data.copy_range("B8:B9", "B9")  # a thread copied onto its own block
        assert e.value.code == "copy.threaded_comments"
        with pytest.raises(xlcraft.UnsupportedError) as e:
            book.copy_sheet("Data", after="Edge")
        assert e.value.code == "copy.threaded_comments"
        assert [s.name for s in book.sheets] == ["Data", "Other", "Gone", "Edge"]
    with xlcraft.open(CAPTURES / "windows" / "structure_more_base.xlsx") as book:
        with pytest.raises(xlcraft.UnsupportedError) as e:
            book["Tab"].copy_range("D1", "A3")
        assert e.value.code == "copy.table_growth"
        with pytest.raises(xlcraft.UnsupportedError) as e:
            book.copy_sheet("Tab", after="Tab")
        assert e.value.code == "copy.table"


def test_notes_go_with_cells_to_another_sheet_and_with_a_sheet_copy(tmp_path):
    from tests.test_captures import CAPTURES

    with xlcraft.open(CAPTURES / "windows" / "structure_notes_base.xlsx") as book:
        book["Data"].move_range("C5", "Gone!B2")  # Gone has no notes yet
        book.save(tmp_path / "moved.xlsx")
    with zipfile.ZipFile(tmp_path / "moved.xlsx") as z:
        names = z.namelist()
        parts = {n: z.read(n).decode() for n in names if "comments" in n and n.endswith(".xml")}
    noted = {n: re.findall(r'<comment ref="([^"]+)"', x) for n, x in parts.items()}
    assert ["B2"] in noted.values()
    assert all("C5" not in refs for refs in noted.values())
    assert "C5" not in noted["xl/comments1.xml"]
    with xlcraft.open(tmp_path / "moved.xlsx") as book:
        copy = book.copy_sheet("Gone", after="Edge")  # a sheet with a note, and no threads
        book.save(tmp_path / "copied.xlsx")
    with zipfile.ZipFile(tmp_path / "copied.xlsx") as z:
        names = z.namelist()
        comments = [z.read(n).decode() for n in names if re.fullmatch(r"xl/comments\d+\.xml", n)]
        shapes = [z.read(n) for n in names if n.endswith(".vml")]
    assert copy.name == "Gone (2)"
    assert sum('<comment ref="B2"' in c for c in comments) == 2
    ids = [i for vml in shapes for i in re.findall(rb"_x0000_s(\d+)", vml)]
    assert len(ids) == len(set(ids))  # each notes drawing its own shape ids


def test_sheet_copies_take_the_next_name_and_may_stay_inactive(tmp_path):
    book = _book()
    book.copy_sheet("Sheet1", after="Other")
    copy = book.copy_sheet("sheet1", before="Other", activate=False)
    assert copy.name == "Sheet1 (3)"
    assert [s.name for s in book.sheets] == ["Sheet1", "Sheet1 (3)", "Other", "Sheet1 (2)"]
    assert copy.formula("B1") == "=SUM(A1:A3)"
    with pytest.raises(xlcraft.UnsupportedError) as e:
        book.copy_sheet(book.create_sheet("x" * 28).name, after="Other")
    assert e.value.code == "copy.sheet_name"
    out = tmp_path / "copied.xlsx"
    book.save(out)
    with zipfile.ZipFile(out) as z:
        selected = [n for n in z.namelist() if n.startswith("xl/worksheets/sheet")
                    and b'tabSelected="1"' in z.read(n)]  # fmt: skip
    assert len(selected) == 1
    with xlcraft.open(out) as again:
        assert again["Sheet1 (2)"].value("B1") == 6


def test_a_sheet_copy_drops_the_sheets_ignored_errors(tmp_path):
    from tests.workbooks import SUM, write

    plain = write(tmp_path / "plain.xlsx", SUM)
    base = tmp_path / "base.xlsx"
    with zipfile.ZipFile(plain) as z, zipfile.ZipFile(base, "w") as out:
        for name in z.namelist():
            data = z.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data = data.replace(
                    b"</sheetData>",
                    b'</sheetData><ignoredErrors><ignoredError sqref="A3" formulaRange="1"/>'
                    b"</ignoredErrors>",
                )
            out.writestr(name, data)
    saved = tmp_path / "copied.xlsx"
    with xlcraft.open(base) as book:
        book.copy_sheet("Data", after="Data")
        book.save(saved)
    with zipfile.ZipFile(saved) as z:
        sheets = {n: z.read(n) for n in z.namelist() if n.startswith("xl/worksheets/sheet")}
    # as Excel's copy writes it (xlrecalc's capture structure_paste): the source keeps its own
    assert sorted(b"<ignoredErrors>" in xml for xml in sheets.values()) == [False, True]
