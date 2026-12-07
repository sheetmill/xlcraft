import pytest
import xlrecalc

import xlcraft


def test_sheets_added_moved_hidden_and_named():
    with xlcraft.new() as book:
        added = book.create_sheet()
        assert (added.name, added.index) == ("Sheet2", 1)
        book.set_active_sheet("Sheet1")
        book.create_sheet("Data", before="Sheet1", activate=False)
        assert [s.name for s in book.sheets] == ["Data", "Sheet1", "Sheet2"]
        book.move_sheet("data", after="Sheet2")
        assert [s.name for s in book.sheets] == ["Sheet1", "Sheet2", "Data"]
        with pytest.raises(ValueError, match="before or after"):
            book.move_sheet("Data")
        with pytest.raises(ValueError, match="not both"):
            book.create_sheet(before="Sheet1", after="Sheet2")
        with pytest.raises(KeyError):
            book.create_sheet(after="Nowhere")
        with pytest.raises(ValueError, match="not a sheet name"):
            book.create_sheet("a:b")
        book.set_sheet_visibility("Sheet2", "very_hidden")
        assert book["Sheet2"].visibility == "very_hidden"
        with pytest.raises(ValueError, match="write 'very_hidden'"):
            book.set_sheet_visibility("Data", "veryHidden")  # type: ignore[arg-type]
        book.set_sheet_visibility("Data", "hidden")
        with pytest.raises(xlcraft.RefusedError) as caught:
            book.set_sheet_visibility("Sheet1", "hidden")
        assert caught.value.code == "sheets.last_visible"
        book.define_name("Rate", "=0.05")
        book["Sheet1"].set_formula("A1", "=Rate*2")
        assert book["Sheet1"].value("A1") == 0.1
        with pytest.raises(xlrecalc.FormulaError):
            book.define_name("Bad", "0.05")
        book.define_name("Noted", "=1", comment="why\nnot")
        book.define_name("Noted", "=2")  # None keeps the comment, as Names.Add does
        book.delete_name("Rate")
        with pytest.raises(KeyError):
            book.delete_name("Rate")
        book["Sheet1"].set_tab_color(xlcraft.ThemeColor(4, 0.4))
        with pytest.raises(TypeError):
            book["Sheet1"].set_tab_color(255)  # type: ignore[arg-type]


def test_name_comment_written_as_excel_writes_it(tmp_path):
    import zipfile

    with xlcraft.new() as book:
        book.define_name("Noted", "=1", comment="why\nnot")
        book.define_name("Noted", "=2")  # None keeps the comment, as Names.Add does
        book.define_name("Plain", "=3")
        book.save(tmp_path / "out.xlsx")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        xml = z.read("xl/workbook.xml").decode()
    # xlio's capture name_comment: after name, a line break as _x000a_
    assert '<definedName name="Noted" comment="why_x000a_not">2</definedName>' in xml
    assert '<definedName name="Plain">3</definedName>' in xml
