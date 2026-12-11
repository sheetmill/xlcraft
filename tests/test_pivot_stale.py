"""What a save says of pivot tables whose source the session changed (notice ``pivot.stale``)."""

from __future__ import annotations

import warnings
import zipfile

import pytest

import xlcraft
from xlcraft import EditNoticeWarning

CODES = {"pivot.stale", "pivot.left_to_excel"}


def _made(tmp_path, *, formulas=None, name="in.xlsx", source="Data!A1:C4", on_open=False):
    """A workbook saved with ``PT`` on ``P`` over ``Data``; ``formulas``: cells of it to compute."""
    path = tmp_path / name
    with xlcraft.new(platform="windows") as book:
        book.rename_sheet("Sheet1", "Data")
        data = book["Data"]
        data.set_values("A1", [["Region", "Amount", "Extra"], ["East", 1, 5], ["West", 2, 5],
                               ["East", 3, 5]])  # fmt: skip
        data.set("H1", 10)
        for cell, formula in (formulas or {}).items():
            data.set_formula(cell, formula)
        sheet = book.create_sheet("P")
        sheet.add_pivot_table(source, "A3", rows=["Region"], values=[("Amount", "sum")], name="PT")
        book.save(path)
        assert _said(book) == []
    if on_open:
        with zipfile.ZipFile(path) as old:
            held = {n: old.read(n) for n in old.namelist()}
        for part in held:
            if "pivotCacheDefinition" in part and "_rels" not in part:
                held[part] = held[part].replace(
                    b"<pivotCacheDefinition ", b'<pivotCacheDefinition refreshOnLoad="1" ', 1
                )
        with zipfile.ZipFile(path, "w") as new:
            for part, text in held.items():
                new.writestr(part, text)
    return path


def _said(book):
    return [(n.code, n.sheet, n.context["tables"]) for n in book.notices if n.code in CODES]


def _saved(book, **given):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", EditNoticeWarning)
        book.save(given.pop("to"), **given)
    return _said(book)


STALE = [("pivot.stale", "P", "PT")]


@pytest.mark.parametrize("recalculate", ["excel", "full", "off"])
def test_a_source_cell_set_and_not_refreshed_is_said(tmp_path, recalculate):
    out = tmp_path / "out.xlsx"
    with xlcraft.open(_made(tmp_path)) as book:
        assert _saved(book, to=out, recalculate=recalculate) == []
        book["Data"].set("H9", "elsewhere")
        assert _saved(book, to=out, recalculate=recalculate) == []
        book["Data"].set("B2", 100)
        assert _saved(book, to=out, recalculate=recalculate) == STALE
        (notice,) = [n for n in book.notices if n.code == "pivot.stale"]
        assert (notice.outcome, notice.count, notice.cells) == ("stale", 1, ("A3:B6",))
        assert notice.message == (
            "pivot table 'PT' (of Data!A1:C4) shows the values from before its source changed, and "
            "Excel does not refresh it on opening the file: call refresh_pivots() before the save, "
            "or have Excel refresh it on opening with change_pivot_table(refresh_on_open=True)"
        )
        book["Data"].set("B2", 1)  # as the table holds it
        assert _saved(book, to=out, recalculate=recalculate) == []
        book["Data"].set("B2", 7)
        book.refresh_pivots()
        assert _saved(book, to=out, recalculate=recalculate) == []


def test_the_save_warns_of_it(tmp_path):
    with xlcraft.open(_made(tmp_path)) as book:
        book["Data"].set("B2", 100)
        with pytest.warns(EditNoticeWarning, match=r"'PT' .* call refresh_pivots\(\) before"):
            report = book.save(tmp_path / "out.xlsx")
        assert [n.code for n in report.notices] == ["pivot.stale"]


def test_a_cell_that_depends_on_one_set_counts(tmp_path):
    path = _made(tmp_path, formulas={"B3": "=H1*2"})
    with xlcraft.open(path) as book:
        book["Data"].set("H1", 10)
        assert _saved(book, to=tmp_path / "out.xlsx") == []
        book["Data"].set("H1", 11)
        assert _saved(book, to=tmp_path / "out.xlsx") == STALE
    with xlcraft.open(path) as book:
        book["Data"].enter("H1", "12")
        assert _saved(book, to=tmp_path / "out.xlsx") == STALE


@pytest.mark.parametrize("formula", ["=RAND()", "=NOW()", "=RANDBETWEEN(1,H1*1000)"])
def test_the_clock_does_not_count_unless_an_edit_reaches_it(tmp_path, formula):
    out = tmp_path / "out.xlsx"
    with xlcraft.open(_made(tmp_path, formulas={"B2": formula, "B3": "=RAND()*H1"})) as book:
        book["Data"].set("H9", 1)
        assert _saved(book, to=out) == []
        book.refresh_pivots()
        assert _saved(book, to=out) == []
        book["Data"].set("H1", 20)
        assert _saved(book, to=out) == STALE
        book.refresh_pivots()
        book["Data"].set("H9", 2)
        assert _saved(book, to=out) == []
        book["Data"].set("H1", 10)
        assert _saved(book, to=out) == STALE


def test_a_table_old_when_the_file_was_opened_is_not_reported(tmp_path):
    path = _made(tmp_path)
    with xlcraft.open(path) as book:
        book["Data"].set("B2", 100)
        assert _saved(book, to=path) == STALE
    with xlcraft.open(path) as book:
        book["Data"].set("H9", 1)
        assert _saved(book, to=tmp_path / "out.xlsx") == []
        book["Data"].set("C2", 1)  # a column of the source the table does not show
        assert _saved(book, to=tmp_path / "out.xlsx") == STALE


def test_rows_inserted_deleted_and_moved(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlcraft.open(_made(tmp_path)) as book:
        book["Data"].insert_rows(1)  # the source moves as it is
        book.rename_sheet("Data", "It's data")
        book.rename_sheet("P", "Q")
        assert _saved(book, to=out) == []
        book["It's data"].insert_rows(4)
        assert _saved(book, to=out) == [("pivot.stale", "Q", "PT")]
    with xlcraft.open(_made(tmp_path)) as book:
        book["Data"].delete_rows(3)
        assert _saved(book, to=out) == STALE


def test_a_header_renamed_and_a_formula_over_a_value(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlcraft.open(_made(tmp_path)) as book:
        book["Data"].set_formula("B2", "=3-2")  # the value the table holds
        assert _saved(book, to=out) == []
        book["Data"].set("A1", "Area")
        assert _saved(book, to=out) == STALE


def test_a_table_excel_refreshes_on_opening_is_left_to_it(tmp_path):
    with xlcraft.open(_made(tmp_path, on_open=True)) as book:
        book["Data"].set("B2", 100)
        assert _saved(book, to=tmp_path / "out.xlsx") == [("pivot.left_to_excel", "P", "PT")]
        (notice,) = [n for n in book.notices if n.code in CODES]
        assert notice.outcome == "left_to_excel"


def test_tables_built_changed_renamed_and_moved_in_the_session(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlcraft.new(platform="windows") as book:
        data = book["Sheet1"]
        data.set_values("A1", [["Region", "Amount"], ["East", 1], ["West", 2]])
        sheet = book.create_sheet("P")
        for name, cell in (("PT", "A3"), ("Two", "F3")):
            sheet.add_pivot_table(
                "Sheet1!A1:B3", cell, rows=["Region"], values=[("Amount", "sum")], name=name,
                share_cache=False,
            )  # fmt: skip
        assert _saved(book, to=out) == []
        data.set("B2", 9)
        sheet.change_pivot_table("PT", cell="Sheet1!H3", name="Moved")
        assert _saved(book, to=out) == [("pivot.stale", "Sheet1", "Moved"),
                                        ("pivot.stale", "P", "Two")]  # fmt: skip
        sheet.refresh_pivot("Two")
        assert _saved(book, to=out) == [("pivot.stale", "Sheet1", "Moved")]
        data.change_pivot_table("Moved", source="Sheet1!A1:B2")  # read anew
        assert _saved(book, to=out) == []
        data.delete_pivot_table("Moved")
        data.set("B3", 5)
        assert _saved(book, to=out) == [("pivot.stale", "P", "Two")]


def test_a_file_object_and_a_save_over_the_file(tmp_path):
    path = _made(tmp_path)
    with open(path, "rb") as file, xlcraft.open(file) as book:
        book["Data"].set("B2", 5)
        assert _saved(book, to=tmp_path / "out.xlsx") == STALE
    with xlcraft.open(path) as book:
        book["Data"].set("B2", 5)
        assert _saved(book, to=path) == STALE
        assert _saved(book, to=path) == STALE
        book["Data"].set("B2", 1)
        assert _saved(book, to=path) == []
