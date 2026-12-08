"""Protected sheets: what xlcraft refuses, against what Excel refused (captures ``protected_edits``
on both platforms, the Mac's with the Protect Sheet dialog's options) and ``ui_only``.

Each captured edit is made through xlcraft on a sheet set up as the capture's (A1:A5 locked texts,
B1:B6 unlocked, markers) and protected as it was, and must be refused (``RefusedError`` with a
``protection.`` code) exactly where Excel refused it. The Mac's ``unverified`` cases are skipped.
"""

from __future__ import annotations

from pathlib import Path

import pytest

import xlcraft
from xlcraft import cf, dv

CAPTURES = Path(__file__).parent / "captures"
URL = "https://example.com/"

EDITS = {
    "value_locked": lambda s: s.set("A1", "new"),
    "value_unlocked": lambda s: s.set("B1", "new"),
    "bold_locked": lambda s: s.format("A2", font=xlcraft.Font(bold=True)),
    "bold_unlocked": lambda s: s.format("B2", font=xlcraft.Font(bold=True)),
    "clear_locked": lambda s: s.clear("A3"),
    "clear_unlocked": lambda s: s.clear("B3"),
    "copy_to_unlocked": lambda s: s.copy_range("A4", "B4"),
    "copy_to_locked": lambda s: s.copy_range("B5", "A5"),
    "insert_row": lambda s: s.insert_rows(8),
    "delete_row": lambda s: s.delete_rows(9),
    "insert_column": lambda s: s.insert_columns("E"),
    "delete_column": lambda s: s.delete_columns("F"),
    "insert_cells": lambda s: s.insert_cells("D8", shift="down"),
    "column_width": lambda s: s.set_column_width("C", 20),
    "row_height": lambda s: s.set_row_height(7, 30),
    "hide_row": lambda s: s.hide_rows(10),
    "merge": lambda s: s.merge_cells("C1:C2"),
    "link_unlocked": lambda s: s.set_hyperlink("B6", URL),
    "note_unlocked": lambda s: s.set_note("B6", "a note"),
    "comment_unlocked": lambda s: s.add_comment("B6", "a comment", author="A"),
    "table": lambda s: s.add_table("A1:B5"),
    "conditional_format": lambda s: s.add_conditional_format("B1:B5", cf.Blanks(fill="#FFFF00")),
    "validation": lambda s: s.add_data_validation("B1:B5", dv.WholeNumber("greater_than", 0)),
    "tab_color": lambda s: s.set_tab_color("#FF0000"),
    "allow_format_cells": lambda s: s.format("A2", font=xlcraft.Font(bold=True)),
    "allow_format_columns": lambda s: s.set_column_width("C", 20),
    "allow_format_rows": lambda s: s.set_row_height(7, 30),
    "allow_hide_rows": lambda s: s.hide_rows(10),
    "allow_insert_rows": lambda s: s.insert_rows(8),
    "allow_insert_columns": lambda s: s.insert_columns("E"),
    "allow_delete_rows_locked": lambda s: s.delete_rows(9),
    "allow_delete_columns": lambda s: s.delete_columns("F"),
    "allow_links_unlocked": lambda s: s.set_hyperlink("B6", URL),
}
ALLOW = {
    "allow formatting cells": "format_cells", "allow formatting columns": "format_columns",
    "allow formatting rows": "format_rows", "allow inserting rows": "insert_rows",
    "allow inserting columns": "insert_columns", "allow deleting rows": "delete_rows",
    "allow deleting columns": "delete_columns", "allow inserting hyperlinks": "insert_hyperlinks",
}  # fmt: skip


def _outcomes() -> list[tuple[str, str, str, bool]]:
    """(platform, edit, allow option or "", refused) for every captured case."""
    found = []
    for line in (CAPTURES / "windows" / "protected_edits.tsv").read_text().splitlines()[2:]:
        edit, outcome, _, _ = [*line.split("\t"), "", "", ""][:4]
        if edit in EDITS:
            found.append(("windows", edit, "", outcome in ("refused", "error")))
    for line in (CAPTURES / "protected_edits_mac.tsv").read_text().splitlines()[2:]:
        edit, allow, outcome, _ = line.split("\t")
        if edit in EDITS and outcome != "unverified":
            found.append(("mac", edit, "" if allow == "-" else allow, outcome == "refused"))
    return found


def _sheet(book: xlcraft.Workbook, allow: str) -> xlcraft.Sheet:
    sheet = book["Sheet1"]
    for row in range(1, 6):
        sheet.set(f"A{row}", f"locked {row}")
        sheet.set(f"B{row}", f"unlocked {row}")
    for ref, text in (("C8", "r8"), ("C10", "r10"), ("E1", "colE"), ("G1", "colG"), ("D8", "d8")):
        sheet.set(ref, text)
    sheet.format("B1:B6", protection=xlcraft.Protection(locked=False))
    sheet.protect(**({ALLOW[allow]: True} if allow else {}))
    return sheet


@pytest.mark.parametrize(("platform", "edit", "allow", "refused"), _outcomes())
def test_protected_sheet_refuses_what_excel_refuses(platform, edit, allow, refused):
    with xlcraft.new(platform=platform) as book:
        sheet = _sheet(book, allow)
        if refused:
            with pytest.raises(xlcraft.RefusedError) as caught:
                EDITS[edit](sheet)
            assert caught.value.code.startswith("protection.")
        else:
            EDITS[edit](sheet)


def test_renaming_a_protected_sheet_is_allowed():  # captured: rename made
    with xlcraft.new() as book:
        book["Sheet1"].protect()
        book.rename_sheet("Sheet1", "Renamed")


def test_user_interface_only_lasts_until_the_workbook_is_opened_again(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.protect("pw")
        with pytest.raises(xlcraft.RefusedError) as caught:
            sheet.protect(user_interface_only=True)  # Excel asks for the password
        assert caught.value.code == "protection.password"
        with pytest.raises(xlcraft.RefusedError):
            sheet.protect("xx", user_interface_only=True)
        sheet.protect("pw", user_interface_only=True)
        sheet.set("A1", 1)
        sheet.insert_rows(3)
        sheet.format("A1", font=xlcraft.Font(bold=True))
        book.save(out, recalculate="off")
    with xlcraft.open(out) as book:
        sheet = book["Sheet1"]
        assert sheet.protected
        with pytest.raises(xlcraft.RefusedError) as caught:
            sheet.set("A1", 2)
        assert caught.value.code == "protection.locked"
        with pytest.raises(xlcraft.RefusedError):
            sheet.unprotect()
        sheet.unprotect("pw")
        sheet.set("A1", 2)


def test_workbook_protection_round_trip(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlcraft.new() as book:
        book.protect("pw")
        assert book.protected
        with pytest.raises(xlcraft.RefusedError):
            book.unprotect("no")
        book.save(out, recalculate="off")
    with xlcraft.open(out) as book:
        assert book.protected
        book.unprotect("pw")
        assert not book.protected
