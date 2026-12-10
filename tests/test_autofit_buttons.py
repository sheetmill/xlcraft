"""``autofit_columns`` over filter buttons, as Excel fits the columns (xlformat's captures
``table_buttons`` and ``wrap_buttons``, both platforms)."""

from __future__ import annotations

import datetime as dt

import pytest
import xlformat
import xlio

import xlcraft
from xlcraft import Alignment

HEADERS = ["Item", "Amount", "Description of it"]
ROOM = {"windows": 12.0, "mac": 15.0}  # a button: 16 pixels on Windows, 15 points on the Mac


def _widths(path, sheet="Sheet1"):
    with xlio.open(path) as book:
        return {
            c: found.width for found in book.sheet(sheet).columns
            for c in range(found.min, found.max + 1)
        }  # fmt: skip


def _expected(book, text, *, bold=False, button=True, wrap_at=None):
    layout = book["Sheet1"]._layout()
    normal = layout.normal
    font = xlformat.Font(normal.name, normal.size, bold=bold)
    points = xlformat.autofit_width(
        text, font, normal_font=normal, platform=book.platform, wrap_at=wrap_at
    )
    return layout.file_width_from_points(points + (ROOM[book.platform] if button else 0))


@pytest.mark.parametrize("platform", list(ROOM))
@pytest.mark.parametrize("kind", ["filter", "table", "plain", "unstyled"])
def test_a_header_makes_room_for_its_button(tmp_path, platform, kind):
    with xlcraft.new(platform=platform) as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [HEADERS, ["x", 1, "y"], ["z", 2, "w"]])
        if kind == "filter":
            sheet.add_autofilter("A1:C3")
        elif kind in ("table", "unstyled"):
            sheet.add_table("A1:C3", style="TableStyleMedium2" if kind == "table" else "")
        sheet.autofit_columns()
        wanted = {
            c: _expected(book, text, bold=kind == "table", button=kind != "plain")
            for c, text in enumerate(HEADERS, start=1)
        }
        book.save(tmp_path / "out.xlsx")
    assert _widths(tmp_path / "out.xlsx") == wanted


def test_wider_data_hidden_buttons_and_numbers_take_no_room(tmp_path):
    long = "a value much wider than its header"
    with xlcraft.new(platform="windows") as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [["Item", 1234, dt.datetime(2024, 5, 1)], [long, 1, 2]])
        sheet.add_autofilter("A1:C2")
        sheet.autofit_columns()
        wanted = _expected(book, long, button=False)
        number = _expected(book, "1234", button=False)
        book.save(tmp_path / "out.xlsx")
    found = _widths(tmp_path / "out.xlsx")
    assert found[1] == wanted
    assert found[2] == number


def test_a_wrapped_header_fits_its_widest_line_and_its_button(tmp_path):
    with xlcraft.new(platform="windows") as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [["a header of words"], ["x"]])
        sheet.format("A1", alignment=Alignment(wrap_text=True))
        sheet.add_autofilter("A1:A2")
        at = sheet._layout().column_dialog_width(1)
        wanted = _expected(book, "a header of words", wrap_at=at)
        sheet.autofit_columns()
        book.save(tmp_path / "out.xlsx")
    assert _widths(tmp_path / "out.xlsx")[1] == wanted
