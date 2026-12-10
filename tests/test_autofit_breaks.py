"""AutoFit of columns over line breaks, tabs and wrapped numbers (xlformat's captures
``line_breaks``, ``wrap_fit`` and ``wrap_numbers``, both platforms; the workbook in Calibri 11)."""

from __future__ import annotations

import re
import zipfile

import pytest

import xlcraft
from tests.workbooks import write

# AutoFit's width in points of cells that do not wrap: (Windows, Mac)
ONE_LINE = {
    "first\nsecond": (63.0, 59.0),
    "first\n\nsecond": (69.75, 61.0),
    "first\n\n\n\n\nsecond": (87.75, 69.0),
    "0\t0": (21.75, 21.0),
    "0\t\t\t\t\t0": (45.75, 31.0),
}
# of wrapped cells in a column 4 wide, which a number never breaks in
NUMBERS = {
    (33.33333333, "General"): (60.75, 70.0),
    (33.33333333, "#,##0.00"): (29.25, 34.0),
    (33.33333333, '0.0" kg net weight"'): (90.75, 90.0),
    (1234567.891, '0.0" kg net weight"'): (117.75, 121.0),
}
# of "tab\tbetween\ttwo words" in Arial 10, wrapped in a column that wide
TABS = {16.0: (85.5, 80.0), 22.0: (115.5, 110.0), 40.0: (115.5, 110.0)}


def _width(path, platform):
    """The first column's width in points: a digit of Calibri 11 is 7 pixels, or 6 points."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    width = float(re.search(r'<col min="1" max="1" width="([^"]+)"', xml)[1])
    return round(width * 7) * 0.75 if platform == "windows" else round(width * 6)


def _fitted(tmp_path, platform, value, *, wrap, code=None, width=None, font=None):
    with xlcraft.open(write(tmp_path / "in.xlsx", ""), platform=platform) as book:
        sheet = book["Data"]
        sheet.format("A1", number_format=code or "General")
        sheet.set("A1", value)
        sheet.format("A1", font=font, alignment=xlcraft.Alignment(wrap_text=wrap))
        if width is not None:
            sheet.set_column_width("A", width)
        sheet.autofit_columns("A:A")
        book.save(tmp_path / "out.xlsx")
    return _width(tmp_path / "out.xlsx", platform)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("text", ONE_LINE)
def test_a_cell_that_does_not_wrap_is_one_line(tmp_path, platform, text):
    assert _fitted(tmp_path, platform, text, wrap=False) == ONE_LINE[text][platform == "mac"]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("value", "code"), NUMBERS)
def test_a_wrapped_number_does_not_break(tmp_path, platform, value, code):
    ours = _fitted(tmp_path, platform, value, wrap=True, code=code, width=4)
    assert ours == NUMBERS[value, code][platform == "mac"]


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_a_wrapped_text_takes_its_widest_line(tmp_path, platform):
    both = _fitted(tmp_path, platform, "first\nsecond", wrap=True, width=40)
    assert both == _fitted(tmp_path, platform, "second", wrap=False)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("width", TABS)
def test_tabs_count_in_a_wrapped_line(tmp_path, platform, width):
    arial = xlcraft.Font(name="Arial", size=10)
    ours = _fitted(
        tmp_path, platform, "tab\tbetween\ttwo words", wrap=True, width=width, font=arial
    )
    assert ours == TABS[width][platform == "mac"]
