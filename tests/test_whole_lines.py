"""``Sheet.format`` on whole columns and rows against Excel's (capture ``whole_lines``).

Each case is made through xlcraft on a new workbook of the capture's platform, as the capture's
job made it in Excel (the same cells, the formats applied first, then the case's edit), and the
saved sheet's records compared with Excel's: its ``<col>`` elements, its rows and its cells, each
with its format resolved. Not compared: format indexes (Excel's workbook held every case), the
``spans`` of a row and its ``x14ac:dyDescent``, and on the Mac a font's ``family`` (CAPTURING.md,
known deviations).
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import pytest
from capture.whole_lines import CASES, SETUP_CELLS, YELLOW, sheets

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
PATHS = {
    "windows": CAPTURES / "windows" / "whole_lines.tsv",
    "mac": CAPTURES / "whole_lines_mac.tsv",
}


def _format_args(step: dict[str, Any]) -> dict[str, Any]:
    args: dict[str, Any] = {}
    if "number_format" in step:
        args["number_format"] = step["number_format"]
    font = step.get("font", {})
    if font:
        args["font"] = xlcraft.Font(
            bold=font.get("bold"), italic=font.get("italic"), size=font.get("size")
        )
    if "interior" in step:
        assert step["interior"]["color"] == YELLOW
        args["fill"] = "#FFFF00"
    if "borders" in step:
        args["border"] = xlcraft.Border(outline="thin")
    if "locked" in step:
        args["protection"] = xlcraft.Protection(locked=step["locked"])
    return args


def _excel(platform: str, case: str) -> list[str]:
    rows = []
    for line in PATHS[platform].read_text(encoding="utf-8").splitlines():
        name, _, rest = line.partition("\t")
        if name == case and not rest.startswith("status"):
            rows.append(rest)
    return rows


def _comparable(rows: list[str], platform: str) -> list[str]:
    out = [
        re.sub(r' spans="[^"]*"| x14ac:dyDescent="[^"]*"| (?:style|s)="\d+"', "", r) for r in rows
    ]
    if platform == "mac":  # a font Excel for Mac's object model adds has no family (deviation)
        out = [r.replace('<family val="2"/>', "") for r in out]
    return out


@pytest.mark.parametrize("platform", list(PATHS))
@pytest.mark.parametrize("case", list(CASES))
def test_whole_lines_are_excel_s(tmp_path, case, platform):
    spec = CASES[case]
    out = tmp_path / "out.xlsx"
    with xlcraft.new(platform=platform) as book:
        sheet = book["Sheet1"]
        for ref, text in SETUP_CELLS.items():
            sheet.enter(ref, text)
        if "widths" in spec:
            first, last = spec["widths"].split(":")
            sheet.set_column_width((first, last), 15)
        for step in [*spec.get("before", []), *spec.get("edit", [])]:
            sheet.format(step["range"], **_format_args(step))
        if "keys" in spec:  # Home > Clear > Clear Formats on the column
            sheet.clear(f"{spec['keys']}:{spec['keys']}", "formats")
        book.save(out, recalculate="off")
    ours = sheets(out)["Sheet1"]
    assert _comparable(ours, platform) == _comparable(_excel(platform, case), platform)


def test_clearing_formatted_rows_and_inner_borders_are_refused_before_any_change():
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.enter("C3", "y")
        sheet.format("3:3", font=xlcraft.Font(bold=True))
        for call in (
            lambda: sheet.clear("3:3", "formats"),
            lambda: sheet.clear("A:XFD", "all"),
            lambda: sheet.format("3:3", border=xlcraft.Border(outline="thin")),
            lambda: sheet.format("B:B", border=xlcraft.Border(left="thin")),
        ):
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                call()
            assert caught.value.code == "format.whole_lines"
        assert sheet.cell_format("C3").font.bold
        sheet.clear("D:D", "formats")  # no format of its own: cleared as cells are
