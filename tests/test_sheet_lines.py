"""The whole sheet formatted or cleared over formatted lines against Excel's (``sheet_lines``).

Each case is made through xlcraft on a new workbook of the capture's platform, as the capture
made it in Excel (the same cells, a row and a column formatted first, then the whole sheet
formatted or cleared), and the saved sheet's records compared with Excel's, as
``test_whole_lines`` compares them.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from capture.sheet_lines import CASES, GREEN
from capture.whole_lines import SETUP_CELLS, sheets

import xlcraft
from tests.test_whole_lines import _comparable, _format_args

CAPTURES = Path(__file__).parent / "captures"
PATHS = {
    "windows": CAPTURES / "windows" / "sheet_lines.tsv",
    "mac": CAPTURES / "sheet_lines_mac.tsv",
}


def _excel(platform: str, case: str) -> list[str]:
    rows = []
    for line in PATHS[platform].read_text(encoding="utf-8").splitlines():
        name, _, rest = line.partition("\t")
        if name == case and not rest.startswith("status"):
            rows.append(rest)
    return rows


@pytest.mark.parametrize("platform", list(PATHS))
@pytest.mark.parametrize("case", list(CASES))
def test_the_whole_sheet_over_formatted_lines_is_excel_s(tmp_path, case, platform):
    spec = CASES[case]
    out = tmp_path / "out.xlsx"
    with xlcraft.new(platform=platform) as book:
        sheet = book["Sheet1"]
        for ref, text in SETUP_CELLS.items():
            sheet.enter(ref, text)
        for step in spec["before"]:
            sheet.format(step["range"], **_format_args(step))
        if "format" in spec:
            step = spec["format"]
            if "interior" in step:
                assert step["interior"]["color"] == GREEN
                sheet.format("A:XFD", fill="#92D050")
            else:
                sheet.format("A:XFD", **_format_args(step))
        else:
            sheet.clear("A:XFD", spec["clear"])
        book.save(out, recalculate="off")
    ours = sheets(out)["Sheet1"]
    assert _comparable(ours, platform) == _comparable(_excel(platform, case), platform)
