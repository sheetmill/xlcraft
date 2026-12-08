"""``Sheet.apply_style`` on whole columns and rows against Excel's (capture ``style_lines``).

Each case is made through xlcraft on a new workbook of the capture's platform, as the capture's
job made it in Excel (the same cells, the formats applied first, then the style), and the saved
sheet's records compared with Excel's, as ``test_whole_lines`` compares them.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from capture.style_lines import CASES
from capture.whole_lines import SETUP_CELLS, sheets

import xlcraft
from tests.test_whole_lines import _comparable, _format_args

CAPTURES = Path(__file__).parent / "captures"
PATHS = {
    "windows": CAPTURES / "windows" / "style_lines.tsv",
    "mac": CAPTURES / "style_lines_mac.tsv",
}


def _excel(platform: str, case: str) -> list[str]:
    rows = []
    for line in PATHS[platform].read_text(encoding="utf-8").splitlines():
        name, _, rest = line.partition("\t")
        if name == case and not rest.startswith("status"):
            rows.append(rest)
    return rows


def _made(platform: str, case: str, out: Path) -> None:
    spec = CASES[case]
    with xlcraft.new(platform=platform) as book:
        sheet = book["Sheet1"]
        for ref, text in SETUP_CELLS.items():
            sheet.enter(ref, text)
        for step in spec.get("before", []):
            sheet.format(step["range"], **_format_args(step))
        lines, name = spec["style"]
        sheet.apply_style(lines, name)
        book.save(out, recalculate="off")


@pytest.mark.parametrize("platform", list(PATHS))
@pytest.mark.parametrize("case", list(CASES))
def test_styled_lines_are_excel_s(tmp_path, case, platform):
    _made(platform, case, tmp_path / "out.xlsx")
    ours = sheets(tmp_path / "out.xlsx")["Sheet1"]
    assert _comparable(ours, platform) == _comparable(_excel(platform, case), platform)


def test_uncaptured_borders_on_whole_lines_are_refused_before_any_change(tmp_path):
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.enter("B2", "x")
        for lines, name in (("B:B", "Heading 3"), ("3:3", "Total"), ("A:XFD", "Good")):
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                sheet.apply_style(lines, name)
            assert caught.value.code == "format.whole_lines"
        book.save(tmp_path / "after.xlsx")
    with xlcraft.new() as fresh:
        fresh["Sheet1"].enter("B2", "x")
        fresh.save(tmp_path / "fresh.xlsx")
    assert sheets(tmp_path / "after.xlsx") == sheets(tmp_path / "fresh.xlsx")
