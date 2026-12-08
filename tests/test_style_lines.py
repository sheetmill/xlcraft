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
THICK = {"col_heading", "row_heading"}  # a thick bottom border: refused (format.whole_lines)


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
@pytest.mark.parametrize("case", [c for c in CASES if c not in THICK])
def test_styled_lines_are_excel_s(tmp_path, case, platform):
    _made(platform, case, tmp_path / "out.xlsx")
    ours = sheets(tmp_path / "out.xlsx")["Sheet1"]
    assert _comparable(ours, platform) == _comparable(_excel(platform, case), platform)


@pytest.mark.parametrize("case", sorted(THICK))
def test_a_thick_bordered_style_on_whole_lines_is_refused_before_any_change(tmp_path, case):
    with pytest.raises(xlcraft.UnsupportedError) as caught:
        _made("windows", case, tmp_path / "out.xlsx")
    assert caught.value.code == "format.whole_lines"
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.enter("B2", "x")
        with pytest.raises(xlcraft.UnsupportedError):
            sheet.apply_style(CASES[case]["style"][0], "Heading 1")
        with pytest.raises(xlcraft.UnsupportedError):
            sheet.apply_style("A:XFD", "Good")
        book.save(tmp_path / "after.xlsx")
    with xlcraft.new() as fresh:
        fresh["Sheet1"].enter("B2", "x")
        fresh.save(tmp_path / "fresh.xlsx")
    assert sheets(tmp_path / "after.xlsx") == sheets(tmp_path / "fresh.xlsx")
