"""``Sheet.apply_style`` on whole columns and rows against Excel's (capture ``style_lines``).

Each case is made through xlcraft on a new workbook of the capture's platform, as the capture's
job made it in Excel (the same cells, the formats applied first, then the style), and the saved
sheet's records compared with Excel's, as ``test_whole_lines`` compares them.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from capture import border_lines, style_lines
from capture.whole_lines import SETUP_CELLS, sheets

import xlcraft
from tests.test_whole_lines import _comparable, _format_args

CAPTURES = Path(__file__).parent / "captures"
PLATFORMS = ("windows", "mac")
CASES = {**style_lines.CASES, **border_lines.CASES}
SUITE = {**dict.fromkeys(style_lines.CASES, "style_lines"),
         **dict.fromkeys(border_lines.CASES, "border_lines")}  # fmt: skip


def _excel(platform: str, case: str) -> list[str]:
    suite = SUITE[case]
    path = CAPTURES / "windows" / f"{suite}.tsv" if platform == "windows" else (
        CAPTURES / f"{suite}_mac.tsv")  # fmt: skip
    rows = []
    for line in path.read_text(encoding="utf-8").splitlines():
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


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("case", list(CASES))
def test_styled_lines_are_excel_s(tmp_path, case, platform):
    _made(platform, case, tmp_path / "out.xlsx")
    ours = sheets(tmp_path / "out.xlsx")["Sheet1"]
    assert _comparable(ours, platform) == _comparable(_excel(platform, case), platform)


def test_uncaptured_borders_on_whole_lines_are_refused_before_any_change(tmp_path):
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.enter("B2", "x")
        for lines, name in (("A:XFD", "Good"),):
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                sheet.apply_style(lines, name)
            assert caught.value.code == "format.whole_lines"
        book.save(tmp_path / "after.xlsx")
    with xlcraft.new() as fresh:
        fresh["Sheet1"].enter("B2", "x")
        fresh.save(tmp_path / "fresh.xlsx")
    assert sheets(tmp_path / "after.xlsx") == sheets(tmp_path / "fresh.xlsx")


def test_a_medium_or_thick_top_border_on_whole_lines_is_refused(tmp_path):
    """No built-in style has one: a workbook's own style, not captured on whole lines."""
    from openpyxl import Workbook
    from openpyxl.styles import Border, NamedStyle, Side

    path = tmp_path / "base.xlsx"
    wb = Workbook()
    for name, kind in (("Top medium", "medium"), ("Top thick", "thick")):
        wb.add_named_style(NamedStyle(name=name, border=Border(top=Side(style=kind))))
    wb.active["B2"] = "x"
    wb.save(path)
    with xlcraft.open(path) as book:
        for lines in ("B:B", "3:3"):
            for name in ("Top medium", "Top thick"):
                with pytest.raises(xlcraft.UnsupportedError) as caught:
                    book["Sheet"].apply_style(lines, name)
                assert caught.value.code == "format.whole_lines"
