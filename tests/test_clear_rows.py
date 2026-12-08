"""``Sheet.clear`` on whole rows against Excel's Clear Formats and Clear All (capture
``clear_rows``, both platforms), compared as ``test_whole_lines`` compares records."""

from __future__ import annotations

from pathlib import Path

import pytest
from capture.clear_rows import CASES
from capture.whole_lines import SETUP_CELLS, sheets

import xlcraft
from tests.test_whole_lines import _comparable, _format_args

CAPTURES = Path(__file__).parent / "captures"
PATHS = {"windows": CAPTURES / "windows" / "clear_rows.tsv", "mac": CAPTURES / "clear_rows_mac.tsv"}


def _excel(platform: str, case: str) -> list[str]:
    rows = []
    for line in PATHS[platform].read_text(encoding="utf-8").splitlines():
        name, _, rest = line.partition("\t")
        if name == case and not rest.startswith("status"):
            rows.append(rest)
    return rows


@pytest.mark.parametrize("platform", list(PATHS))
@pytest.mark.parametrize("case", list(CASES))
def test_cleared_rows_are_excel_s(tmp_path, case, platform):
    spec = CASES[case]
    out = tmp_path / "out.xlsx"
    with xlcraft.new(platform=platform) as book:
        sheet = book["Sheet1"]
        for ref, text in SETUP_CELLS.items():
            sheet.enter(ref, text)
        for step in spec.get("before", []):
            sheet.format(step["range"], **_format_args(step))
        if "height" in spec:
            rows, points = spec["height"]
            sheet.set_row_height(rows, points)
        rows, what = spec["clear"]
        sheet.clear(rows, what)
        book.save(out, recalculate="off")
    ours = sheets(out)["Sheet1"]
    assert _comparable(ours, platform) == _comparable(_excel(platform, case), platform)
