"""A hidden row or column given a size is shown again, as Excel shows it (capture
``hide_then_size``: the object model and the keys on Windows, AppleScript on the Mac).
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture.outline import outline

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
PATHS = {
    "windows": CAPTURES / "windows" / "hide_then_size.tsv",
    "mac": CAPTURES / "hide_then_size_mac.tsv",
}
CASES = {
    "om_row": lambda s: (s.hide_rows(5), s.set_row_height(5, 30)),
    "om_col": lambda s: (s.hide_columns("C"), s.set_column_width("C", 20)),
    "keys_row": lambda s: (s.hide_rows(5), s.set_row_height((4, 6), 30)),
    "keys_col": lambda s: (s.hide_columns("C"), s.set_column_width(("B", "D"), 20)),
}


def _sized(lines: list[str]) -> list[str]:
    """The ``<col>`` elements and the rows with attributes of their own."""
    out = []
    for line in lines:
        line = re.sub(r' spans="[^"]*"| x14ac:dyDescent="[^"]*"', "", line)
        if line.startswith("col\t") or (line.startswith("row\t") and " ht=" in line):
            out.append(line)
    return out


@pytest.mark.parametrize("platform", list(PATHS))
@pytest.mark.parametrize("case", list(CASES))
def test_a_hidden_line_given_a_size_is_shown(tmp_path, case, platform):
    rows = [ln.split("\t", 1) for ln in PATHS[platform].read_text(encoding="utf-8").splitlines()]
    excel = [r[1] for r in rows if r[0] == case and not r[1].startswith("status")]
    if not excel:
        pytest.skip(f"not captured on {platform}: {case}")
    out = tmp_path / "out.xlsx"
    with xlcraft.new(platform=platform) as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [[f"{c}{r}" for c in "ABCDE"] for r in range(1, 9)])
        CASES[case](sheet)
        book.save(out, recalculate="off")
    assert _sized(outline(out)["Sheet1"]) == _sized(excel)
