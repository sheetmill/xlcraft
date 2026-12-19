"""The date column's format in Show Details' table, against Excel's (capture
``pivot_drill_dates``, both platforms): each cell's, and the column's own data format."""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture import pivot_drill_dates as capture

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
RECORDED = {
    "windows": CAPTURES / "windows" / "pivot_drill_dates.tsv",
    "mac": CAPTURES / "pivot_drill_dates_mac.tsv",
}


@pytest.mark.parametrize("platform", list(RECORDED))
@pytest.mark.parametrize("book", range(len(capture.BOOKS)))
def test_each_column_takes_excel_s_format(tmp_path, book, platform):
    capture.base(tmp_path / "in.xlsx", book)
    with xlcraft.open(tmp_path / "in.xlsx", platform=platform, on_notice="ignore") as opened:
        pivot = opened["Pivot"]
        pivot.refresh_pivot("PT")
        for cell in capture._cells(book):
            pivot.show_details(cell)
        opened.save(tmp_path / "out.xlsx", recalculate="off")
    ours = capture.records((tmp_path / "out.xlsx").read_bytes(), book)
    lines = RECORDED[platform].read_text(encoding="utf-8").splitlines()
    assert ours == [line for line in lines if line.startswith(f"{book}\t")]


def test_the_columns_are_shown_as_designed():
    """Each pattern is what Excel's column holds: the rule is tested on the columns meant."""
    for path in RECORDED.values():
        rows = [x.split("\t") for x in path.read_text(encoding="utf-8").splitlines()[1:]]
        assert len(rows) == len(capture.PATTERNS)
        assert all(r[2] == r[3] and re.fullmatch(r"[.|_t]+", r[2]) for r in rows)


# The saves here report notices to the default warning; what they say is not what is tested.
pytestmark = pytest.mark.filterwarnings("ignore::xlcraft.EditNoticeWarning")
