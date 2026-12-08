"""A refreshed pivot table's columns fitted as Excel fits them (xlio's capture ``pivot_widths``).

``pivot_refresh``'s ``basic`` workbook, refreshed through xlcraft as the capture refreshed it
(with a long text above the table, or from a narrower source), its sheet ``Pivot``'s columns and
the table's place compared with Excel's: every column the table covers fitted to its own cells;
a column it leaves keeps its width as stored.
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path

import pytest
from capture.pivot_import import WIDTHS_LONG, WIDTHS_NARROW, widths_records

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "xlio"
BASE = CAPTURES / "files" / "pivot_refresh" / "basic.before.xlsx"
CASES = ("refresh_above", "refresh_narrower")


def _excel(platform: str, case: str) -> list[list[str]]:
    path = CAPTURES / ("windows" if platform == "windows" else "") / "pivot_widths.tsv"
    return [
        line.split("\t")[1:]
        for line in path.read_text(encoding="utf-8").splitlines()
        if line.startswith(case + "\t")
    ]


@pytest.mark.parametrize("every", [False, True])
@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", CASES)
def test_a_refreshed_pivot_s_columns_are_fitted(tmp_path, case, platform, every):
    """Refreshed by ``refresh_pivot`` or, ``every``, by ``Workbook.refresh_pivots``."""
    path = tmp_path / "base.xlsx"
    shutil.copyfile(BASE, path)
    with xlcraft.open(path, platform=platform) as book:
        if case == "refresh_above":
            book["Pivot"].set("A1", WIDTHS_LONG)
        else:
            book["Next"].set_values("A1", WIDTHS_NARROW)
        book["Next"].copy_range("A1:D9", "Data!A1")
        if every:
            book.refresh_pivots()
        else:
            book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx")
    ours = widths_records((tmp_path / "out.xlsx").read_bytes())
    excel = _excel(platform, case)
    assert ours[0] == excel[0]  # the table's place
    covered = re.search(r'ref="A3:([A-Z])', excel[0][2])
    assert covered is not None
    last = ord(covered[1]) - 64
    ours_cols = {int(c[1]): c[2] for c in ours[1:]}
    for _, index, xml in excel[1:]:
        if int(index) <= last:
            assert ours_cols[int(index)] == xml, index
    before = {int(c[1]): c[2] for c in widths_records(BASE.read_bytes())[1:]}
    for index, xml in ours_cols.items():
        if index > last:
            assert xml == before[index], index  # a column the table leaves keeps its width
