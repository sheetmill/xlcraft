"""Show Details through xlcraft against Excel's (capture ``pivot_drill``, both platforms).

Each case's workbook (``capture/pivot_drill.py``'s ``base``) is opened, refreshed first where the
capture refreshes it, and each of its cells drilled through :meth:`xlcraft.Sheet.show_details`;
the saved copy's sheets, the active one, each new sheet (cells and their number formats,
columns, sheet view, its table part) and the names are compared with Excel's recording, the
revision ids left out.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest
import xlio
from capture.pivot_drill import CASES, base, records

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
# Windows fitted every column of quarter's table (bestFit), Num's to 9.29 where its header and
# values fit the default width; not understood yet (CAPTURING.md, "Known deviations")
WIDTHS_APART = {"quarter"}


def _recorded(platform: str, case: str) -> list[str]:
    path = CAPTURES / (
        "windows/pivot_drill.tsv" if platform == "windows" else "pivot_drill_mac.tsv"
    )
    return [
        line.split("\t", 1)[1]
        for line in path.read_text(encoding="utf-8").splitlines()
        if line.startswith(f"{case}\t") and not line.startswith(f"{case}\tstep\t")
    ]


def _plain(lines: list[str]) -> list[str]:
    """Without revision ids, and without what xlio does not write yet (CAPTURING.md, "Known
    deviations"): the new sheet's selection (the table's range), a table's ``insertRow`` over
    its one empty row, a date column's data format (``dataDxfId``)."""
    out = []
    for line in lines:
        line = re.sub(r'\s?xr3?:uid="\{[^}]*\}"', "", line)
        line = re.sub(r'\s(?:insertRow|dataDxfId)="[^"]*"', "", line)
        if "\tsheetView\t" in line:
            line = line.replace("/>", ">")
        out.append(line)
    return out


def _widths(lines: list[str]) -> dict[str, float]:
    found = {}
    for line in lines:
        m = re.search(r'\tcol\t<col min="(\d+)"[^>]*\swidth="([^"]*)"', line)
        if m:
            found[line.split("\t")[1] + m[1]] = float(m[2])
    return found


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(CASES))
def test_show_details_as_excel_s(tmp_path, case, platform):
    path = tmp_path / "base.xlsx"
    base(path, case)
    with xlio.open(path) as read:
        before = [s.name for s in read]
    _, _, cells, refresh = CASES[case]
    with xlcraft.open(path, platform=platform, author="user", on_notice="ignore") as book:
        if refresh:
            book["Pivot"].refresh_pivot("PT")
        for cell in cells:
            if case == "disabled":
                with pytest.raises(xlcraft.RefusedError) as caught:
                    book["Pivot"].show_details(cell)
                assert caught.value.code == "pivot.drill_disabled"
                continue
            book["Pivot"].show_details(cell)
        book.save(tmp_path / "out.xlsx", recalculate="off")
    ours = _plain(records((tmp_path / "out.xlsx").read_bytes(), before))
    theirs = _plain(_recorded(platform, case))
    if platform == "windows":
        # each widened column within a pixel (0.15 of a width unit, stored in 1/256ths) of
        # Excel's (xlformat measures a header's filter
        # button a pixel wider on Windows; the Mac's widths are Excel's exactly)
        mine, excel = _widths(ours), _widths(theirs)
        if case not in WIDTHS_APART:
            assert mine.keys() == excel.keys()
            assert all(abs(mine[k] - excel[k]) <= 0.15 for k in mine)
        ours, theirs = ([x for x in r if "\tcol\t" not in x] for r in (ours, theirs))
    assert ours == theirs


@pytest.mark.parametrize("cell", ["A5", "B4", "A3", "H20"])
def test_a_cell_that_is_no_value_or_total_is_refused(tmp_path, cell):
    """A row label, a column label, the table's corner, a cell outside it: ``ValueError``."""
    path = tmp_path / "base.xlsx"
    base(path, "value")
    with xlcraft.open(path) as book:
        with pytest.raises(ValueError, match="not"):
            book["Pivot"].show_details(cell)
        assert [s.name for s in book.sheets] == ["Data", "Next", "Pivot"]
