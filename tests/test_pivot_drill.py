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


def _recorded(platform: str, case: str) -> list[str]:
    path = CAPTURES / (
        "windows/pivot_drill.tsv" if platform == "windows" else "pivot_drill_mac.tsv"
    )
    return [
        line.split("\t", 1)[1]
        for line in path.read_text(encoding="utf-8").splitlines()
        if line.startswith(f"{case}\t") and not line.startswith(f"{case}\tstep\t")
    ]


def _recorded_plain(platform: str, case: str) -> list[str]:
    return _plain(_recorded(platform, case))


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


# cases whose source's header is renamed before the refresh: their widths shaped the rule
RENAMED = {"o_num_short", "o_num_long", "c_num_long", "h_units_long"}


def _drilled(tmp_path: Path, case: str, platform: str) -> list[str]:
    path = tmp_path / "base.xlsx"
    base(path, case)
    with xlio.open(path) as read:
        before = [s.name for s in read]
    _, _, cells, refresh = CASES[case]
    with xlcraft.open(path, platform=platform, author="user", on_notice="ignore") as book:
        if case in RENAMED:  # a header renamed: the refresh is refused until xlio rebuilds fields
            with pytest.raises(xlcraft.UnsupportedError) as refused:
                book["Pivot"].refresh_pivot("PT")
            assert refused.value.code == "pivot.source"
            return []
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
    return _plain(records((tmp_path / "out.xlsx").read_bytes(), before))


def _split(lines: list[str]) -> tuple[list[str], list[str]]:
    """The lines other than the columns', and the columns'."""
    return [x for x in lines if "\tcol\t" not in x], [x for x in lines if "\tcol\t" in x]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(CASES))
def test_show_details_as_excel_s(tmp_path, case, platform):
    if case in RENAMED:
        assert _drilled(tmp_path, case, platform) == []
        return
    assert (
        _split(_drilled(tmp_path, case, platform))[0] == _split(_recorded_plain(platform, case))[0]
    )


# Widths xlcraft does not give yet (CAPTURING.md, "Known deviations"): on Windows, a column a
# header widens comes out a pixel wider than Excel's (xlformat's filter-button width); a column
# fitted after an overflow narrower than Excel's floor (Windows 9.29, Mac 11), not understood yet
_HEADER_PIXEL = {"value", "row_total", "column_total", "grand_total", "empty", "twice", "formats",
                 "stale", "table_style", "named", "month", "page", "calculated", "order",
                 "cache_formats", "d_short", "d_num_long", "b_num_long", "b_long"}  # fmt: skip
_FLOOR = {"quarter", "d_one_long", "o_num_values", "b_long_row"}
WIDTHS_APART = {
    "windows": _HEADER_PIXEL | _FLOOR,
    "mac": {"b_long_row"},
}


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(CASES))
def test_show_details_widths_as_excel_s(tmp_path, case, platform, request):
    if case in RENAMED:
        return
    if case in WIDTHS_APART[platform]:
        request.applymarker(pytest.mark.xfail(strict=True, reason="a known width deviation"))
    assert (
        _split(_drilled(tmp_path, case, platform))[1] == _split(_recorded_plain(platform, case))[1]
    )


@pytest.mark.parametrize("cell", ["A5", "B4", "A3", "H20"])
def test_a_cell_that_is_no_value_or_total_is_refused(tmp_path, cell):
    """A row label, a column label, the table's corner, a cell outside it: ``ValueError``."""
    path = tmp_path / "base.xlsx"
    base(path, "value")
    with xlcraft.open(path) as book:
        with pytest.raises(ValueError, match="not"):
            book["Pivot"].show_details(cell)
        assert [s.name for s in book.sheets] == ["Data", "Next", "Pivot"]
