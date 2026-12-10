"""Show Details through xlcraft against Excel's (capture ``pivot_drill``, both platforms).

Each case's workbook (``capture/pivot_drill.py``'s ``base``) is opened, refreshed first where the
capture refreshes it, and each of its cells drilled through :meth:`xlcraft.Sheet.show_details`;
the saved copy's sheets, the active one, each new sheet (cells and their number formats,
columns, sheet view, its table part) and the names are compared with Excel's recording, the
revision ids left out, and the number a table column gives its format by: Excel numbers the
formats of several new tables in another order (the formats themselves are compared).
"""

from __future__ import annotations

import datetime as dt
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
    """Without revision ids and the numbers of differential formats."""
    out = []
    for line in lines:
        line = re.sub(r'\s?xr3?:uid="\{[^}]*\}"', "", line)
        line = re.sub(r'(\sdataDxfId=)"\d+"', r"\1", line)
        out.append(line)
    return out


# cases whose source renames a header of a grouped table before the refresh (refused until
# xlcraft rebuilds a grouped cache's fields): their widths shaped the rule
RENAMED = {"o_num_short", "o_num_long", "c_num_long"}
# a filter on dates several fields group: xlrecalc computes no refresh of it
FILTERED_PERIODS = {"f_periods", "f_periods_cut"}
REFUSED = RENAMED | FILTERED_PERIODS
DAY = dt.datetime(2026, 12, 9, 12)  # the day f_week's counts from (the recordings' headers)


def _drilled(tmp_path: Path, case: str, platform: str) -> list[str]:
    path = tmp_path / "base.xlsx"
    base(path, case)
    with xlio.open(path) as read:
        before = [s.name for s in read]
    _, _, cells, refresh = CASES[case]
    with xlcraft.open(path, platform=platform, author="user", on_notice="ignore", now=DAY) as book:
        if case in REFUSED:
            with pytest.raises(xlcraft.UnsupportedError) as refused:
                book["Pivot"].refresh_pivot("PT")
            assert refused.value.code == ("pivot.source" if case in RENAMED else "pivot.filter")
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
    if case in REFUSED:
        assert _drilled(tmp_path, case, platform) == []
        return
    assert (
        _split(_drilled(tmp_path, case, platform))[0] == _split(_recorded_plain(platform, case))[0]
    )


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(CASES))
def test_show_details_widths_as_excel_s(tmp_path, case, platform):
    if case in REFUSED:
        return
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


def test_a_value_filter_s_records_are_not_left_out(tmp_path):
    """As Excel's: the grand total of the top 1 Name of each Cat, 130, gives all 20 records."""
    path = tmp_path / "base.xlsx"
    base(path, "f_inner_top")
    with xlcraft.open(path, on_notice="ignore") as book:
        book["Pivot"].refresh_pivot("PT")
        assert book["Pivot"].values("B8") == [[130]]
        made = book[book["Pivot"].show_details("B8")]
        assert sum(row[0] for row in made.values("E2:E21")) == 495


def test_the_order_records_are_gathered_in():
    """Those brought forward to fill the places of others come last first."""
    from xlcraft._drill import _gathered

    def order(wanted: str) -> str:
        return "".join(_gathered("abcdefgh"[: len(wanted)], [w == "x" for w in wanted]))

    assert order("xxxx") == "abcd"
    assert order("xx..") == "ab"
    assert order("....") == ""
    assert order("") == ""
    assert order("....xxxx") == "hgfe"
    assert order(".x.x.x.x") == "hbfd"
    assert order("...x") == "d"
    assert order(".x") == "b"


def test_the_period_that_stands_for_its_dates_filter():
    """The finest one a date is grouped by (``f_periods_cut``, ``f_months*``), no coarser one."""
    from xlcraft._drill import _filtered_by

    with xlio.open(CAPTURES / "xlio/files/pivot_group/dates_ymq.grouped.xlsx") as book:
        (table,) = book["Pivot"].pivot_tables
        names = [f.name for f in table.cache.fields]
        assert {n: _filtered_by(table.cache, k) for k, n in enumerate(names)} == {
            "Date": 0, "Num": 1, "Amount": 2, "Months (Date)": 0, "Quarters (Date)": None,
            "Years (Date)": None,
        }  # fmt: skip
