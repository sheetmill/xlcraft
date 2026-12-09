"""Pivot tables with calculated fields and with items grouped by hand, refreshed through xlcraft
against Excel's refreshes (xlrecalc's captures ``pivot_calc`` and ``pivot_discrete``, both
platforms).

Each case's workbook (``tests/captures/xlrecalc/files/<suite>/``: a table Excel built with
calculated fields written into it, or a copy Excel grouped by hand, changed in file form with the
changed records in ``Data``; or Excel for Windows' grouped copy, ``Next`` then copied over
``Data`` as the capture copies it) is refreshed through :meth:`xlcraft.Sheet.refresh_pivot`:
xlrecalc's ``compute`` given each calculated field's formula by name and each grouping by hand,
xlio writing what it gives. Every cell of sheet ``Pivot`` is compared with Excel's recording.
"""

from __future__ import annotations

import shutil
from pathlib import Path

import pytest
from capture.pivot_recalc_import import GROUPED, cells

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "xlrecalc"
CASES = [
    (suite, path.stem)
    for suite in ("pivot_calc", "pivot_discrete")
    for path in sorted((CAPTURES / "files" / suite).glob("*.xlsx"))
]
# a column added to the source, a header renamed: Excel rebuilds the cache's fields, which xlio's
# writer does not (pivot.source)
REFUSED = {"h_addcol": "pivot.source", "h_rename": "pivot.source"}


def _recorded(platform: str, suite: str, case: str) -> list[str]:
    name = f"windows/{suite}.tsv" if platform == "windows" else f"{suite}_mac.tsv"
    lead = f"{case}\trefreshed\t" if suite == "pivot_discrete" else f"{case}\t"
    return [
        line.removeprefix(lead)
        for line in (CAPTURES / name).read_text(encoding="utf-8").splitlines()
        if line.startswith(lead + "cell\t")
    ]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("suite", "case"), CASES)
def test_calculated_fields_and_groups_by_hand_refresh_as_excel_s(tmp_path, suite, case, platform):
    base = tmp_path / "base.xlsx"
    shutil.copyfile(CAPTURES / "files" / suite / f"{case}.xlsx", base)
    recorded = case.removeprefix("g_")
    with xlcraft.open(base, platform=platform, author="user", on_notice="ignore") as book:
        if case.startswith("g_"):  # a grouped copy: the changed records copied over Data
            assert recorded in GROUPED
            book["Next"].copy_range("A1:D13", "Data!A1")
        if case in REFUSED:
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                book["Pivot"].refresh_pivot("PT")
            assert caught.value.code == REFUSED[case]
            return
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx", recalculate="off")
    theirs = _recorded(platform, suite, recorded)
    assert theirs
    assert cells((tmp_path / "out.xlsx").read_bytes()) == theirs


def test_the_comparison_bites(tmp_path):
    """One case's refresh is not another's recording."""
    base = tmp_path / "base.xlsx"
    shutil.copyfile(CAPTURES / "files" / "pivot_calc" / "w_r.xlsx", base)
    with xlcraft.open(base, platform="windows", author="user") as book:
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx", recalculate="off")
    assert cells((tmp_path / "out.xlsx").read_bytes()) != _recorded("windows", "pivot_calc", "w_rc")


def test_a_grouped_date_leaving_its_field_is_refused():
    """Excel removes the whole hand grouping then, as xlio's writer refuses it
    (``pivot.grouped``, before compute)."""
    import datetime

    import xlio

    from xlcraft._pivots import _grouped_date_gone

    day = datetime.datetime
    base = xlio.CacheField("Day", (day(2024, 1, 1), day(2024, 1, 2)))
    group = xlio.FieldGroup(base=0, discrete=(2, 1), items=(day(2024, 1, 1), day(2024, 1, 2), "G"))
    cache = xlio.PivotCache(None, None, (base, xlio.CacheField("Day2", (), group=group,
                                                               database_field=False)))  # fmt: skip
    assert _grouped_date_gone(cache, {"Day": [day(2024, 1, 1), day(2024, 1, 3)]}) is None
    assert _grouped_date_gone(cache, {"Day": [day(2024, 1, 2)]}) == "Day"
