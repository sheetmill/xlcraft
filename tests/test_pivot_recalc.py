"""Pivot tables with calculated fields, items grouped by hand, items with no data shown and field
filters, refreshed through xlcraft against Excel's refreshes (xlrecalc's captures ``pivot_calc``,
``pivot_discrete``, ``pivot_show_all``, ``pivot_filter``, ``pivot_whole_day``,
``pivot_filter_axes``, ``pivot_citem_dates``, ``pivot_group_filters``, ``pivot_number_format``,
``pivot_rest`` and ``pivot_group_breaks``, both platforms).

Each case's workbook (``tests/captures/xlrecalc/files/<suite>/``: a table Excel built with
calculated fields written into it, or a copy Excel grouped by hand, changed in file form with the
changed records in ``Data``; or Excel for Windows' grouped copy, ``Next`` then copied over
``Data`` as the capture copies it) is refreshed through :meth:`xlcraft.Sheet.refresh_pivot`:
xlrecalc's ``compute`` given each calculated field's formula by name and each grouping by hand,
xlio writing what it gives. Every cell of sheet ``Pivot`` is compared with Excel's recording.
"""

from __future__ import annotations

import datetime as dt
import shutil
import zipfile
from pathlib import Path

import pytest
from capture.pivot_recalc_import import GROUPED, SUITES, cells

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "xlrecalc"
CASES = [
    (suite, path.stem)
    for suite in SUITES
    for path in sorted((CAPTURES / "files" / suite).glob("*.xlsx"))
]
# a column added to the source, a header renamed: Excel rebuilds the cache's fields, which xlio's
# writer does not (pivot.source)
REFUSED = {
    "h_addcol": "pivot.source",
    "h_rename": "pivot.source",
    # filters no capture settles (xlrecalc's test_pivot_filter.py, REFUSED)
    "neg2_toppct50": "pivot.filter",
    # a filter after Σ Values, which takes one value field's columns
    **dict.fromkeys(("c_values_first", "c_values_first_qty"), "pivot.filter"),
    # filters on a report filter: Excel makes none, and those a file holds filter nothing
    **dict.fromkeys(("p_label", "p_top", "p_gt", "p_date", "p_today"), "pivot.filter"),
    "dde_mai": "pivot.filter",  # a month named in German, which xlrecalc does not read
    "w_num_label": "pivot.filter",  # a label filter on ranges, of which Excel makes none
}
# the Mac's order of symbols in a label comparison is not known
MAC_REFUSED = {
    "t_lt_paren",
    "t_gt_paren",
    "t_gt_op",
    "sym_gt_hash",
    "sym_lt_under",
    "sym_gt_plus",
    "sym_lt_dash",
}
# a value its grouping does not take: Excel removes the field's groups (not written yet)
UNGROUPED = {
    p.stem for p in (CAPTURES / "files" / "pivot_group_breaks").glob("*.xlsx")
} - {"g_my_range_number"}  # fmt: skip
# Excel opens none of these: a Top 10 sum below 0
UNOPENED = {"neg_botsum_m30", "neg_botsum_m100", "neg_topsum_m10"}
# the day the recordings' relative dates count from
DAY = dt.datetime(2026, 12, 9, 12)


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
    case = case.replace("made-", "made:")
    copied = suite == "pivot_discrete" and case.startswith("g_")
    recorded = case.removeprefix("g_") if copied else case
    if case in UNOPENED:
        pytest.skip("Excel does not open it")
    with xlcraft.open(base, platform=platform, author="user", on_notice="ignore", now=DAY) as book:
        if copied:  # a grouped copy: the changed records copied over Data
            assert recorded in GROUPED
            book["Next"].copy_range("A1:D13", "Data!A1")
        if case in UNGROUPED:
            with pytest.raises(xlcraft.UnsupportedError, match="whose groups Excel removes") as why:
                book["Pivot"].refresh_pivot("PT")
            assert why.value.code == "pivot.grouped"
            return
        if case in REFUSED or (case in MAC_REFUSED and platform == "mac"):
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                book["Pivot"].refresh_pivot("PT")
            assert caught.value.code == REFUSED.get(case, "pivot.filter")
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


def test_an_equals_filter_as_excel_saves_it(tmp_path):
    """Excel writes the text as a ``filters`` of its own, inside the table's: read all the same."""
    source = CAPTURES / "files" / "pivot_filter" / "l_eq_apple.xlsx"
    shown = {}
    for form in ("custom", "filters"):
        path = tmp_path / f"{form}.xlsx"
        with zipfile.ZipFile(source) as z, zipfile.ZipFile(path, "w") as made:
            for info in z.infolist():
                body = z.read(info)
                if form == "filters" and info.filename == "xl/pivotTables/pivotTable1.xml":
                    old = b'<customFilters><customFilter val="apple"/></customFilters>'
                    assert old in body
                    body = body.replace(old, b'<filters><filter val="apple"/></filters>')
                made.writestr(info, body)
        with xlcraft.open(path, platform="windows") as book:
            book["Pivot"].refresh_pivot("PT")
            shown[form] = book["Pivot"].values("A3:B8")
    assert shown["custom"] == shown["filters"]
