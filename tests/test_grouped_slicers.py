"""Slicers and timelines on grouped fields, against xlio's capture ``pivot_grouped_slicers``.

Each step (one added, items or dates chosen, the table refreshed over a changed source, a field
grouped or ungrouped) is made from the workbook Excel had before it, ``<case>.<step - 1>.xlsx``: the
pivot, slicer and timeline parts and the cells are compared with Excel's. The refreshes are Excel
for Mac's too.
"""

from __future__ import annotations

import datetime as dt
import re
from pathlib import Path

import pytest
from capture import archives
from capture.pivot_import import driven_records

import xlcraft
from tests._onto import onto
from xlcraft import PivotGroup

CAPTURES = Path(__file__).parent / "captures" / "xlio"
FILES = archives.folder(CAPTURES / "files" / "pivot_grouped_slicers")
YEARS, MONTHS = "Years (Date)", "Months (Date)"
SOURCE = "A1:E25"


def _slicer(field):
    return lambda b: b["Pivot"].add_slicer("PT", field, "F3")


def _chosen(field, *items):
    return lambda b: b.select_slicer_items(field, items)


def _group(field, group=None, table="PT"):
    return lambda b: b["Pivot"].change_pivot_field(table, field, group=group)


def _timeline(b):
    b["Pivot"].add_timeline("PT", "Date", "F3")
    b.set_timeline_range("Date", dt.date(2024, 3, 1), dt.date(2024, 12, 31))


def _refresh(b):
    b["Next"].copy_range(SOURCE, onto(SOURCE))
    b["Pivot"].refresh_pivot("PT")


BY_MONTH, BY_10 = PivotGroup("months"), PivotGroup("range", step=10)
PERIODS = PivotGroup(("months", "quarters", "years"))
EAST_SOUTH = _chosen("Region", "East", "South")
CASES = {
    "months": [_slicer(MONTHS), _chosen(MONTHS, "Jan", "Mar"), _refresh],
    "months_all": [_refresh],
    "months_dates": [_slicer("Date"), _refresh],
    "months_other": [EAST_SOUTH, _refresh],
    "periods_years": [_slicer(YEARS), _chosen(YEARS, "2025"), _refresh],
    "periods_two": [_chosen(YEARS, "2024"), _chosen(MONTHS, "Mar", "Nov"), _refresh],
    "periods_off": [_slicer(YEARS), _chosen(YEARS, "2024"), _refresh],
    "timeline_months": [_timeline, _refresh],
    "timeline_periods": [_timeline, _refresh],
    "timeline_years": [_chosen(YEARS, "2024"), _refresh],
    "timeline_region": [EAST_SOUTH, _refresh],
    "numbers": [_slicer("Code"), _chosen("Code", "2-11"), _refresh],
    "by_hand": [_slicer("Region2"), _chosen("Region2", "Group1"), _slicer("Region"), _refresh],
    "page_years": [_slicer(YEARS), _chosen(YEARS, "2025"), _refresh],
    "beside": [_chosen(MONTHS, "Jan", "Mar"), _refresh],
    "group_sliced": [EAST_SOUTH, _group("Date", BY_MONTH)],
    "group_dates_chosen": [_group("Date", BY_MONTH, "PT2")],
    "group_timeline": [_group("Date", BY_MONTH), _group("Date")],
    "group_timeline_periods": [_group("Date", PERIODS), _group("Date")],
    "group_numbers": [_chosen("Code", 3, 10), _group("Code", BY_10)],
    "group_by_hand": [
        _chosen("Region", "East", "North", "South"),
        _group("Region", PivotGroup("discrete", groups={"Group1": ["East", "North"]})),
    ],
    "ungroup_months": [_chosen(MONTHS, "Jan", "Mar"), _group("Date")],
    "ungroup_periods": [_group("Date")],
    "ungroup_numbers": [_chosen("Code", "2-11"), _group("Code")],
    "ungroup_by_hand": [_chosen("Region2", "Group1"), _group("Region")],
}
STEPS = [(c, n) for c, steps in CASES.items() for n in range(1, len(steps) + 1)]


def _recorded(platform: str, case: str, n: int) -> list[str]:
    name = "windows/" if platform == "windows" else ""
    out = []
    text = (CAPTURES / f"{name}pivot_grouped_slicers.tsv").read_text(encoding="utf-8")
    for line in text.splitlines():
        if line.startswith(f"{case}\t"):
            row = line.split("\t", 1)[1]
            if platform == "mac":
                out.append(row)
            elif row.startswith(f"{n}:"):
                out.append(row.split(":", 1)[1])
    return out


def _ordered(m: re.Match[str]) -> str:
    return f"<{m[1]}" + "".join(sorted(re.findall(r'\s[\w:]+="[^"]*"', m[2]))) + m[3]


def _plain(lines: list[str]) -> list[str]:
    out = set()
    for line in lines:
        if "pivotCacheRecords" in line[:60]:
            continue
        line = re.sub(r'\s?\bxr\d*:uid="\{[^}]*\}"', "", line)
        line = re.sub(r'\b(cacheId|(?:created|refreshed|updated)Version)="\d+"', r'\1="*"', line)
        line = re.sub(r'\bpivotCacheId="\d+"', 'pivotCacheId="*"', line)
        line = re.sub(r'<ext uri="\{(?:DA1E1B2C|9F748A41)[^"]*".*?</ext>', "", line)
        line = re.sub(r'\s(?:scrollPosition|mc:Ignorable|xmlns:\w+)="[^"]*"', "", line)
        line = line.replace(' dataOnRows="1"', "")
        line = re.sub(r'(<filter [^>]*? id=)"\d+"', r'\1"*"', line)
        line = re.sub(r"<([\w:]+)((?:\s[\w:]+=\"[^\"]*\")*)\s*(/?>)", _ordered, line)
        line = re.sub(r"^(part\t\S+?)\d+\.xml", r"\1.xml", line)
        out.add(line.replace("&gt;", ">"))
    return sorted(out)


@pytest.mark.parametrize(
    ("case", "n", "platform"),
    [(c, n, "windows") for c, n in STEPS]
    + [(c, n, "mac") for c, n in STEPS if CASES[c][n - 1] is _refresh],
)
def test_as_excel_does(tmp_path, case, n, platform):
    path = FILES / f"{case}.{n - 1}.xlsx"
    with xlcraft.open(path, platform=platform, author="user", on_notice="ignore") as book:
        CASES[case][n - 1](book)
        book.save(tmp_path / "out.xlsx", recalculate="off")
    ours = _plain(driven_records((tmp_path / "out.xlsx").read_bytes()))
    assert ours == _plain(_recorded(platform, case, n))


def _lost(book) -> str:
    return "; ".join(n.message for n in book.notices if n.code == "pivot.lost")


def test_the_slicers_that_go_with_their_groups_are_named():
    with xlcraft.open(FILES / "ungroup_months.1.xlsx", platform="windows") as book:
        (view,) = book.slicers
        assert (view.field, view.selected) == (MONTHS, ("Jan", "Mar"))
        book["Pivot"].change_pivot_field("PT", "Date", group=None)
        assert book.slicers == ()
        assert f"slicer {MONTHS!r}" in _lost(book)
    with xlcraft.open(FILES / "group_numbers.1.xlsx", platform="windows") as book:
        assert book.slicers[0].selected == (3.0, 10.0)
        book["Pivot"].change_pivot_field("PT", "Code", group=BY_10)
        (view,) = book.slicers
        assert "2-11" in view.items
        assert view.selected == view.items
        assert "the choice in slicer 'Code'" in _lost(book)


def test_groups_chosen_with_their_field_off_the_table():
    """The same totals as with the groups a report filter, its items chosen there."""
    with xlcraft.open(FILES / "numbers.2.xlsx", platform="windows") as book:
        sheet = book["Pivot"]
        total = list(sheet.cells(book.pivot_tables[0].range))[-1][-1].value
        sheet.change_pivot_table("PT", rows=["Region"])
        assert list(sheet.cells(book.pivot_tables[0].range))[-1][-1].value == total
        book.clear_slicer("Code")
        assert list(sheet.cells(book.pivot_tables[0].range))[-1][-1].value > total
        book.select_slicer_items("Code", ["2-11"])
        sheet.refresh_pivot("PT")
        assert list(sheet.cells(book.pivot_tables[0].range))[-1][-1].value == total
        book.change_slicer("Code", sort="descending")
        assert book.slicers[0].selected == ("2-11",)


def test_a_timeline_takes_no_groups():
    with (
        xlcraft.open(FILES / "periods_years.0.xlsx", platform="windows") as book,
        pytest.raises(xlcraft.RefusedError) as caught,
    ):
        book["Pivot"].add_timeline("PT", YEARS, "F3")
    assert caught.value.code == "pivot.slicer"
