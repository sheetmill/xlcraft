"""``Workbook.slicers`` and ``Workbook.timelines`` over the workbooks Excel saved for xlio's
captures ``pivot_slicers`` and ``pivot_slicer_states``."""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import pytest
import xlio
from capture import archives

import xlcraft

FILES = Path(__file__).parent / "captures" / "xlio" / "files"
CASES = sorted(archives.folder(FILES / "pivot_slicers").glob("*.xlsx"))


@pytest.mark.parametrize("path", CASES, ids=[p.stem for p in CASES])
def test_the_choice_is_what_the_tables_show(path):
    """Each slicer's chosen items are those its tables do not hide (the slicer decides them, and
    Excel saved both)."""
    with xlcraft.open(path) as book:
        slicers = book.slicers
    with xlio.open(path) as read:
        tables = {(s.name, t.name): t for s in read for t in s.pivot_tables}
        names = {s.name for sheet in read for s in sheet.slicers}
    assert {s.name for s in slicers} == names
    for s in slicers:
        assert set(map(repr, s.selected)) <= set(map(repr, s.items))
        for key in s.tables:
            table = tables[key]
            k = [f.name for f in table.cache.fields].index(s.field)
            if any(p.field == k and p.item is not None for p in table.page_fields):
                continue  # one page item chosen: Excel hides none
            shown = [table.cache.fields[k].items[i.index] for i in table.fields[k].items
                     if i.type == "data" and i.index is not None and not i.hidden]  # fmt: skip
            ours = sorted(repr(v).replace("ErrorValue", "ErrorCode") for v in s.selected)
            assert ours == sorted(map(repr, shown))


def test_a_slicer_s_view():
    with xlcraft.open(archives.workbook(FILES / "pivot_slicers" / "one.xlsx")) as book:
        (slicer,) = book.slicers
        assert book.timelines == ()
    assert (slicer.name, slicer.sheet, slicer.field) == ("Region", "Pivot", "Region")
    assert slicer.tables == (("Pivot", "PT"),)
    assert slicer.columns == 1
    assert slicer.items == ("East", "North", "South", "West")


def test_a_timeline_s_view():
    with xlcraft.open(archives.workbook(FILES / "pivot_slicers" / "timeline.xlsx")) as book:
        (timeline,) = book.timelines
    assert (timeline.sheet, timeline.field) == ("Pivot", "Date")
    assert timeline.tables == (("Pivot", "PT"),)
    assert (timeline.start, timeline.end) == (dt.date(2024, 3, 1), dt.date(2024, 12, 31))
    with xlcraft.open(archives.workbook(FILES / "pivot_slicers" / "timeline_none.xlsx")) as book:
        (timeline,) = book.timelines
    assert (timeline.start, timeline.end) == (None, None)


def test_a_workbook_without_any():
    with xlcraft.new() as book:
        assert book.slicers == book.timelines == ()
