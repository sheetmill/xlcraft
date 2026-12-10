"""Filters as Excel itself writes them, read and applied by a refresh (capture
``pivot_set_filters``): every kind, set through Excel's object model on a table of its own.

The workbook Excel saved is refreshed through xlcraft with nothing changed: each table's cells stay
what Excel left under its filters.
"""

from __future__ import annotations

import datetime as dt
import functools
import re
import tempfile
from pathlib import Path

import pytest
from capture.pivot_set_filters import APART, CASES, SUITE, tables

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "windows"
RECORDED = (CAPTURES / f"{SUITE}.tsv").read_text(encoding="utf-8").splitlines()


@functools.cache
def _refreshed() -> dict[str, list[str]]:
    day = re.search(r"count from (\d{4}-\d\d-\d\d)", RECORDED[0])
    assert day is not None
    now = dt.datetime.fromisoformat(day[1])
    with tempfile.TemporaryDirectory() as scratch:
        out = Path(scratch) / "out.xlsx"
        source = CAPTURES / f"{SUITE}.xlsx"
        with xlcraft.open(source, platform="windows", on_notice="ignore", now=now) as book:
            assert set(book.refresh_pivots()) == {("Pivot", case) for case in CASES}
            book.save(out, recalculate="off")
        return tables(out)


@pytest.mark.parametrize("case", list(CASES))
def test_a_filter_excel_set_keeps_its_items(case):
    excel = [line.split("\t", 1)[1] for line in RECORDED if line.startswith(f"{case}\t")]
    kept = [line for line in excel if line.startswith(("place\t", "cell\t"))]
    assert kept
    assert [x for x in _refreshed()[case] if x.startswith(("place\t", "cell\t"))] == kept


def test_what_excel_takes_on_one_field():
    """A second label filter is refused, a value filter beside it is not, where the table does
    not allow several."""
    steps = {tuple(line.split("\t")[:3:2]): line.split("\t")[3]
             for line in RECORDED if "\tstep\t" in line}  # fmt: skip
    assert steps["second_label", "2"] == "refused"
    assert steps["second_value", "2"] == "ok"
    assert set(APART) >= {"second_label", "second_value", "negative_sum", "stale"}
