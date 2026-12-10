"""Which pivot cache a new table may share: one that has its fields as the call asks."""

from __future__ import annotations

import datetime as dt

import pytest
import xlio

import xlcraft
from xlcraft import CalculatedItem, PivotField, PivotGroup
from xlcraft._pivot_share import shared_cache

D = dt.datetime
HEADER = ["Region", "Date", "Amount"]
ROWS = [
    HEADER, ["East", D(2024, 1, 5), 10], ["West", D(2024, 2, 9), 20],
    ["North", D(2025, 2, 3), 30], ["East", D(2025, 3, 1), 45],
]  # fmt: skip
SOURCE = xlio.PivotSource("worksheet", sheet="Sheet1", ref="A1:C5")
MONTHS = PivotGroup(("months", "years"))
TENS = PivotGroup("range", 0, 50, 10)
BY_HAND = PivotGroup("discrete", groups={"Coasts": ["East", "West"]})


def _tables(tmp_path, rows, **given):
    path = tmp_path / "book.xlsx"
    with xlcraft.new(platform="windows") as book:
        book["Sheet1"].set_values("A1", ROWS)
        sheet = book.create_sheet("P")
        sheet.add_pivot_table(
            "Sheet1!A1:C5", "A3", rows=rows, values=[("Amount", "sum")], name="PT", **given
        )
        book.save(path)
    with xlio.open(path) as book:
        return book.sheet("P").pivot_tables


def _shared(tables, used, groups=None, fields=None, items=(), options=None, source=SOURCE):
    found = shared_cache(
        tables, source, HEADER, used, groups or {}, fields or {}, items, options or {}
    )
    return found is not None


@pytest.mark.parametrize(
    ("there", "used", "asked", "joins"),
    [
        (None, ["Region", "Amount"], {}, True),
        (None, ["Date"], {"Date": MONTHS}, False),
        (("Date", MONTHS), ["Date"], {"Date": MONTHS}, True),
        (("Date", MONTHS), ["Date"], {"Date": PivotGroup(("years", "months"))}, True),
        (("Date", MONTHS), ["Date"], {"Date": PivotGroup("months")}, False),
        (("Date", MONTHS), ["Date"], {}, False),
        (("Date", MONTHS), ["Region", "Amount"], {}, True),
        (("Amount", TENS), ["Amount"], {"Amount": TENS}, True),
        (("Amount", TENS), ["Amount"], {"Amount": PivotGroup("range", 0, 50, 5)}, False),
        (("Amount", TENS), ["Region"], {}, True),
        (("Region", BY_HAND), ["Region"], {"Region": BY_HAND}, True),
        (("Region", BY_HAND), ["Region"], {}, False),
    ],
)
def test_the_grouping_of_every_field_used_agrees(tmp_path, there, used, asked, joins):
    rows = [PivotField(there[0], group=there[1])] if there else ["Region"]
    assert _shared(_tables(tmp_path, rows), used, asked) is joins


def test_calculated_fields_and_items(tmp_path):
    item = CalculatedItem("Region", "Coasts", "=East+West")
    tables = _tables(
        tmp_path, ["Region"], calculated_fields={"Half": "=Amount/2"}, calculated_items=[item]
    )
    assert _shared(tables, ["Date"])
    stored = CalculatedItem("Region", "Coasts", "Region[East]+Region[West]")
    assert _shared(tables, ["Region"], items=[stored])
    assert not _shared(tables, ["Region"])
    assert not _shared(tables, ["Region"], items=[CalculatedItem("Region", "Coasts", "=East")])
    assert _shared(tables, ["Date"], fields={"half": "Amount/2"})
    assert _shared(tables, ["Date"], fields={"Third": "=Amount/3"})
    assert not _shared(tables, ["Date"], fields={"Half": "=Amount/3"})


def test_the_source_and_the_settings_given(tmp_path):
    tables = _tables(tmp_path, ["Region"])
    for source, joins in (
        (xlio.PivotSource("worksheet", sheet="SHEET1", ref="$A$1:$C$5"), True),
        (xlio.PivotSource("worksheet", sheet="Sheet1", ref="A1:C4"), False),
        (xlio.PivotSource("worksheet", name="Sales"), False),
    ):
        assert _shared(tables, ["Region"], source=source) is joins
    cache = tables[0].cache
    for value, joins in ((None, True), (cache.save_data, True), (not cache.save_data, False)):
        assert _shared(tables, ["Region"], options={"save_data": value}) is joins
