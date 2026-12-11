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
        tables,
        source,
        HEADER,
        used,
        groups or {},
        fields or {},
        items,
        options or {},
        lambda _: True,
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
    assert not _shared(tables, ["Date"], fields={"Third": "=Amount/3"})  # it would gain one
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


# built in a workbook ------------------------------------------------------------------------------

YEARS = PivotGroup("years")


def _two(book, first=(), second=(), between=None, **given):
    """Two pivot tables over one source; whether they share its copy."""
    book["Sheet1"].set_values("A1", ROWS)
    sheet = book.create_sheet("P")
    total = [("Amount", "sum")]
    sheet.add_pivot_table("Sheet1!A1:C5", "A3", rows=first or ["Region"], values=total, name="One")
    if between is not None:
        between(book)
    sheet.add_pivot_table(
        "Sheet1!A1:C5", "K3", rows=second or ["Region"], values=total, name="Two", **given
    )
    return _caches(book)


def _caches(book):
    state = book._pivot_state()
    return len({t.cache.part for _, t in state.tables}) == 1


@pytest.mark.parametrize(
    ("first", "second", "given", "shared"),
    [
        (["Region"], ["Date"], {}, True),
        (["Region"], ["Region"], {"share_cache": False}, False),
        (["Region"], ["Region"], {"auto_refresh": True}, True),
        (["Region"], ["Region"], {"auto_refresh": False}, False),
        ([PivotField("Date", group=YEARS)], [PivotField("Date", group=YEARS)], {}, True),
        ([PivotField("Date", group=YEARS)], ["Region"], {}, True),
        ([PivotField("Date", group=YEARS)], ["Date"], {}, False),
        (["Date"], [PivotField("Date", group=YEARS)], {}, False),
        (["Region"], ["Region"], {"calculated_fields": {"Half": "=Amount/2"}}, False),
    ],
)
def test_a_new_table_shares_a_copy_that_holds_what_it_asks_for(first, second, given, shared):
    with xlcraft.new(platform="windows") as book:
        assert _two(book, first, second, **given) is shared
        one, two = book.pivot_tables
        assert [f.name for f in two.rows] == [
            "Years (Date)" if isinstance(f, PivotField) else f for f in second
        ]
        assert two.auto_refresh is (given.get("auto_refresh") is not False)
        assert one.auto_refresh is True
        assert book["P"].cells(two.range)[-1][1].value == 105.0
        assert book.notices == ()


def test_a_copy_older_than_the_source_is_not_shared(tmp_path):
    with xlcraft.new(platform="windows") as book:
        assert not _two(book, between=lambda b: b["Sheet1"].set("C2", 11))
        assert [book["P"].cells(t.range)[-1][1].value for t in book.pivot_tables] == [105.0, 106.0]

    def again(book):
        book["Sheet1"].set("C2", 11)
        book.refresh_pivots()

    with xlcraft.new(platform="windows") as book:
        assert _two(book, between=again)


@pytest.mark.parametrize(("formula", "shared"), [("=RAND()", False), ("=5+5", True)])
def test_the_clock_and_a_copy_of_this_session_or_of_a_file(tmp_path, formula, shared):
    path = tmp_path / "book.xlsx"
    with xlcraft.new(platform="windows") as book:
        assert _two(book, between=None)
        book["Sheet1"].set_formula("C2", formula)
        book.refresh_pivots()
        sheet = book["P"]
        sheet.add_pivot_table(
            "Sheet1!A1:C5", "T3", rows=["Region"], values=[("Amount", "sum")], name="Three"
        )
        assert _caches(book)  # read in this session: only the clock moved since
        book.save(path)
        assert book.notices == ()
    with xlcraft.open(path) as book:
        book["P"].add_pivot_table(
            "Sheet1!A1:C5", "AB3", rows=["Region"], values=[("Amount", "sum")], name="Four"
        )
        assert _caches(book) is shared


def test_a_slicer_connects_tables_that_share_a_copy():
    with xlcraft.new(platform="windows") as book:
        _two(book)
        sheet = book["P"]
        sheet.add_slicer("One", "Region", "P3", name="Pick")
        book.connect_slicer("Pick", "Two", table_sheet="P")
        sheet.add_pivot_table(
            "Sheet1!A1:C5", "A30", rows=["Region"], values=[("Amount", "sum")], name="Apart",
            share_cache=False,
        )  # fmt: skip
        with pytest.raises(xlcraft.RefusedError, match="share_cache=True"):
            book.connect_slicer("Pick", "Apart", table_sheet="P")


def test_settings_of_the_copy_change_for_every_table_on_it():
    with xlcraft.new(platform="windows") as book:
        _two(book)
        book["P"].change_pivot_table("One", auto_refresh=False, show_values_row=True)
        assert [(t.auto_refresh, t.show_values_row) for t in book.pivot_tables] == [
            (False, True), (False, False),
        ]  # fmt: skip
        book["P"].refresh_pivot("Two")
        assert [t.auto_refresh for t in book.pivot_tables] == [False, False]


def test_a_copy_with_auto_refresh_off_is_shared_and_keeps_it():
    """As every file older than the setting has it, and a call that says nothing of it."""
    with xlcraft.new() as book:
        book["Sheet1"].set_values("A1", [["Region", "Amount"], ["East", 1], ["West", 2]])
        sheet = book.create_sheet("P") or book["P"]
        for cell, given in (("A3", {"auto_refresh": False}), ("D3", {}),
                            ("G3", {"auto_refresh": True})):  # fmt: skip
            sheet.add_pivot_table(
                "Sheet1!A1:B3", cell, rows=["Region"], values=[("Amount", "sum")], **given
            )
        tables = [t for _, t in book._pivot_state().tables]
        assert [t.cache.auto_refresh for t in tables] == [False, False, True]
        assert tables[0].cache.part == tables[1].cache.part != tables[2].cache.part
