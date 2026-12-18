"""Fields of existing pivot tables grouped and ungrouped, in every table on their cache (xlio's
capture ``pivot_regroup``, Windows)."""

from __future__ import annotations

import re

import pytest
from capture import archives

import xlcraft
from tests.test_pivot_moved import _PARTS, CAPTURES, _level, _ours, _said
from xlcraft import PivotField, PivotGroup

FILES = archives.folder(CAPTURES / "files" / "pivot_regroup")
MONTHS = PivotGroup("months")
PERIODS = PivotGroup(("months", "quarters", "years"))
# case -> the table it is done from (PT, or the one copied beside it), the field, its groupings
CASES = {
    "dates": (True, "Date", [MONTHS, None]),
    "dates_periods": (True, "Date", [PERIODS, None]),
    "dates_columns": (False, "Date", [PERIODS, None]),
    "dates_page": (False, "Date", [MONTHS, None]),
    "dates_off": (False, "Date", [MONTHS, None]),
    "dates_dressed": (True, "Date", [MONTHS, None]),
    "numbers": (True, "Size", [PivotGroup("range", step=10), PivotGroup("range", step=20), None]),
    "numbers_dressed": (True, "Size", [PivotGroup("range", step=10), None]),
    "numbers_off": (False, "Size", [PivotGroup("range", step=10), None]),
    "by_hand": (True, "Region", [PivotGroup("discrete", groups={"Group1": ["East", "North"]}),
                                 None]),
    "by_hand_columns": (False, "Region", [
        PivotGroup("discrete", groups={"Group1": ["East", "North"]}), None]),
    "by_hand_dressed": (True, "Product", [
        PivotGroup("discrete", groups={"Group1": ["Apple", "cherry"]})]),
}  # fmt: skip


@pytest.fixture(scope="module")
def excels():
    out = {}
    recorded = CAPTURES / "windows" / "pivot_regroup.tsv"
    for line in recorded.read_text(encoding="utf-8").splitlines():
        row = line.split("\t")
        if len(row) < 4 or ":" not in row[1]:
            continue
        n, kind = row[1].split(":")
        said = out.setdefault((row[0], int(n)), [])
        if kind == "part" and _PARTS.match(row[2]):
            said.append(_said(row[2], "\t".join(row[3:])))
        elif kind == "cell" and row[3] != "None":
            said.append(f"cell {row[2]} {row[3]}")
    return out


def _tables(book, first):
    """The table a case is done from, and the other."""
    names = [t.name for t in book.pivot_tables]
    names.remove("PT")
    if not names:
        return "PT", None
    return ("PT", names[0]) if first else (names[0], "PT")


@pytest.mark.parametrize("case", list(CASES))
def test_grouped_and_ungrouped_as_excel_does(tmp_path, excels, case):
    """The cells' formats are not compared; the tables' format records are, with their parts."""
    first, field, groupings = CASES[case]
    path = FILES / f"{case}.xlsx"
    for n, group in enumerate(groupings, start=1):
        out = tmp_path / f"{n}.xlsx"
        with xlcraft.open(path, platform="windows") as book:
            name, other = _tables(book, first)
            book["Pivot"].change_pivot_field(name, field, group=group)
            shared = [x for x in book.notices if x.code == "pivot.shared"]
            said = [] if other is None else [("changed", f"{other!r} on 'Pivot'")]
            assert [(x.outcome, x.context["others"]) for x in shared] == said
            book.save(out, recalculate="off")
        path = out
        ours = [x for x in _ours(out) if x.startswith(("xl/", "cell Pivot!"))]
        wanted = [x for x in excels[case, n] if x and not x.startswith("rels")]
        assert (n, _level(ours)) == (n, _level(wanted))


def _book(rows=("Date",), **given):
    import datetime as dt

    book = xlcraft.new(platform="windows")
    days = [dt.datetime(2023, 11, 5), dt.datetime(2024, 1, 5), dt.datetime(2024, 1, 9)]
    book["Sheet1"].set_values("A1", [["Date", "Region", "Amount"], [days[0], "East", 1],
                                     [days[1], "West", 2], [days[2], "North", 4]])  # fmt: skip
    book["Sheet1"].format("A2:A4", number_format="yyyy-mm-dd")
    sheet = book.create_sheet("P")
    sheet.add_pivot_table("Sheet1!A1:C4", "A5", rows=list(rows), values=[("Amount", "sum")],
                          name="PT", **given)  # fmt: skip
    return book, sheet


def test_grouped_otherwise_and_with_settings():
    book, sheet = _book()
    with book:
        sheet.change_pivot_field("PT", "Date", group=MONTHS, subtotals=False, sort="descending")
        (view,) = book.pivot_tables
        assert [(f.name, f.subtotals, f.sort) for f in view.rows] == [
            ("Months (Date)", False, "descending")
        ]
        sheet.change_pivot_field("PT", "Date", group=PivotGroup(("quarters", "years")))
        (view,) = book.pivot_tables
        assert [f.name for f in view.rows] == ["Years (Date)", "Quarters (Date)"]
        assert view.groups == {"Date": PivotGroup(("years", "quarters"))}
        sheet.change_pivot_field("PT", "Date", group=None)
        (view,) = book.pivot_tables
        assert ([f.name for f in view.rows], view.groups) == (["Date"], {})
        assert book.notices == ()  # no other table, and nothing lost


def test_placed_and_grouped_in_one_change():
    book, sheet = _book(["Region"])
    with book:
        sheet.change_pivot_table("PT", columns=[PivotField("Date", group=PERIODS)])
        (view,) = book.pivot_tables
        assert [f.name for f in view.columns] == [
            "Years (Date)", "Quarters (Date)", "Months (Date)",
        ]  # fmt: skip
        assert [f.name for f in view.rows] == ["Region"]
        sheet.change_pivot_table("PT", columns=["Years (Date)"], rows=["Region"])
        (view,) = book.pivot_tables
        assert [f.name for f in view.columns] == ["Years (Date)"]
        sheet.change_pivot_table("PT", columns=[])  # every field of the dates off the table
        assert sheet.refresh_pivot("PT") == book.pivot_tables[0].range
        assert [r[1].value for r in sheet.cells(book.pivot_tables[0].range)][-1] == 7.0


def test_a_grouping_that_fails_changes_nothing():
    book, sheet = _book(["Date", "Region"])
    with book:
        before = book.pivot_tables
        for field, group, message in (
            ("Region", PivotGroup("discrete", groups={"A": ["East", "Nowhere"]}), "no item"),
            ("Region", PivotGroup("discrete", groups={"A": ["East"]}), "one item"),
            ("Amount", MONTHS, "rows or columns"),
            ("Nothing", MONTHS, "no field"),
        ):
            with pytest.raises(ValueError, match=message):
                sheet.change_pivot_field("PT", field, group=group)
        with pytest.raises(ValueError, match="no field"):
            sheet.change_pivot_table("PT", rows=["Region", PivotField("Nope", group=MONTHS)])
        assert book.pivot_tables == before
        assert book.notices == ()
        assert re.match(r"A5:B\d+$", before[0].range)


# The saves here report notices to the default warning; what they say is not what is tested.
pytestmark = pytest.mark.filterwarnings("ignore::xlcraft.EditNoticeWarning")
