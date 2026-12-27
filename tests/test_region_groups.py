"""Groups of dates under a region's settings: their names, and what a refresh keeps of them.

The refreshes are compared with xlrecalc's captures ``german_pivot_numbers``, ``spanish_hours``,
``mexican_hours`` and ``german_kept_groups``, from the workbook as it was before Excel's.
"""

from __future__ import annotations

import ast
import datetime as dt
from pathlib import Path
from typing import Any

import pytest
import xlio
from capture import archives
from xlformat import RegionalSettings

import xlcraft
from xlcraft import PivotField, PivotGroup

CAPTURES = Path(__file__).parent / "captures" / "xlrecalc"
FILES = archives.folder(CAPTURES / "files" / "pivot_hours")
PLATFORMS = ("windows", "mac")
REFRESHED = [
    ("german_pivot_numbers", "de-DE", "by_hours"),
    ("spanish_hours", "es-ES", "by_hours"),
    ("mexican_hours", "es-MX", "by_hours"),
    ("german_kept_groups", "de-DE", "kept_hours"),
    ("german_kept_groups", "de-DE", "kept_days"),
    ("german_kept_groups", "de-DE", "kept_months"),
]


def recorded(suite: str, platform: str, case: str) -> list[list[str]]:
    path = CAPTURES / (f"windows/{suite}.tsv" if platform == "windows" else f"{suite}_mac.tsv")
    rows = [x.split("\t") for x in path.read_text(encoding="utf-8").splitlines()]
    return [r[1:] for r in rows if r[0] == case]


def saved(path: Path) -> tuple[dict[str, Any], list[tuple[int, bool]]]:
    """The table's cells, and its row field's items: the place in the cache, and if hidden."""
    with xlio.open(path) as book:
        sheet = book["Pivot"]
        cells = {f"{'AB'[c.column - 1]}{c.row}": c.value for c in sheet.cells() if c.column < 3}
        table = sheet.pivot_tables[0]
        field = table.fields[next(k for k in table.row_fields if k >= 0)]
        items = [(i.index or 0, bool(i.hidden)) for i in field.items if i.type == "data"]
    return cells, items


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize(("suite", "region", "case"), REFRESHED)
def test_a_refresh_leaves_the_groups_excel_leaves(
    suite: str, region: str, case: str, platform: str, tmp_path: Path
) -> None:
    path = tmp_path / "refreshed.xlsx"
    settings = RegionalSettings(region)
    with xlcraft.open(
        FILES / f"{case}.xlsx", platform=platform, regional_settings=settings
    ) as book:
        book["Pivot"].refresh_pivot("PT")
        book.save(path)
    cells, items = saved(path)
    rows = recorded(suite, platform, case)
    excel = {r[1]: ast.literal_eval(r[3]) for r in rows if r[0] == "cell" and r[1][0] in "AB"}
    assert len(excel) > 6
    assert {k: v for k, v in cells.items() if k in excel} == excel
    kept = [ast.literal_eval(r[3]) for r in rows if r[0] == "items"]
    assert not kept or items == kept[0]
    assert bool(kept) == case.startswith("kept")


@pytest.mark.parametrize("platform", PLATFORMS)
def test_months_moved_by_hand_stay_hidden_without_a_region_too(
    platform: str, tmp_path: Path
) -> None:
    """``Aug`` moved to the front and ``Feb`` hidden: a refresh left ``Mar`` out."""
    path = tmp_path / "refreshed.xlsx"
    with xlcraft.open(FILES / "kept_months.xlsx", platform=platform) as book:
        book["Pivot"].refresh_pivot("PT")
        shown = [c.text for r in book["Pivot"].cells("A4:A7") for c in r]
        book.save(path)
    assert shown == ["Jan", "Mar", "Apr", "Jun"]
    assert saved(path)[1][:4] == [(8, False), (0, False), (1, False), (2, True)]


@pytest.mark.parametrize(
    ("region", "platform", "first", "last"),
    [
        ("de-DE", "windows", "00", "23"),
        ("de-DE", "mac", "00", "23"),
        ("es-ES", "windows", "0", "23"),
        ("es-ES", "mac", "0", "23"),
        ("es-MX", "windows", "12 a. m.", "11 p. m."),
        ("es-MX", "mac", "12 a.m.", "11 p.m."),
        ("en-US", "windows", "12 AM", "11 PM"),
        ("en-US", "mac", "12 AM", "11 PM"),
    ],
)
def test_hours_made_or_grouped_anew_have_the_region_s_names(
    region: str, platform: str, first: str, last: str, tmp_path: Path
) -> None:
    """The names the captures record, in a table built so and in one grouped afterwards."""
    path = tmp_path / "hours.xlsx"
    hours = PivotGroup("hours")
    with xlcraft.new(platform=platform, regional_settings=RegionalSettings(region)) as book:
        table_of(book, "hours", 24)
        sheet = book.create_sheet("Later")
        sheet.add_pivot_table("Sheet1!A1:B25", "A3", rows=["When"], values=[SUM], name="L")
        sheet.change_pivot_field("L", "When", group=hours)
        book.save(path)
    with xlio.open(path) as read:
        for name in ("P", "Later"):
            cells = {(c.row, c.column): c.value for c in read[name].cells()}
            assert (cells[4, 1], cells[27, 1]) == (first, last)


SUM = ("Amount", "sum")


def table_of(book: xlcraft.Workbook, by: Any, count: int) -> None:
    """A pivot table ``T`` on sheet ``P`` over ``count`` dates, one in each group."""
    start = dt.datetime(2026, 1, 5, 0, 30)
    days = {
        "hours": [start + dt.timedelta(hours=k) for k in range(count)],
        "days": [start + dt.timedelta(days=k) for k in range(count)],
        "months": [dt.datetime(2026, k % 12 + 1, 5) for k in range(count)],
    }[by]
    rows = [["When", "Amount"], *([day, k + 1] for k, day in enumerate(days))]
    book["Sheet1"].set_values("A1", rows)
    row = PivotField("When", group=PivotGroup(by))
    book.create_sheet("P").add_pivot_table(
        f"Sheet1!A1:B{count + 1}", "A3", rows=[row], values=[SUM], name="T"
    )


CHOSEN = [  # a period, its dates, and the groups chosen: in Germany, and in the United States
    ("hours", 24, ["03", "13"], ["3 AM", "1 PM"]),
    ("days", 12, ["07. Jan", "09. Jan"], ["7-Jan", "9-Jan"]),
    ("months", 12, ["Jan", "Mai"], ["Jan", "May"]),
    ("months", 12, ["Mai"], ["May"]),
]


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("saved_in", ["de-DE", "en-US"])
@pytest.mark.parametrize(("by", "count", "german", "english"), CHOSEN)
def test_a_slicer_s_groups_are_kept_or_the_refresh_refused(
    by: str, count: int, german: list[str], english: list[str], saved_in: str, platform: str,
    tmp_path: Path,
) -> None:  # fmt: skip
    """Refused where the settings name the groups otherwise than the file; kept in one region."""
    chosen, other = (german, "en-US") if saved_in == "de-DE" else (english, "de-DE")
    path = tmp_path / "chosen.xlsx"
    home = RegionalSettings(saved_in)
    with xlcraft.new(platform=platform, regional_settings=home) as book:
        table_of(book, by, count)
        slicer = book["P"].add_slicer("T", f"{by.capitalize()} (When)", "E3")
        book.select_slicer_items(slicer, chosen)
        book.save(path)

    def shown(book: xlcraft.Workbook) -> list[list[str]]:
        return [[c.text for c in r] for r in book["P"].cells(f"A4:B{4 + len(chosen)}")]

    with xlcraft.open(path, platform=platform, regional_settings=RegionalSettings(other)) as book:
        before = shown(book)
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            book["P"].refresh_pivot("T")
        assert caught.value.code == "pivot.slicer"
        assert f"what the file calls {chosen[-1 if by == 'months' else 0]!r} is" in str(
            caught.value
        )
        assert "regional_settings=" in str(caught.value)
        assert shown(book) == before
    with xlcraft.open(path, platform=platform, regional_settings=home) as book:
        book["Sheet1"].set(f"B{count + 1}", 100)
        book["P"].refresh_pivot("T")
        assert [r[0] for r in shown(book)] == [*chosen, "Grand Total"]


@pytest.mark.parametrize("platform", PLATFORMS)
def test_groups_named_alike_everywhere_keep_a_slicer_s_choice(
    platform: str, tmp_path: Path
) -> None:
    """Minutes and years: the groups at the ends hold a date, and are not chosen."""
    path = tmp_path / "chosen.xlsx"
    with xlcraft.new(platform=platform, regional_settings=RegionalSettings("de-DE")) as book:
        days = [dt.datetime(2020 + k, 3, 5, 0, 7 * k) for k in range(6)]
        rows = [["When", "Amount"], *([day, k] for k, day in enumerate(days))]
        book["Sheet1"].set_values("A1", rows)
        for by, name, item in (
            ("minutes", "Minutes (When)", ":14"),
            ("years", "Years (When)", "2022"),
        ):
            row = PivotField("When", group=PivotGroup(by))  # type: ignore[arg-type]
            sheet = book.create_sheet(by)
            sheet.add_pivot_table("Sheet1!A1:B7", "A3", rows=[row], values=[SUM], name=by)
            book.select_slicer_items(sheet.add_slicer(by, name, "E3"), [item])
        book.save(path)
    with xlcraft.open(path, platform=platform) as book:
        for by, item in (("minutes", ":14"), ("years", "2022")):
            book[by].refresh_pivot(by)
            assert [c.text for r in book[by].cells("A4:A5") for c in r] == [item, "Grand Total"]
