"""Groups of dates under a region's settings: their names, and what a refresh keeps of them.

The refreshes are compared with xlrecalc's captures ``german_pivot_numbers``, ``spanish_hours``,
``mexican_hours`` and ``german_kept_groups``, from the workbook as it was before Excel's refresh.
"""

from __future__ import annotations

import ast
import dataclasses
import datetime as dt
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest
import xlio
from capture import archives
from xlformat import RegionalSettings
from xlrecalc import pivot

import xlcraft
from xlcraft import PivotField, PivotGroup, _pivots
from xlcraft._viewer import Viewer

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
        renamed = chosen[-1 if by == "months" else 0]
        assert f"what the file calls {renamed!r} are in" in str(caught.value)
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


ACROSS = [(a, b) for a in PLATFORMS for b in PLATFORMS]


@pytest.mark.parametrize(("saved_on", "opened_on"), ACROSS)
@pytest.mark.parametrize(
    ("by", "off", "total"),
    [
        ("months", "Feb", 248),
        ("quarters", "Qtr2", 222),
        ("hours", "5 AM", 248),
        ("days", "7-Feb", 248),
    ],
)
def test_ends_without_a_record_refuse_nothing(
    by: Any, off: str, total: int, saved_on: str, opened_on: str, tmp_path: Path
) -> None:
    """One item switched off leaves the ends chosen, ``<1/6/25`` on the Mac, ``<1/6/2025`` else."""
    path = tmp_path / "off.xlsx"
    days = [dt.datetime(y, m, 5 + m, m + 3, 30) for y in (2025, 2026) for m in range(1, 13)]
    with xlcraft.new(platform=saved_on) as book:
        rows = [["When", "Amount"], *([day, day.month] for day in days)]
        book["Sheet1"].set_values("A1", rows)
        row = PivotField("When", group=PivotGroup(by))
        sheet = book.create_sheet("P")
        sheet.add_pivot_table("Sheet1!A1:B25", "A3", rows=[row], values=[SUM], name="T")
        slicer = sheet.add_slicer("T", f"{by.capitalize()} (When)", "E3")
        items = list(book.slicers[0].items)
        assert [str(x)[0] for x in items if str(x)[0] in "<>"] == ["<", ">"]
        book.select_slicer_items(slicer, [x for x in items if x != off])
        book.save(path)
    with xlcraft.open(path, platform=opened_on) as book:
        book["Sheet1"].set("B4", 99)
        book["P"].refresh_pivot("T")
        shown = {r[0].text: r[1].text for r in book["P"].cells("A4:B40") if r[0].text}
    assert off not in shown
    assert shown["Grand Total"] == str(total)


def bounded(
    path: Path, by: Any, platform: str, region: str, days: list[dt.datetime], ends: bool
) -> tuple[str, int]:
    """A table of groups from March to September, a slicer on it without one group.

    ``ends``: the groups before and after are chosen; else left out. Gives the one left out, and its
    amount.
    """
    with xlcraft.new(platform=platform, regional_settings=RegionalSettings(region)) as book:
        rows = [["When", "Amount"], *([day, 2**k] for k, day in enumerate(days))]
        book["Sheet1"].set_values("A1", rows)
        group = PivotGroup(by, start=dt.datetime(2025, 3, 1), end=dt.datetime(2025, 10, 1))
        sheet = book.create_sheet("P")
        sheet.add_pivot_table(
            f"Sheet1!A1:B{len(days) + 1}", "A3", rows=[PivotField("When", group=group)],
            values=[SUM], name="T",
        )  # fmt: skip
        slicer = sheet.add_slicer("T", f"{by.capitalize()} (When)", "E3")
        items = [str(x) for x in book.slicers[0].items]
        off = next(x for x in items if x[0] not in "<>")
        amount = next(int(r[1].text) for r in sheet.cells("A4:B20") if r[0].text == off)
        gone = {off} if ends else {off, *(x for x in items if x[0] in "<>")}
        book.select_slicer_items(slicer, [x for x in items if x not in gone])
        book.save(path)
    return off, amount


YEAR = [dt.datetime(2025, m, 5, m, 30) for m in range(1, 13)]
INSIDE = YEAR[2:9]


def refreshed(
    path: Path, platform: str, region: str, dates: dict[str, dt.datetime]
) -> dict[str, str]:
    """The groups shown and their totals after ``dates`` are set and the table refreshed."""
    with xlcraft.open(path, platform=platform, regional_settings=RegionalSettings(region)) as book:
        for cell, day in dates.items():
            book["Sheet1"].set(cell, day)
        book["P"].refresh_pivot("T")
        return {r[0].text: r[1].text for r in book["P"].cells("A4:B40") if r[0].text}


@pytest.mark.parametrize(("saved_on", "opened_on"), ACROSS)
@pytest.mark.parametrize("ends", [True, False])
@pytest.mark.parametrize("by", ["months", "hours", "days"])
def test_ends_with_records_are_kept_left_out_or_refused(
    by: str, ends: bool, saved_on: str, opened_on: str, tmp_path: Path
) -> None:
    """Records beyond the bounds stated: chosen, they are never dropped without a word."""
    path = tmp_path / "ends.xlsx"
    off, amount = bounded(path, by, saved_on, "en-US", YEAR, ends)
    if ends and saved_on != opened_on:
        with pytest.raises(
            xlcraft.UnsupportedError, match=r"what the file calls '<3/1/(20)?25' are in"
        ) as caught:
            refreshed(path, opened_on, "en-US", {})
        assert caught.value.code == "pivot.slicer"
        return
    shown = refreshed(path, opened_on, "en-US", {})
    assert off not in shown
    inside = sum(2**k for k in range(2, 9)) - amount
    beyond = sum(2**k for k in (0, 1, 9, 10, 11)) if ends else 0
    assert shown["Grand Total"] == str(inside + beyond)
    assert sum(x[0] in "<>" for x in shown) == (2 if ends else 0)


def test_ends_chosen_under_another_region(tmp_path: Path) -> None:
    """Quarters are named alike in Germany: the ends alone decide."""
    path = tmp_path / "ends.xlsx"
    bounded(path, "quarters", "windows", "de-DE", INSIDE, ends=True)
    assert "Grand Total" in refreshed(path, "windows", "en-US", {})
    bounded(path, "quarters", "windows", "de-DE", YEAR, ends=True)
    with pytest.raises(xlcraft.UnsupportedError, match=r"'<01\.03\.2025' are in '<3/1/2025'"):
        refreshed(path, "windows", "en-US", {})
    bounded(path, "quarters", "windows", "de-DE", YEAR, ends=False)
    assert not [x for x in refreshed(path, "windows", "en-US", {}) if x[0] in "<>"]


def test_ends_that_gain_or_lose_their_records(tmp_path: Path) -> None:
    """What counts is a record at the refresh, not one in the file."""
    path = tmp_path / "ends.xlsx"
    early = {"A3": dt.datetime(2025, 1, 5)}
    bounded(path, "months", "mac", "en-US", INSIDE, ends=True)
    assert refreshed(path, "mac", "en-US", early)["<3/1/25"] == "2"
    with pytest.raises(xlcraft.UnsupportedError, match="'<3/1/25' are in '<3/1/2025'"):
        refreshed(path, "windows", "en-US", early)
    bounded(path, "months", "mac", "en-US", [dt.datetime(2025, 1, 5), *INSIDE], ends=True)
    shown = refreshed(path, "windows", "en-US", {"A2": dt.datetime(2025, 4, 9)})
    assert not [x for x in shown if x[0] in "<>"]
    assert shown["Grand Total"] == str(2**8 - 1 - 2)


DATES = [dt.datetime(2024 + m // 12, m % 12 + 1, 3 + m % 9, m % 24, 7 * m % 60) for m in range(20)]
HALVES = [3 * k + 0.5 for k in range(20)]
FROM, TO = dt.datetime(2024, 3, 1), dt.datetime(2025, 3, 1)
KINDS: dict[str, tuple[list[Any], PivotGroup]] = {
    "tens": ([3.0 * k for k in range(20)], PivotGroup("range", step=10)),
    "tens of decimals": (HALVES, PivotGroup("range", step=10)),
    "halves": ([x / 10 for x in HALVES], PivotGroup("range", step=0.5)),
    "fives, bounds": (HALVES, PivotGroup("range", start=10, end=40, step=5)),
    **{
        by: (DATES, PivotGroup(by))  # type: ignore[arg-type]
        for by in ("years", "quarters", "months", "days", "hours", "minutes")
    },
    "7 days": (DATES, PivotGroup("days", step=7)),
    "months, bounds": (DATES, PivotGroup("months", start=FROM, end=TO)),
    "hours, bounds": (DATES, PivotGroup("hours", start=FROM, end=TO)),
}
NUMBERS = [k for k, (values, _) in KINDS.items() if values is not DATES]


def one_off(
    path: Path, values: list[Any], group: PivotGroup, home: tuple[str, str], which: str
) -> tuple[str, int, int]:
    """Saves a table of groups, a slicer on it with one switched off that holds records.

    ``which``: the first that holds one, or the middle one. Gives its name, its amount and all.
    """
    platform, region = home
    with xlcraft.new(platform=platform, regional_settings=RegionalSettings(region)) as book:
        rows = [["K", "Amount"], *([v, 2**k] for k, v in enumerate(values))]
        book["Sheet1"].set_values("A1", rows)
        sheet = book.create_sheet("P")
        sheet.add_pivot_table(
            f"Sheet1!A1:B{len(values) + 1}", "A3", rows=[PivotField("K", group=group)],
            values=[SUM], name="T",
        )  # fmt: skip
        field = "K" if group.by == "range" else f"{str(group.by).capitalize()} (K)"
        slicer = sheet.add_slicer("T", field, "E3")
        shown = totals(book)
        every = shown.pop("Grand Total")
        names = [str(x) for x in book.slicers[0].items]
        holding = [x for x in names if x in shown]
        off = holding[0 if which == "first" else len(holding) // 2]
        book.select_slicer_items(slicer, [x for x in names if x != off])
        assert totals(book)["Grand Total"] == every - shown[off]
        book.save(path)
    return off, shown[off], every


def totals(book: xlcraft.Workbook) -> dict[str, int]:
    return {r[0].text: int(r[1].text) for r in book["P"].cells("A4:B70") if r[0].text}


def refresh(path: Path, home: tuple[str, str], cells: dict[str, Any]) -> dict[str, int]:
    platform, region = home
    with xlcraft.open(path, platform=platform, regional_settings=RegionalSettings(region)) as book:
        for cell, value in cells.items():
            book["Sheet1"].set(cell, value)
        book["P"].refresh_pivot("T")
        out = totals(book)
        book.save(path)
    return out


def right_or_refused(
    path: Path, home: tuple[str, str], cells: dict[str, Any]
) -> dict[str, int] | None:
    """The refresh, or ``None`` where it is refused for a slicer's choice."""
    try:
        return refresh(path, home, cells)
    except xlcraft.UnsupportedError as exc:
        if exc.code != "pivot.slicer":
            raise
        return None


HOMES = [("windows", "en-US"), ("mac", "en-US"), ("windows", "de-DE")]


# xlio writes a slicer over several days in en-US for Windows alone
@pytest.mark.parametrize(
    ("kind", "home"), [(k, h) for k in KINDS for h in HOMES if k != "7 days" or h == HOMES[0]]
)
@pytest.mark.parametrize("which", ["first", "middle"])
@pytest.mark.parametrize("blank", [True, False])
def test_a_file_s_own_settings_refuse_nothing(
    kind: str, blank: bool, which: str, home: tuple[str, str], tmp_path: Path
) -> None:
    """Blanks are in the first group, and decimals change the names: the file's all the same."""
    values, group = KINDS[kind]
    values = [None if blank and k == 5 else v for k, v in enumerate(values)]
    path = tmp_path / "own.xlsx"
    off, amount, every = one_off(path, values, group, home, which)
    shown = refresh(path, home, {})
    assert off not in shown
    assert shown["Grand Total"] == every - amount


@pytest.mark.parametrize(
    ("home", "away"),
    [(a, b) for a in HOMES for b in HOMES if a != b],
)
@pytest.mark.parametrize("which", ["first", "middle"])
@pytest.mark.parametrize("kind", [k for k in KINDS if k != "7 days"])
def test_a_blank_is_never_dropped_elsewhere(
    kind: str, which: str, home: tuple[str, str], away: tuple[str, str], tmp_path: Path
) -> None:
    """The first group of dates holds the blank and a short date in its name: kept or refused."""
    values, group = KINDS[kind]
    values = [None if k == 5 else v for k, v in enumerate(values)]
    path = tmp_path / "away.xlsx"
    off, amount, every = one_off(path, values, group, home, which)
    blank_chosen = off[0] != "<"
    if kind not in NUMBERS and blank_chosen:
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            refresh(path, away, {})
        assert caught.value.code == "pivot.slicer"
        return
    shown = right_or_refused(path, away, {})
    if shown is None:
        assert kind not in NUMBERS
    else:
        assert shown["Grand Total"] == every - amount


SPACED = [dt.datetime(2025, 3, 3) + dt.timedelta(days=9 * k, hours=5 * k % 24) for k in range(24)]
GROWN: dict[str, tuple[list[Any], PivotGroup, Any, Any]] = {  # rows later, and earlier
    **{
        by: (SPACED, PivotGroup(by), dt.timedelta(days=100), dt.timedelta(days=40))  # type: ignore[arg-type]
        for by in ("months", "quarters", "days", "hours")
    },
    "7 days": (SPACED, PivotGroup("days", step=7), dt.timedelta(days=100), dt.timedelta(days=40)),
    "tens": ([10 + 3.25 * k for k in range(24)], PivotGroup("range", step=10), 40, 7.5),
}


def grown(kind: str, change: str) -> tuple[list[Any], PivotGroup, dict[str, Any]]:
    """A kind's values, and the cells that add two rows beyond the bounds or take the first's."""
    values, group, after, before = GROWN[kind]
    beyond = {"later": values[-1] + after, "earlier": values[0] - before, "removed": values[5]}
    cells = ("A2", "A3") if change == "removed" else ("A26", "A27")
    return [*values, values[5], values[5]], group, dict.fromkeys(cells, beyond[change])


# the grand total after rows later, rows earlier and the first removed, as 0.2.0 to 0.5.0 give it
GROWN_TOTALS = {
    "months": (67093503, 67093503, 67093503),
    "quarters": (67092495, 67092495, 16760844),
    "days": (67043327, 67043327, 67043327),
    "hours": (66060287, 66060287, 66060287),
    "7 days": (8380415, None, None),  # refused by xlio, as before
    "tens": (16719871, 67108863, 67108863),
}
CHANGES = ("later", "earlier", "removed")


@pytest.mark.parametrize(
    ("kind", "change", "platform", "total"),
    [
        (kind, change, platform, total)
        for kind, given in GROWN_TOTALS.items()
        for change, total in zip(CHANGES, given, strict=True)
        for platform in PLATFORMS
        if total is not None and (kind != "7 days" or platform == "windows")
    ],
)
def test_a_source_that_changed_is_not_another_region_s(
    kind: str, change: str, platform: str, total: int, tmp_path: Path
) -> None:
    """No refresh under the file's own settings is refused for its names, whatever the bounds.

    Automatic bounds that move name the groups of numbers and of several days anew, and a choice
    among them goes with the names. What Excel keeps of it is not captured.
    """
    values, group, cells = grown(kind, change)
    path = tmp_path / "grown.xlsx"
    home = (platform, "en-US")
    off, _, _ = one_off(path, values, group, home, "middle")
    shown = refresh(path, home, cells)
    assert off not in shown
    assert shown["Grand Total"] == total


@pytest.mark.parametrize("away", [("mac", "en-US"), ("windows", "de-DE")])
@pytest.mark.parametrize("change", CHANGES)
@pytest.mark.parametrize("kind", [k for k in GROWN if k != "tens"])
def test_a_changed_source_elsewhere_is_right_or_refused(
    kind: str, change: str, away: tuple[str, str], tmp_path: Path
) -> None:
    values, group, cells = grown(kind, change)
    path, own = tmp_path / "away.xlsx", tmp_path / "own.xlsx"
    home = ("windows", "en-US")
    for p in (path, own):
        one_off(p, values, group, home, "middle")
    shown = right_or_refused(path, away, cells)
    if shown is None:  # the Mac names all but the ends as Windows does
        assert kind == "7 days" or (away[1] == "de-DE" and kind != "quarters")
    else:
        assert shown["Grand Total"] == refresh(own, home, cells)["Grand Total"]


def without_records(path: Path, bounds: bool = True) -> None:
    """The file saved without its cache's data; ``bounds``: or without its groups' bounds too."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    with zipfile.ZipFile(path, "w") as z:
        for name, body in parts.items():
            if "pivotCacheRecords" in name or re.search(
                r"pivotCacheDefinition\d+\.xml\.rels", name
            ):
                continue
            if name == "[Content_Types].xml":
                body = re.sub(rb"<Override [^>]*pivotCacheRecords[^>]*/>", b"", body)
            if re.search(r"pivotCacheDefinition\d+\.xml$", name):
                body, n = re.subn(rb' r:id="rId\d+"', b' saveData="0"', body, count=1)
                assert n == 1
                if not bounds:
                    body, n = re.subn(rb' (start|end)Date="[^"]*"', b"", body)
                    assert n == 2
            z.writestr(name, body)


@pytest.mark.parametrize("kind", ["months", "hours", "7 days"])
def test_a_cache_without_its_data_is_told_by_its_bounds(kind: str, tmp_path: Path) -> None:
    values, group, cells = grown(kind, "later")
    home, path = HOMES[0], tmp_path / "bare.xlsx"
    one_off(path, values, group, home, "middle")
    without_records(path)
    assert "Grand Total" in refresh(path, home, cells)
    one_off(path, values, group, home, "middle")
    without_records(path)
    with pytest.raises(xlcraft.UnsupportedError, match="If the file was saved in another region"):
        refresh(path, ("windows", "de-DE"), cells)


def test_a_cache_without_data_or_bounds_is_refused_only_for_a_loss(tmp_path: Path) -> None:
    home, path = HOMES[0], tmp_path / "bare.xlsx"
    off, amount, every = one_off(path, DATES, PivotGroup("months"), home, "middle")
    without_records(path, bounds=False)
    shown = refresh(path, home, {})
    assert off not in shown
    assert shown["Grand Total"] == every - amount
    one_off(path, [None, *DATES], PivotGroup("months"), home, "middle")
    without_records(path, bounds=False)
    with pytest.raises(xlcraft.UnsupportedError, match="If the file was saved in another region"):
        refresh(path, ("mac", "en-US"), {})


SETTINGS = [Viewer.of(platform, RegionalSettings(region)) for platform, region in HOMES]


@pytest.mark.parametrize("records", [True, False])
@pytest.mark.parametrize("stated", [True, False])
@pytest.mark.parametrize("blank", [True, False])
@pytest.mark.parametrize(
    ("by", "step"),
    [("years", 1), ("quarters", 1), ("months", 1), ("days", 1), ("days", 7), ("hours", 1),
     ("minutes", 1)],
)  # fmt: skip
def test_a_column_grouped_by_itself_tells_its_settings(
    by: Any, step: int, blank: bool, stated: bool, records: bool
) -> None:
    """Its first group names the blanks: ``(blank)``, or ``<3/1/2024 or (blank)``."""
    values = [None if blank and k == 5 else v for k, v in enumerate(DATES)]
    bounds = {"start": FROM, "end": TO} if stated else {}
    for home in SETTINGS:
        found = pivot.compute(
            {"K": values}, rows=["K"], values=[pivot.DataField("K", "count")],
            fields={"K": pivot.Field(grouping=pivot.Grouping("K", by, interval=step, **bounds))},
            shared_items={"K": list(dict.fromkeys(values))}, **home.options,
        ).groups["K"]  # fmt: skip
        assert ("(blank)" in str(found.items[0])) == blank
        group = xlio.FieldGroup(
            base=0, items=found.items,
            range=xlio.GroupRange(by, found.start, found.end, step, not stated, not stated),
        )  # fmt: skip
        field = xlio.CacheField("K", tuple(dict.fromkeys(values)), group=group)
        cache = xlio.PivotCache(1, None, (field,))
        if records:
            cache = dataclasses.replace(cache, _records=lambda: iter([(v,) for v in values]))
        told = [_pivots._own_settings(cache, 0, False, v) for v in SETTINGS]
        assert told == [v is home for v in SETTINGS]


def test_a_blank_in_a_column_excel_grouped_by_itself(tmp_path: Path) -> None:
    """Excel's own table (xlrecalc's capture ``pivot_group_kinds``), by months in the column."""
    files = archives.folder(CAPTURES / "files" / "pivot_group_kinds")
    path = tmp_path / "in_place.xlsx"
    with xlcraft.open(files / "in_place_xb.xlsx") as book:
        book["Pivot"].refresh_pivot("PT")
        slicer = book["Pivot"].add_slicer("PT", "Date", "H3")
        names = [str(x) for x in book.slicers[0].items]
        assert "(blank)" in names
        book.select_slicer_items(slicer, [x for x in names if x != "Jul"])
        before = [[c.text for c in r] for r in book["Pivot"].cells("A3:B20")]
        assert not [r for r in before if r[0] == "Jul"]
        book.save(path)
    for region in ("en-US", "de-DE"):
        with xlcraft.open(path, regional_settings=RegionalSettings(region)) as book:
            if region == "en-US":
                book["Pivot"].refresh_pivot("PT")
            else:
                with pytest.raises(xlcraft.UnsupportedError, match="'May' are in 'Mai'"):
                    book["Pivot"].refresh_pivot("PT")
            assert [[c.text for c in r] for r in book["Pivot"].cells("A3:B20")] == before
            book.save(tmp_path / "again.xlsx")


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize(
    ("home", "away", "hidden", "now"),
    [("de-DE", "en-US", "Mai", "May"), ("en-US", "de-DE", "May", "Mai")],
)
def test_a_month_hidden_in_a_column_grouped_by_itself_stays_hidden_elsewhere(
    home: str, away: str, hidden: str, now: str, platform: str, tmp_path: Path
) -> None:
    """No slicer: the date column holds its own months, with no field of months beside it."""
    files = archives.folder(CAPTURES / "files" / "pivot_group_kinds")
    path = tmp_path / "hidden.xlsx"

    def shown(book: xlcraft.Workbook) -> dict[str, str]:
        return {r[0].text: r[1].text for r in book["Pivot"].cells("A4:B20") if r[0].text}

    settings = RegionalSettings(home)
    with xlcraft.open(
        files / "in_place_xxx.xlsx", platform=platform, regional_settings=settings
    ) as book:
        book["Pivot"].refresh_pivot("PT")
        assert shown(book)[hidden] == "8"
        assert shown(book)["Grand Total"] == "1023"
        book["Pivot"].change_pivot_field("PT", "Date", hidden_items=[hidden])
        book.save(path)
    with xlio.open(path) as read:
        fields = read["Pivot"].pivot_tables[0].cache.fields
        assert [f.name for f in fields if f.group] == ["Date", "Years (Date)"]
        assert fields[0].group is not None
        assert fields[0].group.items[5] == hidden
    settings = RegionalSettings(away)
    with xlcraft.open(path, platform=platform, regional_settings=settings) as book:
        book["Pivot"].refresh_pivot("PT")
        after = shown(book)
        book.save(path)
    assert not {hidden, now} & set(after)
    assert after["Grand Total"] == "1015"
    with xlio.open(path) as read:
        field = read["Pivot"].pivot_tables[0].fields[0]
        assert [i.value for i in field.items if i.hidden] == [now]
