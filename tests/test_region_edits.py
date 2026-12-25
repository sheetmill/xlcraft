"""Edits under Germany's regional settings against Excel's (capture ``region_edits``).

Each case's edits are made on the capture's base, saved, and read as the capture reads Excel's copy.
"""

from __future__ import annotations

import contextlib
import datetime as dt
import io
from pathlib import Path
from typing import Any

import pytest
import xlio
from capture.region_edits import BASE, CASES, HELD, LIST, held
from xlformat import RegionalSettings

import xlcraft
from xlcraft import _chart_caches, _filter, filters
from xlcraft._viewer import Viewer

CAPTURES = Path(__file__).parent / "captures"
PATHS = {"windows": CAPTURES / "windows/region_edits.tsv", "mac": CAPTURES / "region_edits_mac.tsv"}
GERMANY = RegionalSettings("de-DE")
LISTED = f"A1:E{len(LIST) + 1}"
Row = list[str]


def recorded(platform: str) -> dict[str, list[Row]]:
    out: dict[str, list[Row]] = {}
    for line in PATHS[platform].read_text(encoding="utf-8").split("\n"):
        row = line.split("\t")
        if not line.startswith("#") and row[0] in CASES:
            out.setdefault(row[0], []).append(row[1:])
    return out


RECORDED = {platform: recorded(platform) for platform in PATHS}
STOPPED = (
    "replace_comma"  # a formula the replacement breaks: Excel stops there, xlcraft refuses all
)
MADE = [
    c for c in CASES if c != STOPPED and CASES[c][0][0] not in ("filter", "filter_box", "reapply")
]
UNTOUCHED = {  # the pivot table a case leaves alone, which Excel fits again as it saves
    "Months!": ("group_months", "group_years", "group_days", "refresh"),
    "Pivot!": ("refresh_months",),
}


# what xlio reads otherwise than Excel: an amount or a time typed over a date format of the
# file's own, which Excel keeps, and an amount over a percentage, which Excel leaves a text
XLIO = {f"Typed!{cell}" for cell in ("G2", "G3", "G9", "I2", "I3")}


def open_base(platform: str) -> xlcraft.Workbook:
    now = dt.datetime(2026, 12, 25, 9)
    return xlcraft.open(BASE, platform=platform, regional_settings=GERMANY, now=now)


def make(book: xlcraft.Workbook, act: tuple[Any, ...]) -> None:
    kind = act[0]
    sheet, _, cells = str(act[1]).partition("!")
    if kind == "type":
        with contextlib.suppress(xlcraft.RefusedError):  # as Excel's box refuses it
            book[sheet].enter(cells, act[2])
    elif kind == "autofit":
        book[sheet].autofit_columns(act[2])
    elif kind == "sort":
        book["List"].sort_range(LISTED, [act[1]], header=True)
    elif kind == "replace":
        book[sheet].replace_all(act[2], act[3], range=cells)
    elif kind == "write":
        book[sheet].set(cells, act[2])
    elif kind == "refresh":
        book[sheet].refresh_pivot(act[2])
    elif kind == "drill":
        book[sheet].show_details(cells)
    else:
        assert kind == "group"
        by: Any = {(4,): "months", (4, 6): ("years", "months"), (3,): "days"}[act[3]]
        group = xlcraft.PivotGroup(by, step=7 if by == "days" else None)
        book[sheet].change_pivot_field("PT", "Date", group=group)


def comparable(rows: list[Row], case: str, viewer: Viewer) -> set[tuple[str, ...]]:
    """The rows without what Excel numbers anew or writes for cells no edit concerns."""
    out = set()
    for row in rows:
        what, where = row[0], row[1]
        if what.startswith("step") or what in ("part", "dxfs", "chart"):
            continue
        if where in XLIO:
            continue
        if any(where.startswith(s) and case in cases for s, cases in UNTOUCHED.items()):
            continue
        if what in ("cell", "detail"):
            number, code = row[4], row[5].replace("\\", "")
            own = viewer.builtin_id(code)  # as Excel takes a file's code when it opens it
            if own is not None:
                number, code = str(own), ""
            elif code:
                number = "its own"
            row = [*row[:2], row[2], row[3], number, code]
        out.add(tuple(row))
    return out


@pytest.mark.parametrize("platform", PATHS)
@pytest.mark.parametrize("case", MADE)
def test_an_edit_leaves_what_excel_leaves(case: str, platform: str, tmp_path: Path) -> None:
    viewer = Viewer.of(platform, GERMANY)
    path = tmp_path / "made.xlsx"
    with open_base(platform) as book:
        for act in CASES[case]:
            make(book, act)
        book.save(path)
    ours = comparable([line.split("\t")[1:] for line in held(case, path)], case, viewer)
    excel = comparable(RECORDED[platform][case], case, viewer)
    assert sorted(ours - excel) == sorted(excel - ours) == []


@pytest.mark.parametrize("platform", PATHS)
def test_a_replacement_that_breaks_a_formula_changes_nothing(platform: str) -> None:
    with open_base(platform) as book:
        with pytest.raises(xlcraft.RefusedError) as caught:
            make(book, CASES[STOPPED][0])
        assert caught.value.code == "replace.formula"
        assert "=A1*1.5+SUM(A1;A2)" in str(caught.value)  # as the formula bar would show it
        assert book["Bar"].value("A1") == 1.5


# caches whose code the job's own calls to Excel, made in English, left misread (``#.##000`` for
# ``#,##0.00``): ``region_open``, where a person's keys enter the cells again, has them right
MISREAD = {
    ("windows", "xl/charts/chart2.xml", "val"),
    ("windows", "xl/charts/chart4.xml", "val"),
    ("windows", "xl/charts/chart4.xml", "cat"),
}


@pytest.mark.parametrize("platform", PATHS)
def test_chart_caches_hold_what_excel_writes(platform: str, tmp_path: Path) -> None:
    """Every reference of the charts: the format of its cache, and its points."""
    path = tmp_path / "made.xlsx"
    with open_base(platform) as book:
        make(book, CASES["chart"][0])
        book.save(path)
    cells = _chart_caches.Cells(path.read_bytes(), None, Viewer.of(platform, GERMANY))
    sources: dict[tuple[str, ...], dict[str, Row]] = {}
    for row in RECORDED[platform]["chart"]:
        if row[1].startswith("xl/charts/") and row[3] == "ser0" and row[4] in ("cat", "val"):
            sources.setdefault((row[1], row[4]), {})[row[5]] = row[6:]
    assert len(sources) == 12
    for source, found in sources.items():
        reference = found["numRef"][1]
        data = xlio.ChartData("", "numRef")
        made = _chart_caches.compute(data, reference, cells, visible_only=True)
        assert isinstance(made, xlio.NumCache), source
        if (platform, *source) not in MISREAD:
            assert f"formatCode={made.format_code}" == found["numCache"][0], source
        points = " ".join(f"{p.idx}={p.text}" for p in made.points)
        assert points == found["pts"][0], source


@pytest.mark.parametrize("platform", PATHS)
@pytest.mark.parametrize("name", HELD)
def test_a_filter_the_file_holds_hides_what_excel_hides(name: str, platform: str) -> None:
    (hidden,) = [r[3] for r in RECORDED[platform]["held"] if r[:3] == ["filter", name, "hidden"]]
    column = HELD[name][0]
    with xlio.open(io.BytesIO(BASE.read_bytes())) as read:
        record = read[name].autofilter
    assert record is not None
    with open_base(platform) as book:
        sheet = book[name]
        ctx, _ = sheet._filter_context()
        entries = sheet._filter_entries(2, len(LIST) + 1, column, False)
        kept = _filter.keeps(record.columns[0], entries, ctx)
    ours = ",".join(str(r) for r, keep in enumerate(kept, 2) if not keep) or "-"
    assert ours == hidden


Given = tuple[str, filters.Criterion]
# what a person gives the Custom AutoFilter box, or a script the object model, as xlcraft takes it
BOX: dict[str, Given] = {
    "box_gt": ("C", filters.Compare("greater_than", "2,5")),
    "box_gt_point": ("C", filters.Compare("greater_than", "2.5")),
    "box_eq": ("C", filters.Compare("equal", "1,5")),
    "box_eq_shown": ("D", filters.Compare("equal", "1.234,50")),
    "box_eq_plain": ("D", filters.Compare("equal", "1234,5")),
    "box_date_eq": ("B", filters.Compare("equal", "1.2.2026")),
    "box_text": ("A", filters.Compare("begins_with", "Ä")),
}
OBJECT_MODEL: dict[str, Given] = {
    "om_gt": ("C", filters.Compare("greater_than", 2.5)),
    "om_eq_comma": ("C", filters.Compare("equal", 1.5)),
    "om_date": ("B", filters.Compare("greater_than", "1.2.2026")),
    "om_values": ("C", filters.Values([1.5, 3])),
    "om_values_shown": ("D", filters.Values(["1.234,50"])),
}


@pytest.mark.parametrize("case", [*BOX, *OBJECT_MODEL])
def test_a_filter_is_saved_as_excel_saves_it(case: str, tmp_path: Path) -> None:
    """In Windows; the Mac's object model reads its texts by the region, as the box does."""
    column, criterion = {**BOX, **OBJECT_MODEL}[case]
    path = tmp_path / "filtered.xlsx"
    with open_base("windows") as book:
        book["List"].add_autofilter(LISTED)
        book["List"].filter_column(column, criterion)
        book.save(path)
    ours = [r.split("\t")[1:] for r in held(case, path)]
    excel = [r for r in RECORDED["windows"][case] if r[0] == "filter"]
    assert ours == excel


def test_the_mac_s_object_model_reads_a_filter_by_the_region(tmp_path: Path) -> None:
    path = tmp_path / "filtered.xlsx"
    with open_base("mac") as book:
        book["List"].add_autofilter(LISTED)
        book["List"].filter_column("C", filters.Compare("greater_than", "2.5"))
        book.save(path)
    ours = [r.split("\t")[1:] for r in held("om_gt", path)]
    assert ours == [r for r in RECORDED["mac"]["om_gt"] if r[0] == "filter"]
