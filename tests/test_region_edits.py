"""Edits under Germany's, Spain's and Mexico's regional settings against Excel's.

Captures ``region_edits``, ``region_edits_es`` and ``region_edits_mx``, and ``region_more``
of further cases in Spain.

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
from capture.region_edits import MORE, SUITES, Suite, held
from xlformat import RegionalSettings

import xlcraft
from xlcraft import _chart_caches, _filter, filters
from xlcraft._viewer import Viewer

CAPTURES = Path(__file__).parent / "captures"
PLATFORMS = ("windows", "mac")
Row = list[str]


def recorded(suite: Suite, platform: str) -> dict[str, list[Row]]:
    path = CAPTURES / f"{suite.name}_mac.tsv"
    if platform == "windows":
        path = CAPTURES / "windows" / f"{suite.name}.tsv"
    out: dict[str, list[Row]] = {}
    for line in path.read_text(encoding="utf-8").split("\n"):
        row = line.split("\t")
        if not line.startswith("#") and row[0] in suite.cases:
            out.setdefault(row[0], []).append(row[1:])
    return out


RECORDED = {(name, p): recorded(suite, p) for name, suite in SUITES.items() for p in PLATFORMS}
STOPPED = (
    "replace_comma"  # a formula the replacement breaks: Excel stops there, xlcraft refuses all
)
# what Excel does otherwise, by suite, case and platform (CAPTURING.md, "Known deviations")
DIFFERS = {
    ("region_edits_es", "checked", "mac"): "a list's item 1.5, which Spain reads as a text",
    ("region_edits_es", "fit", "mac"): "the narrow space in p. m. is a pixel wider",
    ("region_edits_mx", STOPPED, "windows"): "A1.A2 is a field of a data type",
    ("region_edits_mx", STOPPED, "mac"): "A1.A2 is a field of a data type",
    ("region_edits_es", "box_gt_point", "windows"): "a text saved in the form of a number",
    ("region_edits_es", "om_gt", "mac"): "a text saved in the form of a number",
}


def cases(found: list[tuple[str, str, str]]) -> list[Any]:
    """The tests' parameters, a case Excel does otherwise expected to fail."""
    return [
        pytest.param(
            *x, marks=pytest.mark.xfail(reason=DIFFERS[x], strict=True) if x in DIFFERS else ()
        )
        for x in found
    ]


MADE = cases(
    [
        (name, case, platform)
        for name, suite in SUITES.items()
        for case, acts in suite.cases.items()
        for platform in PLATFORMS
        if (case != STOPPED or name == "region_edits_mx")
        and acts[0][0] not in ("filter", "filter_box", "reapply")
    ]
)
UNTOUCHED = {  # the pivot table a case leaves alone, which Excel fits again as it saves
    "Months!": ("group_months", "group_years", "group_days", "refresh"),
    "Pivot!": ("refresh_months",),
}


def viewer_of(suite: Suite, platform: str) -> Viewer:
    return Viewer.of(platform, RegionalSettings(suite.region))


def open_base(suite: Suite, platform: str) -> xlcraft.Workbook:
    now = dt.datetime(2026, 12, 25, 9)
    settings = RegionalSettings(suite.region)
    return xlcraft.open(suite.base, platform=platform, regional_settings=settings, now=now)


def make(suite: Suite, book: xlcraft.Workbook, act: tuple[Any, ...]) -> None:
    kind = act[0]
    sheet, _, cells = str(act[1]).partition("!")
    if kind == "type":
        with contextlib.suppress(xlcraft.RefusedError):  # as Excel's box refuses it
            book[sheet].enter(cells, act[2])
    elif kind == "autofit":
        book[sheet].autofit_columns(act[2])
    elif kind == "sort":
        book["List"].sort_range(suite.area, [act[1]], header=True)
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


def made(suite: Suite, case: str, platform: str, path: Path) -> list[Row]:
    """The rows of ``case`` as xlcraft makes it."""
    with open_base(suite, platform) as book:
        for act in suite.cases[case]:
            make(suite, book, act)
        book.save(path)
    return [line.split("\t")[1:] for line in held(case, path, suite)]


@pytest.mark.parametrize(("name", "case", "platform"), MADE)
def test_an_edit_leaves_what_excel_leaves(
    name: str, case: str, platform: str, tmp_path: Path
) -> None:
    suite = SUITES[name]
    viewer = viewer_of(suite, platform)
    ours = comparable(made(suite, case, platform, tmp_path / "made.xlsx"), case, viewer)
    excel = comparable(RECORDED[name, platform][case], case, viewer)
    assert sorted(ours - excel) == sorted(excel - ours) == []


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("name", ["region_edits", "region_edits_es"])
def test_a_replacement_that_breaks_a_formula_changes_nothing(name: str, platform: str) -> None:
    suite = SUITES[name]
    with open_base(suite, platform) as book:
        with pytest.raises(xlcraft.RefusedError) as caught:
            make(suite, book, suite.cases[STOPPED][0])
        assert caught.value.code == "replace.formula"
        assert "=A1*1.5+SUM(A1;A2)" in str(caught.value)  # as the formula bar would show it
        assert book["Bar"].value("A1") == 1.5


# caches whose code the job's own calls to Excel, made in English, left misread (``#.##000`` for
# ``#,##0.00``): ``region_open``, where a person's keys enter the cells again, has them right
MISREAD = {
    ("region_edits", "windows", "xl/charts/chart2.xml", "val"),
    ("region_edits", "windows", "xl/charts/chart4.xml", "val"),
    ("region_edits", "windows", "xl/charts/chart4.xml", "cat"),
    ("region_edits_es", "windows", "xl/charts/chart2.xml", "cat"),  # mmm\\ \\y\\y: a year is ``a``
    ("region_edits_es", "windows", "xl/charts/chart2.xml", "val"),
    ("region_edits_es", "windows", "xl/charts/chart4.xml", "val"),
    ("region_edits_mx", "windows", "xl/charts/chart2.xml", "cat"),
}


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("name", SUITES)
def test_chart_caches_hold_what_excel_writes(name: str, platform: str, tmp_path: Path) -> None:
    """Every reference of the charts: the format of its cache, and its points."""
    path = tmp_path / "made.xlsx"
    suite = SUITES[name]
    made(suite, "chart", platform, path)
    cells = _chart_caches.Cells(path.read_bytes(), None, viewer_of(suite, platform))
    sources: dict[tuple[str, ...], dict[str, Row]] = {}
    for row in RECORDED[name, platform]["chart"]:
        if row[1].startswith("xl/charts/") and row[3] == "ser0" and row[4] in ("cat", "val"):
            sources.setdefault((row[1], row[4]), {})[row[5]] = row[6:]
    assert len(sources) == 12
    for source, found in sources.items():
        reference = found["numRef"][1]
        data = xlio.ChartData("", "numRef")
        cache = _chart_caches.compute(data, reference, cells, visible_only=True)
        assert isinstance(cache, xlio.NumCache), source
        if (name, platform, *source) not in MISREAD:
            assert f"formatCode={cache.format_code}" == found["numCache"][0], source
        points = " ".join(f"{p.idx}={p.text}" for p in cache.points)
        assert points == found["pts"][0], source


def hidden(suite: Suite, name: str, platform: str) -> str:
    """The rows a filter the base holds hides, as xlcraft reapplies it."""
    column = suite.held[name][0]
    with xlio.open(io.BytesIO(suite.base.read_bytes())) as read:
        record = read[name].autofilter
    assert record is not None
    with open_base(suite, platform) as book:
        sheet = book[name]
        ctx, _ = sheet._filter_context()
        entries = sheet._filter_entries(2, len(suite.listed) + 1, column, False)
        kept = _filter.keeps(record.columns[0], entries, ctx)
    return ",".join(str(r) for r, keep in enumerate(kept, 2) if not keep) or "-"


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize(("name", "case"), [(n, c) for n, s in SUITES.items() for c in s.held])
def test_a_filter_the_file_holds_hides_what_excel_hides(
    name: str, case: str, platform: str
) -> None:
    rows = RECORDED[name, platform]["held"]
    (excel,) = [r[3] for r in rows if r[:3] == ["filter", case, "hidden"]]
    assert hidden(SUITES[name], case, platform) == excel


# the Custom AutoFilter box's comparisons by the keys that choose them
KEYS = {"G": "greater_than", "E": "equal", "N": "not_equal", "I": "begins_with"}


def given(suite: Suite, case: str) -> tuple[str, filters.Criterion]:
    """What a person gives the box, or a script the object model, as xlcraft takes it.

    The object model reads its texts in en-US, "equals" and lists apart, which are texts shown.
    """
    act = suite.cases[case][0]
    column = "ABCDE"[act[1] - 1]
    if act[0] == "filter_box":
        return column, filters.Compare(KEYS[act[2][0]], act[2][1])
    if case == "om_date":
        day = "1.2.2026" if suite.region == "de-DE" else "1/2/2026"
        return column, filters.Compare("greater_than", day)
    shown = suite.cases["om_values_shown"][0][3]
    return column, {
        "om_gt": filters.Compare("greater_than", 2.5),
        "om_eq_comma": filters.Compare("equal", 1.5),
        "om_values": filters.Values([1.5, 3]),
        "om_values_shown": filters.Values(shown),
    }[case]


def filtered(suite: Suite, case: str, platform: str, path: Path) -> list[Row]:
    column, criterion = given(suite, case)
    with open_base(suite, platform) as book:
        book["List"].add_autofilter(suite.area)
        book["List"].filter_column(column, criterion)
        book.save(path)
    return [r.split("\t")[1:] for r in held(case, path, suite)]


GIVEN = cases(
    [
        (name, case, "windows")
        for name, suite in SUITES.items()
        for case, acts in suite.cases.items()
        if acts[0][0] in ("filter", "filter_box") and case not in ("om_eq", "box_date_after")
    ]
)


@pytest.mark.parametrize(("name", "case", "platform"), GIVEN)
def test_a_filter_is_saved_as_excel_saves_it(
    name: str, case: str, platform: str, tmp_path: Path
) -> None:
    """In Windows; the Mac's object model reads its texts by the region, as the box does."""
    ours = filtered(SUITES[name], case, platform, tmp_path / "filtered.xlsx")
    assert ours == [r for r in RECORDED[name, platform][case] if r[0] == "filter"]


@pytest.mark.parametrize(
    ("name", "case", "platform"), cases([(name, "om_gt", "mac") for name in SUITES])
)
def test_the_mac_s_object_model_reads_a_filter_by_the_region(
    name: str, case: str, platform: str, tmp_path: Path
) -> None:
    suite = SUITES[name]
    path = tmp_path / "filtered.xlsx"
    with open_base(suite, platform) as book:
        book["List"].add_autofilter(suite.area)
        book["List"].filter_column("C", filters.Compare("greater_than", "2.5"))
        book.save(path)
    ours = [r.split("\t")[1:] for r in held(case, path, suite)]
    assert ours == [r for r in RECORDED[name, platform][case] if r[0] == "filter"]


# what the packages xlcraft computes with do otherwise (CAPTURING.md, "Known deviations")
WAITS = {
    "table_formula": "a cell a calculated column makes takes the format of the one before it",
}
OWN_CACHE = ("label_gtcomma",)  # the other tables share one, which holds names with ñ
LEFT = [
    pytest.param(c, p, marks=pytest.mark.xfail(reason=WAITS[c], strict=True) if c in WAITS else ())
    for c in MORE.cases
    for p in PLATFORMS
    if c != "slicer_months" and (p == "windows" or not c.startswith("label") or c in OWN_CACHE)
]


def _cells(rows: list[Row], viewer: Viewer, sheet: str) -> set[tuple[str, ...]]:
    return {r for r in comparable(rows, "", viewer) if r[1].startswith(f"{sheet}!")}


@pytest.mark.parametrize(("case", "platform"), LEFT)
def test_label_filters_and_tables_follow_the_region(
    case: str, platform: str, tmp_path: Path
) -> None:
    """Capture ``region_more``: the pivot table refreshed, or the table typed into."""
    viewer = viewer_of(MORE, platform)
    sheet = str(MORE.cases[case][0][1]).partition("!")[0]
    path = tmp_path / "made.xlsx"
    with open_base(MORE, platform) as book:
        book.delete_slicer(book.slicers[0].name)  # its table, of the same cache, is refused
        for act in MORE.cases[case]:
            make(MORE, book, act)
        book.save(path)
    ours = _cells([x.split("\t")[1:] for x in held(case, path, MORE)], viewer, sheet)
    excel = _cells(recorded(MORE, platform)[case], viewer, sheet)
    assert excel
    assert sorted(ours - excel) == sorted(excel - ours) == []


@pytest.mark.parametrize("platform", PLATFORMS)
def test_a_slicer_s_months_named_anew_are_refused(platform: str) -> None:
    """Excel keeps January and May chosen as ``ene`` and ``may``: none may be lost silently."""
    excel = _cells(recorded(MORE, platform)["slicer_months"], viewer_of(MORE, platform), "Sliced")
    assert {r[2] for r in excel} >= {"'ene'", "'may'"}
    with open_base(MORE, platform) as book:
        before = [c.text for r in book["Sliced"].cells("A3:B6") for c in r]
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            book["Sliced"].refresh_pivot("Sliced")
        assert caught.value.code == "pivot.slicer"
        assert "'Jan' of 'Months (Date)', which is 'ene'" in str(caught.value)
        assert [c.text for r in book["Sliced"].cells("A3:B6") for c in r] == before


def test_names_a_label_filter_cannot_order_on_the_mac_are_refused() -> None:
    """The place of ``ñ`` in Excel for Mac's label comparisons is not known to xlrecalc."""
    with open_base(MORE, "mac") as book:
        book.delete_slicer(book.slicers[0].name)
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            book["GtName"].refresh_pivot("GtName")
        assert caught.value.code == "pivot.filter"


@pytest.mark.parametrize("platform", PLATFORMS)
def test_the_settings_a_file_was_saved_under_keep_its_slicer_s_months(
    platform: str, tmp_path: Path
) -> None:
    """The way out the refusal names: a file saved in Germany, ``Jan`` and ``Mai`` chosen."""
    germany = RegionalSettings("de-DE")
    path = tmp_path / "germany.xlsx"
    with xlcraft.new(platform=platform, regional_settings=germany) as book:
        days = [[dt.date(2026, m, 5), m] for m in range(1, 13)]
        book["Sheet1"].set_values("A1", [["Day", "Amount"], *days])
        months = xlcraft.PivotField("Day", group=xlcraft.PivotGroup("months"))
        sheet = book.create_sheet("P")
        sheet.add_pivot_table(
            "Sheet1!A1:B13", "A3", rows=[months], values=[("Amount", "sum")], name="T"
        )
        slicer = sheet.add_slicer("T", "Months (Day)", "E3")
        book.select_slicer_items(slicer, ["Jan", "Mai"])
        book.save(path)
    with (
        xlcraft.open(path, platform=platform) as book,
        pytest.raises(xlcraft.UnsupportedError, match=r"'Mai' of .* which is 'May'"),
    ):
        book["P"].refresh_pivot("T")
    with xlcraft.open(path, platform=platform, regional_settings=germany) as book:
        book["Sheet1"].set("B6", 50)
        book["P"].refresh_pivot("T")
        shown = [[c.text for c in r] for r in book["P"].cells("A4:B6")]
        assert shown == [["Jan", "1"], ["Mai", "50"], ["Grand Total", "51"]]


def test_every_difference_expected_here_is_documented() -> None:
    """Each case the region suites expect to fail is named under CAPTURING.md's deviations."""
    from tests.test_region_labels import DIFFERS as LABELS

    text = (Path(__file__).parents[1] / "CAPTURING.md").read_text(encoding="utf-8")
    listed = text[text.index("## Known deviations") :]
    cases = {case for _, case, _ in DIFFERS} | {case for case, _ in LABELS} | {*WAITS}
    assert not [case for case in cases if f"`{case}`" not in listed]
