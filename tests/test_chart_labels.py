"""Insert > Chart's data rule where labels or names are blank (capture ``chart_label_blanks``)."""

from __future__ import annotations

import functools
from pathlib import Path

import pytest
from capture.chart_label_blanks import FIRST, SECOND, SUITES, Suite
from capture.chart_read import rows

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
# the Mac's object model gives a range with a blank corner its own direction; Select Data does not
ROUTE = {("mac", "chart_label_blanks_more", "data_rows_corner_both"),
         ("mac", "chart_label_blanks_corners", "data_wide_full"),
         ("mac", "chart_label_blanks_corners", "data_square"),
         ("mac", "chart_label_blanks_corners", "data_wide_label_first"),
         ("mac", "chart_label_blanks_corners", "data_rows_full"),
         ("mac", "chart_label_blanks_corners", "data_rows_block")}  # fmt: skip
# what Excel caches otherwise (CAPTURING.md, "Known deviations")
CACHED = {(FIRST.name, "column_empty_labels"), (FIRST.name, "scatter_empty_labels"),
          (SECOND.name, "column_two_names_grouped"),
          (SECOND.name, "scatter_two_names_grouped")}  # fmt: skip


def _series(lines: list[str]) -> set[tuple[str, ...]]:
    """The rows of a chart's series, its extensions aside."""
    cut = [tuple(line.split("\t")[2:]) for line in lines]
    return {c for c in cut if len(c) > 1 and c[0].startswith("ser") and "ext" not in c}


@functools.cache
def _recorded(suite: str, platform: str) -> dict[str, list[str]]:
    place = CAPTURES / "windows" if platform == "windows" else CAPTURES
    name = f"{suite}.tsv" if platform == "windows" else f"{suite}_mac.tsv"
    out: dict[str, list[str]] = {}
    for line in (place / name).read_text("utf-8").split("\n")[1:]:
        if line and not line.startswith(("#", "case\t")):
            case, rest = line.split("\t", 1)
            out.setdefault(case, []).append(rest)
    return out


def _references(found: set[tuple[str, ...]]) -> set[tuple[str, str, str]]:
    return {(r[0], r[1], r[-1]) for r in found if "f" in r}


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("suite", SUITES.values(), ids=lambda s: s.name)
def test_a_chart_reads_a_range_as_insert_chart_does(
    suite: Suite, platform: str, tmp_path: Path
) -> None:
    """Every range as a column and a scatter chart, caches included."""
    recorded, wrong = _recorded(suite.name, platform), []
    for case, (cells, kind) in suite.cases().items():
        out = tmp_path / "out.xlsx"
        with xlcraft.open(CAPTURES / suite.base, platform=platform) as book:  # type: ignore[arg-type]
            book["Data"].add_chart("K2", kind, cells)
            book.save(out)
        excel, ours = _series(recorded[case]), _series(rows(out))
        if (suite.name, case) in CACHED:
            assert excel != ours
            excel, ours = _references(excel), _references(ours)
            if case.endswith("empty_labels"):  # the labels' kind of reference aside
                assert {r[2] for r in excel} == {r[2] for r in ours}
                continue
        if excel != ours:
            wrong.append(case)
    assert not wrong
    assert set(recorded) == {*suite.cases(), *suite.given()}


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("suite", SUITES.values(), ids=lambda s: s.name)
def test_a_chart_given_a_range_keeps_its_direction(
    suite: Suite, platform: str, tmp_path: Path
) -> None:
    recorded, wrong = _recorded(suite.name, platform), set()
    for case, (base, cells) in suite.given().items():
        out = tmp_path / "out.xlsx"
        with xlcraft.open(CAPTURES / base, platform=platform) as book:  # type: ignore[arg-type]
            book["Held"].set_chart_data("Chart", f"Data!{cells}")
            book.save(out)
        excel, ours = _series(recorded[case]), _series(rows(out))
        if (suite.name, case) == (SECOND.name, "data_rows_corner_both"):  # a blank outer name
            excel, ours = _references(excel), _references(ours)
        if excel != ours:
            wrong.add((platform, suite.name, case))
    assert wrong == {r for r in ROUTE if r[:2] == (platform, suite.name)}


def test_a_blank_label_is_a_label_without_a_text(tmp_path: Path) -> None:
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [["Region", "Sales"], ["North", 1], [None, 2], ["East", 3]])
        sheet.add_chart("D2", "column", "A1:B4")
        (chart,) = book.charts
        (series,) = chart.series
        assert (series.categories, series.values) == ("Sheet1!$A$2:$A$4", "Sheet1!$B$2:$B$4")
        assert series.cached_categories == ("North", None, "East")
        sheet.enter("A4", "")  # the last label blank: the labels are a series, as in Excel
        sheet.add_chart("D20", "column", "A1:B4")
        assert [s.values for s in book.charts[1].series] == [
            "Sheet1!$A$2:$A$4", "Sheet1!$B$2:$B$4",
        ]  # fmt: skip
        book.save(tmp_path / "out.xlsx")
