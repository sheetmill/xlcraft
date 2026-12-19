"""Trendlines and error bars on a combination's series, against Excel (``chart_combo_fitted``)."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import pytest
from capture.chart_change import charts

import xlcraft
from xlcraft import ChartSeries, ErrorBars, Trendline

CAPTURES = Path(__file__).parent / "captures"
BASE = CAPTURES / "chart_combo_fitted_base.xlsx"
RECORDED = {"mac": "chart_combo_fitted_mac.tsv", "windows": "windows/chart_combo_fitted.tsv"}
_TREND, _ERROR = {"trendlines": [Trendline()]}, {"y_error_bars": ErrorBars()}
# case: what the column series and the line series are given
CASES: dict[str, tuple[dict[str, Any], dict[str, Any]]] = {
    "line_trend": ({}, _TREND),
    "line_polynomial": (
        {}, {"trendlines": [Trendline("polynomial", equation=True, r_squared=True)]},
    ),
    "line_error": ({}, _ERROR),
    "line_percent": ({}, {"y_error_bars": ErrorBars("percent", value=10)}),
    "line_both": ({}, {**_TREND, **_ERROR}),
    "column_trend": (_TREND, {}),
    "both_error": (_ERROR, _ERROR),
}  # fmt: skip


def _excel(platform: str) -> dict[str, str]:
    lines = (CAPTURES / RECORDED[platform]).read_text("utf-8").splitlines()[2:]
    return {line.split("\t")[0]: line.split("\t", 2)[2] for line in lines}


def _drawn(xml: str) -> str:
    """The plot area and the legend, but for what Excel's save adds whatever the change."""
    (found,) = re.findall(r"<c:plotArea>.*</c:legend>", xml)
    return re.sub(r'uniqueId val="[^"]*"|<c:crosses val="autoZero"/>', "", found)


def _fitted(series: str) -> list[str]:
    """The trendlines and error bars of a series, whole."""
    return re.findall(r"<c:trendline>.*?</c:trendline>|<c:errBars>.*?</c:errBars>", series)


def test_every_recorded_case_is_written() -> None:
    wanted = {f"{c}_{case}" for c in ("first", "second") for case in ("none", *CASES)}
    assert set(_excel("mac")) == wanted
    windows = {c for c in _excel("windows") if not c.startswith("inserted_")}
    assert windows < wanted
    cases = {c.partition("_")[2] for c in windows}
    assert set(_excel("windows")) - windows == {
        f"inserted_{c}_{case}" for c in ("first", "second") for case in cases
    }


@pytest.mark.parametrize("secondary", [False, True])
@pytest.mark.parametrize("case", ["line_trend", "column_trend", "both_error"])
def test_a_new_combination_s_have_the_look_insert_combo_s_get(
    case: str, secondary: bool, tmp_path: Path
) -> None:
    """Excel's chart has a style part; the look is written into ours, which has none."""
    excel = _excel("windows")[f"inserted_{'second' if secondary else 'first'}_{case}"]
    column, line = CASES[case]
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE, platform="windows") as book:
        book["Data"].add_chart("F40", "column", name="New", series=[
            ChartSeries("B2:B6", categories="A2:A6", name="=Data!B1", **column),
            ChartSeries("C2:C6", categories="A2:A6", name="=Data!C1", kind="line",
                        secondary=secondary, **line),
        ])  # fmt: skip
        book.save(out)
    ours, theirs = (
        [_fitted(s) for s in re.findall(r"<c:ser>.*?</c:ser>", xml)]
        for xml in (charts(out)["New"], excel)
    )
    assert ours == theirs
    assert [bool(s) for s in ours] == [bool(column), bool(line)]


@pytest.mark.parametrize("platform", sorted(RECORDED))
@pytest.mark.parametrize("chart", ["First", "Second"])
@pytest.mark.parametrize("case", sorted(CASES))
def test_a_combination_s_series_is_fitted_as_excel_fits_it(
    case: str, chart: str, platform: str, tmp_path: Path
) -> None:
    """By a change, and at once on a new chart like the base's."""
    excel = _excel(platform)
    if f"{chart.lower()}_{case}" not in excel:
        pytest.skip(f"{case}: recorded on the Mac alone")
    wanted = _drawn(excel[f"{chart.lower()}_{case}"])
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE, platform=platform) as book:  # type: ignore[arg-type]
        for position, given in enumerate(CASES[case], start=1):
            if given:
                book["Data"].change_chart_series(chart, position, **given)
        book.save(out)
    assert _drawn(charts(out)[chart]) == wanted != _drawn(excel[f"{chart.lower()}_none"])


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("secondary", [False, True])
@pytest.mark.parametrize("grouping", [None, "stacked"])
def test_a_new_combination_takes_them_at_once(
    grouping: str | None, secondary: bool, platform: str, tmp_path: Path
) -> None:
    """The same chart as one made plain and then changed, whatever the order of its series.

    But for the look of what is added: a chart of the sheet's without a style part gives none.
    """
    for case, (column, line) in CASES.items():
        if grouping and "trendlines" in column:
            continue
        drawn = []
        for at_once in (True, False):
            lines = line if at_once else {}
            columns = column if at_once else {}
            series = [
                ChartSeries("C2:C6", name="=Data!C1", kind="line", secondary=secondary, **lines),
                ChartSeries("B2:B6", name="=Data!B1", **columns),
                ChartSeries("B2:B6", name="Again", kind="line", **lines),
            ]
            out = tmp_path / "out.xlsx"
            with xlcraft.open(BASE, platform=platform) as book:  # type: ignore[arg-type]
                sheet = book["Data"]
                sheet.add_chart("F40", "column", name="New", grouping=grouping, series=series)
                (made,) = (c for c in book.charts if c.name == "New")
                for one in made.series if not at_once else ():
                    given = line if one.kind == "line" else column
                    if given:
                        sheet.change_chart_series("New", one.position, **given)
                book.save(out)
            added = _drawn(charts(out)["New"])
            for one in _fitted(added):
                bare = re.sub(r"<c:(spPr|txPr)>.*?</c:\1>", "", one)
                added = added.replace(one, bare)
            drawn.append(added)
        assert drawn[0] == drawn[1], case
        assert drawn[0].count("<c:trendline>") == 2 * len(line.get("trendlines", ())) + len(
            column.get("trendlines", ())
        )
