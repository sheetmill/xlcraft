"""A combination's axes, changed and set on a new chart, against Excel (capture chart_combo)."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import pytest
from capture.chart_change import charts

import xlcraft
from xlcraft import ChartAxis, ChartSeries

CAPTURES = Path(__file__).parent / "captures"
BASE = CAPTURES / "chart_combo_base.xlsx"
RECORDED = {"mac": "chart_combo_mac.tsv", "windows": "windows/chart_combo.tsv"}
# every recorded change: xlcraft writes each
WRITTEN: dict[str, dict[str, Any]] = {
    "second_min": {"secondary_axis": ChartAxis(min=5)},
    "second_max": {"secondary_axis": ChartAxis(max=40)},
    "second_units": {"secondary_axis": ChartAxis(major_unit=10, minor_unit=2.5)},
    "second_format": {"secondary_axis": ChartAxis(number_format="0.0")},
    "second_reversed": {"secondary_axis": ChartAxis(reversed=True)},
    "second_deleted": {"secondary_axis": ChartAxis(deleted=True)},
    "first_min": {"value_axis": ChartAxis(min=5)},
    "category_reversed": {"category_axis": ChartAxis(reversed=True)},
    "category_text": {"category_axis": ChartAxis(kind="text")},
    "gap_width": {"gap_width": 50},
    "legend_top": {"legend": "top"},
}


def _excel(platform: str) -> dict[str, str]:
    lines = (CAPTURES / RECORDED[platform]).read_text("utf-8").splitlines()[2:]
    return {line.split("\t")[0]: line.split("\t", 2)[2] for line in lines}


def _drawn(xml: str) -> str:
    """The plot area and the legend, but for what Excel's save adds whatever the change.

    The secondary category axis's ``crosses``, and each series' new ``uniqueId``.
    """
    (found,) = re.findall(r"<c:plotArea>.*</c:legend>", xml)
    return re.sub(r'uniqueId val="[^"]*"|<c:crosses val="autoZero"/>', "", found)


def test_every_recorded_change_is_written() -> None:
    assert set(_excel("mac")) == {"none", *WRITTEN}
    assert set(_excel("windows")) < set(_excel("mac"))


@pytest.mark.parametrize("platform", sorted(RECORDED))
@pytest.mark.parametrize("case", sorted(WRITTEN))
def test_a_combination_is_changed_as_excel_changes_it(
    case: str, platform: str, tmp_path: Path
) -> None:
    excel = _excel(platform)
    if case not in excel:
        pytest.skip(f"{case}: recorded on the Mac alone")
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE, platform=platform) as book:  # type: ignore[arg-type]
        book["Data"].change_chart("Combo", **WRITTEN[case])
        book.save(out)
    assert _drawn(charts(BASE)["Combo"]) == _drawn(excel["none"])
    assert _drawn(charts(out)["Combo"]) == _drawn(excel[case])
    assert _drawn(excel[case]) != _drawn(excel["none"])


@pytest.mark.parametrize("case", [c for c in sorted(WRITTEN) if c.startswith("second_")])
def test_a_new_combination_takes_its_secondary_axis(case: str, tmp_path: Path) -> None:
    """Set as the chart is made, the axis is the one a change gives, which Excel's is above."""
    drawn = []
    series = [
        ChartSeries("B2:B5", categories="A2:A5", name="=Data!B1"),
        ChartSeries("C2:C5", categories="A2:A5", name="=Data!C1", kind="line", secondary=True),
    ]
    given = WRITTEN[case]
    for at_once, changed in ((given, {}), ({}, given), ({}, {})):
        out = tmp_path / "out.xlsx"
        with xlcraft.open(BASE, platform="windows") as book:
            sheet = book["Data"]
            sheet.add_chart("F40", "column", name="New", title="Sales", series=series, **at_once)
            if changed:
                sheet.change_chart("New", **changed)
            book.save(out)
        drawn.append(_drawn(charts(out)["New"]))
    assert drawn[0] == drawn[1] != drawn[2]


def test_what_is_refused_changes_nothing() -> None:
    series = [ChartSeries("B2:B5", categories="A2:A5", name="=Data!B1")]
    with xlcraft.open(BASE) as book:
        sheet, before = book["Data"], book.charts
        for given in ({"secondary_axis": ChartAxis(log_base=10)}, {"overlap": 10},
                      {"grouping": "stacked"}):  # fmt: skip
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                sheet.change_chart("Combo", **given)
            assert caught.value.code == "chart.feature"
        line = ChartSeries("C2:C5", categories="A2:A5", kind="line", secondary=True)
        with pytest.raises(xlcraft.UnsupportedError):
            sheet.add_chart("F40", "column", series=[*series, line],
                            secondary_axis=ChartAxis(minor_gridlines=True))  # fmt: skip
        with pytest.raises(ValueError, match="secondary_axis"):
            sheet.add_chart("F40", "column", series=series, secondary_axis=ChartAxis(min=1))
        assert book.charts == before


def test_a_view_reads_the_secondary_axis() -> None:
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        sheet.change_chart("Combo", secondary_axis=ChartAxis(min=5, max=40))
        sheet.add_chart("F40", "column", "A1:C5", name="Plain")
        sheet.add_chart("F60", "scatter", "A1:C5", name="Points")
        combo, plain, points = book.charts
    assert combo.secondary_axis is not None
    assert (combo.secondary_axis.min, combo.secondary_axis.max) == (5, 40)
    assert combo.value_axis is not None
    assert combo.value_axis.min is None
    assert (plain.secondary_axis, points.secondary_axis) == (None, None)
