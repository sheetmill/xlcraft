"""Workbook.charts: each chart read in the API's words, and reported where an edit reaches one
outside the model."""

from __future__ import annotations

import zipfile
from pathlib import Path

import xlio

import xlcraft
from xlcraft import _chart_view

CAPTURES = Path(__file__).parent / "captures"
# Excel's save of a workbook with charts on S, Other and a chart sheet CS
STRUCTURE = CAPTURES / "windows" / "chart_structure_excel.xlsx"
PIVOT = CAPTURES / "windows" / "pivot_chart_refresh_excel.xlsx"


def test_each_chart_is_read_with_its_place_kind_and_series():
    with xlcraft.open(STRUCTURE) as book:
        charts = book.charts
    assert [(c.sheet, c.name, c.anchor, c.position) for c in charts] == [
        ("S", "Chart 1", "F12:N26", 1),
        ("S", "Chart 2", "F28:N42", 2),
        ("S", "Chart 3", "P12:X26", 3),
        ("S", "Chart 4", "P28:X42", 4),
        ("Other", "Chart 1", "D1:L15", 1),
        ("Other", "Chart 2", "D17:L31", 2),
        ("CS", None, None, 1),
    ]
    assert [(c.kind, c.grouping) for c in charts] == [
        ("line", "standard"), ("column", "clustered"), ("scatter", None), ("line", "standard"),
        ("line", "standard"), ("line", "standard"), ("column", "clustered"),
    ]  # fmt: skip
    assert all(c.modelled and c.reasons == () for c in charts)
    line = charts[0]
    assert line.title == "S!$B$1"
    assert line.legend == "right"
    first = line.series[0]
    assert (first.position, first.kind, first.secondary) == (1, "line", False)
    assert (first.name, first.values, first.categories, first.x_values) == (
        "S!$B$1", "S!$B$2:$B$10", "S!$A$2:$A$10", None,
    )  # fmt: skip
    assert len(first.cached_values) == 9
    assert line.value_axis is not None
    assert line.category_axis is not None
    assert (line.x_axis, line.y_axis) == (None, None)
    scatter = charts[2]
    assert (scatter.category_axis, scatter.value_axis) == (None, None)
    assert scatter.x_axis is not None
    assert scatter.y_axis is not None
    s = scatter.series[0]
    assert (s.values, s.x_values, s.categories) == ("S!$D$2:$D$10", "S!$B$2:$B$10", None)
    assert s.cached_values == (1.0, 4.0, 9.0, 16.0, 25.0, 36.0, 49.0, 64.0, 81.0)
    assert s.cached_categories == tuple(float(n) for n in range(1, 10))


def test_a_pivot_chart_names_its_table_and_is_outside_the_model():
    with xlcraft.open(PIVOT) as book:
        charts = book.charts
    assert [(c.sheet, c.pivot_table, c.reasons) for c in charts] == [
        ("P", "P!PT", ("pivot_chart",)),
        ("G", "P!PT", ("pivot_chart",)),
    ]
    series = charts[0].series[0]
    assert (series.cached_name, series.cached_values) == ("Total", (210.0, 150.0, 180.0, 240.0))
    assert series.cached_categories == ("East", "North", "South", "West")


def _with_drop_lines(path: Path) -> None:
    with zipfile.ZipFile(STRUCTURE) as z:
        parts = {i.filename: z.read(i) for i in z.infolist()}
    chart = parts["xl/charts/chart1.xml"].decode()
    assert chart.count("</c:tx><c:spPr>") >= 1
    chart = chart.replace(
        "</c:tx><c:spPr>",
        "</c:tx><c:dropLines/><c:spPr>",
        1,
    )  # drop lines are not in this place in the schema, but the model does not read it
    parts["xl/charts/chart1.xml"] = chart.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def test_a_feature_outside_the_base_is_named(tmp_path):
    base = tmp_path / "base.xlsx"
    _with_drop_lines(base)
    with xlcraft.open(base) as book:
        first = book.charts[0]
    assert (first.modelled, first.reasons) == (False, ("feature:drop_lines",))


def test_a_chart_outside_the_model_an_edit_reaches_is_reported(tmp_path):
    out = tmp_path / "out.xlsx"
    said: list[xlcraft.Notice] = []
    with xlcraft.open(PIVOT, on_notice=said.append) as book:
        book["Data"].set("A2", "Central")
        book.refresh_pivots()
        book.save(out)
    found = [(n.sheet, n.count, n.outcome) for n in said if n.code == "chart.not_modelled"]
    assert sorted(found) == [("G", 1, "kept"), ("P", 1, "kept")]


def test_a_chart_outside_the_model_no_edit_reaches_is_not_reported(tmp_path):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    _with_drop_lines(base)
    said: list[xlcraft.Notice] = []
    with xlcraft.open(base, on_notice=said.append) as book:
        book["S"].set("Z99", 1)
        book.save(out)
    assert not [n for n in said if n.code == "chart.not_modelled"]
    said.clear()
    with xlcraft.open(base, on_notice=said.append) as book:
        book["S"].set("B3", 99)  # the first chart's values
        book.save(out)
    assert [(n.sheet, n.count) for n in said if n.code == "chart.not_modelled"] == [("S", 1)]


def test_the_views_follow_the_edits_so_far():
    with xlcraft.open(STRUCTURE) as book:
        book["S"].insert_rows(1)
        assert book.charts[0].series[0].values == "S!$B$3:$B$11"


def test_a_crafted_point_count_does_not_make_room_for_its_points(tmp_path):
    base = tmp_path / "base.xlsx"
    with zipfile.ZipFile(STRUCTURE) as z:
        parts = {i.filename: z.read(i) for i in z.infolist()}
    chart = parts["xl/charts/chart1.xml"].decode()
    assert '<c:ptCount val="9"/>' in chart
    parts["xl/charts/chart1.xml"] = chart.replace(
        '<c:ptCount val="9"/>', '<c:ptCount val="2000000000"/>'
    ).encode()
    with zipfile.ZipFile(base, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    with xlcraft.open(base) as book:
        series = book.charts[0].series[0]
    assert len(series.cached_values) == 9


def test_every_kind_is_in_snake_case() -> None:
    names = {"areaChart": "area", "area3DChart": "area_3d", "bar3DChart": "bar_3d",
             "bubbleChart": "bubble", "doughnutChart": "doughnut", "line3DChart": "line_3d",
             "ofPieChart": "of_pie", "pie3DChart": "pie_3d", "pieChart": "pie",
             "radarChart": "radar", "stockChart": "stock", "surfaceChart": "surface",
             "surface3DChart": "surface_3d"}  # fmt: skip
    for element, kind in names.items():
        assert _chart_view.kind_of(xlio.ChartGroup("", element)) == kind
