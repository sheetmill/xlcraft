"""Changes to a chart a sheet holds, against Excel making them (capture chart_change)."""

from __future__ import annotations

import re
from collections.abc import Callable
from pathlib import Path
from typing import Any

import pytest

import xlcraft
from xlcraft import ChartAxis, DataLabels

CAPTURES = Path(__file__).parent / "captures"
EXCEL = CAPTURES / "chart_change_excel_mac.xlsx"  # formatted charts, as Excel for Mac saved them
Change = Callable[[xlcraft.Sheet], None]


def _chart(chart: str, /, **given: Any) -> tuple[str, Change]:
    return chart, lambda sheet: sheet.change_chart(chart, **given)


def _series(chart: str, position: int, /, **given: Any) -> tuple[str, Change]:
    return chart, lambda sheet: sheet.change_chart_series(chart, position, **given)


def _data(name: str, data: str, **given: Any) -> tuple[str, Change]:
    return name, lambda sheet: sheet.set_chart_data(name, data, **given)


def _value(name: str = "Columns", **given: Any) -> tuple[str, Change]:
    return _chart(name, value_axis=ChartAxis(**given))


def _category(name: str = "Columns", **given: Any) -> tuple[str, Change]:
    return _chart(name, category_axis=ChartAxis(**given))


# the recorded changes xlcraft writes, each part as Excel saves it
WRITTEN = {
    "title_none": _chart("Columns", title=None),
    "legend_top": _chart("Columns", legend="top"),
    "legend_top_right": _chart("Columns", legend="top_right"),
    "legend_none": _chart("Columns", legend=None),
    "val_min": _value(min=5),
    "val_max": _value(max=40),
    "val_units": _value(major_unit=10, minor_unit=2.5),
    "val_min_fixed": _value("Fixed", min=2),
    "val_number_format": _value(number_format="0.0"),
    "val_deleted": _value(deleted=True),
    "cat_reversed": _category(reversed=True),
    "cat_text": _category(kind="text"),
    "cat_date": _category(kind="date"),
    "grid_major_off": _value(major_gridlines=False),
    "x_bounds": _chart("Points", x_axis=ChartAxis(min=5, max=50)),
    "bars_reversed": _category("Bars", reversed=True),
    "bars_min": _value("Bars", min=5),
    "bars_stacked": _chart("Bars", grouping="stacked"),
    "bars_gap": _chart("Bars", gap_width=50),
    "title_text": _chart("Columns", title="Total"),
    "title_reference": _chart("Columns", title="=Data!A1"),
    "title_text_over_reference": _chart("Fixed", title="Total"),
    "auto_title_text": _chart("Auto", title="Total"),
    "title_added": _chart("Bare", title="Total"),
    "legend_added": _chart("Bare", legend="right"),
    "val_reversed": _value(reversed=True),
    "val_title": _value(title="Units"),
    "cat_reversed_off": _category("Fixed", reversed=False),
    "vary_colors": _chart("Bare", vary_colors=True),
    "markers_one": _series("Lines", 1, markers=True),
    "grid_minor_on": _value(minor_gridlines=True),
    "grid_category_on": _category(major_gridlines=True),
    "val_bounds_auto": _value("Fixed", min=None, max=None),
    "val_units_auto": _value("Fixed", major_unit=None, minor_unit=None),
    "val_log": _value(log_base=10),
    "series_values": _series("Columns", 2, values="D2:D8"),
    "series_other_cells": _series("Columns", 1, values="D2:D8"),
    "data_narrower": _data("Columns", "A1:B8"),
    "data_rows": _data("Columns", "A1:C3", series_in="rows"),
    "series_color": _series("Columns", 2, color="FF0000"),
    "series_removed": ("Columns", lambda sheet: sheet.remove_chart_series("Columns", 2)),
    "series_first_removed": ("Columns", lambda sheet: sheet.remove_chart_series("Columns", 1)),
    "gap_width": _chart("Columns", gap_width=50),
    "overlap": _chart("Columns", overlap=20),
    "stacked": _chart("Columns", grouping="stacked"),
    "percent_stacked": _chart("Columns", grouping="percent_stacked"),
    "markers_none": _series("Points", 1, markers=False),
    "series_shorter": _series("Columns", 1, values="B2:B5", categories="A2:A5"),
    "series_longer": _series("Columns", 1, values="B2:B9", categories="A2:A9"),
    "series_name_text": _series("Columns", 1, name="First"),
    "series_name_cell": _series("Columns", 1, name="=Data!D1"),
    "series_name_none": _series("Columns", 1, name=None),
    "series_categories_none": _series("Columns", 1, categories=None),
    "series_first_categories": _series("Columns", 1, categories="D2:D8"),
    "x_values_other": _series("Points", 1, x_values="C13:C16"),
    "data_shorter": _data("Columns", "A1:C5"),
    "data_wider": _data("Columns", "A1:D8"),
    "series_later_start": _series("Columns", 1, values="B4:B8", categories="A4:A8"),
    "series_second_categories": _series("Columns", 2, categories="D2:D8"),
    "auto_title_reference": _chart("Auto", title="=Data!A1"),
}
# those a person makes by the ribbon, recorded on Windows
RIBBON = {
    "ribbon_title_none": _chart("Columns", title=None),
    "ribbon_legend_top": _chart("Columns", legend="top"),
    "ribbon_legend_none": _chart("Columns", legend=None),
    "ribbon_grid_major_off": _value(major_gridlines=False),
    "ribbon_labels_none": _chart("Fixed", data_labels=None),
    "ribbon_legend_added": _chart("Bare", legend="right"),
    "ribbon_grid_minor_on": _value(minor_gridlines=True),
    "ribbon_grid_category_on": _category(major_gridlines=True),
    "ribbon_labels_added": _chart(
        "Columns", data_labels=DataLabels(value=True, position="outside_end")
    ),
    "ribbon_labels_moved": _chart("Fixed", data_labels=DataLabels(position="center")),
}
# the recorded changes xlcraft does not write yet
REFUSED = {
    "data_longer": _data("Columns", "A1:C9"),  # a blank label: the labels become a series
}


def _recorded(path: Path) -> dict[str, tuple[str, str, str]]:
    out = {}
    for line in path.read_text("utf-8").splitlines()[2:]:
        case, chart, kind, value = line.split("\t", 3)
        out[case] = (chart, kind, value)
    return out


def _same(xml: str) -> str:
    """A chart part but for each series' ``uniqueId``, new at every Excel save."""
    return re.sub(r'uniqueId val="\{[^}]*\}"', "uniqueId", xml)


def test_every_recorded_change_is_written_or_refused() -> None:
    """No recorded change is left out: one that differs from Excel's would go unseen."""
    mac = _recorded(CAPTURES / "chart_change_mac.tsv")
    windows = _recorded(CAPTURES / "windows" / "chart_change.tsv")
    # no call makes these: no method yet; the object model's own form, where the ribbon's is
    # written (``labels_added``, ``labels_none``); one series of a chart-wide setting
    # (``smooth_one``, compared below)
    uncalled = {"none", "labels_none", "labels_added", "smooth_one", "markers_line_none",
                "series_added", "deleted"}  # fmt: skip
    assert set(mac) == {*WRITTEN, *REFUSED, *uncalled}
    ribbon = {c for c in windows if c.startswith("ribbon_")}
    # added with Excel's own words, "Chart Title", which a call gives as the title's text
    assert ribbon == {*RIBBON, "ribbon_title_added"}
    for case in set(windows) - ribbon:  # chart_axis writes what the Mac's object model writes
        assert _same(windows[case][2]) == _same(mac[case][2]), case


@pytest.mark.parametrize(
    ("platform", "case"),
    [("mac", c) for c in sorted(WRITTEN)] + [("windows", c) for c in sorted(RIBBON)],
)
def test_a_change_is_written_as_excel_writes_it(platform: str, case: str, tmp_path: Path) -> None:
    """The changed chart's part is Excel's, and every other chart's is as it was."""
    from capture.chart_change import charts

    name, change = (WRITTEN | RIBBON)[case]
    part = "chart_change_mac.tsv" if platform == "mac" else "windows/chart_change.tsv"
    recorded = _recorded(CAPTURES / part)
    chart, kind, value = recorded[case]
    assert (chart, kind) == (name, "part")
    assert _same(value) != _same(recorded["none"][2]) or name != "Columns"  # a change is recorded
    out = tmp_path / "out.xlsx"
    with xlcraft.open(EXCEL, platform=platform) as book:
        change(book["Data"])
        book.save(out)
    ours, before = charts(out), charts(EXCEL)
    assert _same(ours.pop(name)) == _same(value)
    before.pop(name)
    assert ours == before


def test_select_data_writes_what_the_object_model_writes(tmp_path: Path) -> None:
    """A series, the categories or the whole chart given other cells by a person on Windows (capture
    chart_change_data): each case as the Mac's object model writes it, and as xlcraft does."""
    from capture.chart_change import DATA, charts

    mac = _recorded(CAPTURES / "chart_change_mac.tsv")
    windows = _recorded(CAPTURES / "windows" / "chart_change_data.tsv")
    assert set(windows) == set(DATA)
    for case, (chart, kind, value) in windows.items():
        assert kind == "part", case
        assert _same(value) == _same(mac[case][2]), case
        if case == "none" or case in REFUSED:
            continue
        out = tmp_path / f"{case}.xlsx"
        with xlcraft.open(EXCEL, platform="windows") as book:
            WRITTEN[case][1](book["Data"])
            book.save(out)
        assert _same(charts(out)[chart]) == _same(value), case


@pytest.mark.parametrize("case", sorted(REFUSED))
def test_a_change_not_written_yet_changes_nothing(case: str, tmp_path: Path) -> None:
    from capture.chart_change import charts

    _, change = REFUSED[case]
    assert case in _recorded(CAPTURES / "chart_change_mac.tsv")
    out = tmp_path / "out.xlsx"
    with xlcraft.open(EXCEL, platform="mac") as book:
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            change(book["Data"])
        assert caught.value.code == "chart.feature"
        book.save(out)
    assert charts(out) == charts(EXCEL)


def test_what_xlio_refuses_as_it_writes_leaves_the_workbook_as_it_was(tmp_path: Path) -> None:
    """A name for a series without one: found only at the write, earlier edits kept."""
    out = tmp_path / "out.xlsx"
    with xlcraft.open(EXCEL, platform="mac") as book:
        sheet = book["Data"]
        sheet.change_chart_series("Columns", 1, name=None)
        sheet.set("H200", 5)
        before = book.charts
        with pytest.raises(xlcraft.UnsupportedError, match="this change of this chart") as caught:
            sheet.change_chart_series("Columns", 1, values="B2:B5", name="Again")
        assert caught.value.code == "chart.feature"
        assert sheet.value("H200") == 5
        assert book.charts == before
        sheet.change_chart("Columns", gap_width=80)  # and the workbook goes on
        book.save(out)
    with xlcraft.open(out) as book:
        assert book["Data"].value("H200") == 5
        assert next(c for c in book.charts if c.name == "Columns").series == before[0].series


def test_settings_the_chart_has_change_nothing() -> None:
    with xlcraft.open(EXCEL, platform="mac") as book:
        before = book.charts
        book["Data"].change_chart(
            "columns", title="Sales", legend="right", grouping="clustered", gap_width=219,
            value_axis=ChartAxis(min=None, major_gridlines=True), vary_colors=False,
        )  # fmt: skip
        book["Data"].set_chart_data("Columns", "A1:C8")
        assert book.charts == before


def test_several_settings_go_in_together_and_read_back() -> None:
    with xlcraft.open(EXCEL, platform="mac") as book:
        sheet = book["Data"]
        sheet.change_chart(
            "Columns", legend="left", grouping="stacked", gap_width=60,
            value_axis=ChartAxis(min=0, max=60, major_unit=20),
        )  # fmt: skip
        view = next(c for c in book.charts if c.name == "Columns")
        sheet.change_chart(view, title=None)  # a chart by its view
        view = next(c for c in book.charts if c.name == "Columns")
    assert (view.legend, view.grouping, view.title) == ("left", "stacked", None)
    assert view.value_axis is not None
    assert (view.value_axis.min, view.value_axis.max, view.value_axis.major_unit) == (0, 60, 20)


def test_caches_of_a_changed_series_follow_the_cells() -> None:
    with xlcraft.open(EXCEL, platform="mac") as book:
        sheet = book["Data"]
        sheet.set("B2", 99)
        sheet.change_chart_series("Columns", 1, values="B2:B4", categories="A2:A4")
        view = next(c for c in book.charts if c.name == "Columns")
    assert view.series[0].cached_values == (99, 13, 16)
    assert view.series[1].cached_categories == ("North", "South", "East")


@pytest.mark.parametrize(
    ("change", "error"),
    [
        (_chart("Nothing", title=None), KeyError),
        (_chart("Columns", legend="middle"), ValueError),
        (_chart("Columns", grouping="standard"), ValueError),
        (_chart("Columns", markers=False), ValueError),
        (_chart("Share", gap_width=5), ValueError),
        (_chart("Share", value_axis=ChartAxis(min=1)), ValueError),
        (_series("Columns", 3, name="x"), IndexError),
        (_series("Columns", 0, name="x"), IndexError),
        (_series("Columns", 1, x_values="A2:A8"), ValueError),
        (_series("Points", 1, categories="A2:A8"), ValueError),
        (_series("Columns", 1, values="nothing"), ValueError),
        (_data("Columns", "Z1:Z5"), xlcraft.RefusedError),
        (_data("Columns", "A1:B4,A6:B8"), xlcraft.RefusedError),
    ],
)
def test_what_is_wrong_is_refused(change: tuple[str, Change], error: type[Exception]) -> None:
    with xlcraft.open(EXCEL, platform="mac") as book:
        before = book.charts
        with pytest.raises(error):
            change[1](book["Data"])
        assert book.charts == before


def test_two_charts_of_one_name_need_the_chart_itself(tmp_path: Path) -> None:
    import zipfile

    path = tmp_path / "twice.xlsx"
    with zipfile.ZipFile(EXCEL) as z, zipfile.ZipFile(path, "w") as out:
        for n in z.namelist():
            data = z.read(n)
            if n == "xl/drawings/drawing1.xml":
                assert data.count(b'name="Lines"') == 1
                data = data.replace(b'name="Lines"', b'name="Columns"')
            out.writestr(n, data)
    with xlcraft.open(path) as book:
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            book["Data"].change_chart("Columns", legend=None)
        assert caught.value.code == "chart.name_ambiguous"
        line = next(c for c in book.charts if c.kind == "line")
        book["Data"].change_chart(line, legend=None)
        assert [c.legend for c in book.charts if c.name == "Columns"] == ["right", None]


def test_one_of_several_charts_of_one_name_is_deleted_given_itself(tmp_path: Path) -> None:
    """A copy on the same sheet keeps the name (capture chart_copy): the view given goes."""
    out = tmp_path / "out.xlsx"
    with xlcraft.open(CAPTURES / "chart_copy_base.xlsx") as book:
        sheet = book["Data"]
        sheet.copy_range("E1:M18", "P1")
        sheet.copy_range("E1:M18", "P40")
        twins = [c for c in book.charts if c.sheet == "Data" and c.name == "Own"]
        others = len(book.charts) - 3
        assert len({c.anchor for c in twins}) == 3
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            sheet.delete_chart("Own")
        assert caught.value.code == "chart.name_ambiguous"
        sheet.delete_chart(twins[0])
        with pytest.raises(KeyError):  # the second is now the first: no other is taken for it
            sheet.delete_chart(twins[1])
        left = [c for c in book.charts if c.sheet == "Data" and c.name == "Own"]
        assert [c.anchor for c in left] == [c.anchor for c in twins[1:]]
        sheet.delete_chart(left[0])
        sheet.delete_chart("Own")  # one left: its name does again
        assert len(book.charts) == others
        book.save(out)
    with xlcraft.open(out) as book:
        assert len(book.charts) == others


def test_a_chart_outside_the_model_is_refused() -> None:
    with xlcraft.open(CAPTURES / "pivot_chart_shapes_excel_mac.xlsx") as book:
        chart = next(c for c in book.charts if c.pivot_table is not None)
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            book[chart.sheet].change_chart(chart, legend=None)
        assert caught.value.code == "chart.not_modeled"


def test_a_label_field_left_out_stays_and_none_resets() -> None:
    """``Fixed`` shows its values at the outside end: what it has is no change."""
    with xlcraft.open(EXCEL, platform="mac") as book:
        sheet, before = book["Data"], book.charts
        for has in (
            DataLabels(),
            DataLabels(value=True),
            DataLabels(position="outside_end"),
            DataLabels(value=True, category=None, percent=False, number_format=None),
        ):
            sheet.change_chart("Fixed", data_labels=has)
        for other in (
            DataLabels(position=None),
            DataLabels(category=True),
            DataLabels(value=False, category=True),
            DataLabels(number_format="0.0"),
        ):
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                sheet.change_chart("Fixed", data_labels=other)
            assert caught.value.code == "chart.feature"
        with pytest.raises(ValueError, match="position"):
            sheet.change_chart("Fixed", data_labels=DataLabels(position="middle"))
        assert book.charts == before


@pytest.mark.parametrize("labels", [DataLabels(value=False), DataLabels(value=None), None])
def test_labels_reset_are_removed(labels: DataLabels | None, tmp_path: Path) -> None:
    from capture.chart_change import charts

    out = tmp_path / "out.xlsx"
    with xlcraft.open(EXCEL) as book:
        book["Data"].change_chart("Fixed", data_labels=labels)
        book.save(out)
    excel = _recorded(CAPTURES / "windows" / "chart_change.tsv")["ribbon_labels_none"][2]
    assert _same(charts(out)["Fixed"]) == _same(excel)


def test_the_chart_is_given_by_position_alone() -> None:
    """``name=`` is always a name to set: never the chart to change."""
    import inspect

    for method in (
        xlcraft.Sheet.change_chart, xlcraft.Sheet.set_chart_data,
        xlcraft.Sheet.add_chart_series, xlcraft.Sheet.change_chart_series,
        xlcraft.Sheet.remove_chart_series, xlcraft.Sheet.delete_chart,
    ):  # fmt: skip
        _, chart, *_ = inspect.signature(method).parameters.values()
        assert (chart.name, chart.kind) == ("chart", inspect.Parameter.POSITIONAL_ONLY)


def test_smoothed_lines_are_each_series_as_excel_smooths_one(tmp_path: Path) -> None:
    from capture.chart_change import charts

    out = tmp_path / "out.xlsx"
    with xlcraft.open(EXCEL, platform="mac") as book:
        book["Data"].change_chart("Points", smooth=True)
        book.save(out)
    ours, before = _same(charts(out)["Points"]), _same(charts(EXCEL)["Points"])
    excel = _same(_recorded(CAPTURES / "chart_change_mac.tsv")["smooth_one"][2])
    one = '<c:smooth val="1"/>'
    assert (excel.count(one), ours.count(one), before.count(one)) == (1, 2, 0)
    assert ours.replace(one, '<c:smooth val="0"/>') == before
    assert excel.replace(one, '<c:smooth val="0"/>') == before


def test_what_no_capture_shows_stays_refused() -> None:
    """Beside the recorded changes: their neighbors, whose form is not known."""
    with xlcraft.open(EXCEL, platform="mac") as book:
        sheet = book["Data"]
        sheet.change_chart("Columns", value_axis=ChartAxis(title="Units", reversed=True))
        before = book.charts
        for name, given in (
            ("Columns", {"value_axis": ChartAxis(title="Other")}),
            ("Columns", {"value_axis": ChartAxis(title=None)}),
            ("Columns", {"value_axis": ChartAxis(reversed=False)}),
            ("Columns", {"category_axis": ChartAxis(title="=Data!A1")}),
            ("Points", {"x_axis": ChartAxis(reversed=True)}),
            ("Points", {"markers": True, "smooth": False}),
            ("Columns", {"vary_colors": True}),
            ("Share", {"data_labels": DataLabels(value=True, position="center")}),
            ("Columns", {"title": "auto"}),
        ):
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                sheet.change_chart(name, **given)  # type: ignore[arg-type]
            assert caught.value.code == "chart.feature", (name, given)
        assert book.charts == before


@pytest.mark.parametrize("categories", [None, "A2:A8"])
def test_a_series_added_is_the_one_a_wider_range_gives(
    categories: str | None, tmp_path: Path
) -> None:
    from capture.chart_change import charts

    out = tmp_path / "out.xlsx"
    with xlcraft.open(EXCEL, platform="mac") as book:
        sheet = book["Data"]
        new = xlcraft.ChartSeries("D2:D8", categories=categories, name="=Data!D1")
        sheet.add_chart_series("Columns", new)
        for chart, refused in (
            ("Lines", new),
            ("Columns", xlcraft.ChartSeries("D2:D8", categories="B2:B8")),
            ("Columns", xlcraft.ChartSeries("D2:D8", kind="line")),
        ):
            with pytest.raises(xlcraft.UnsupportedError):
                sheet.add_chart_series(chart, refused)
        book.save(out)
    excel = _recorded(CAPTURES / "chart_change_mac.tsv")["data_wider"][2]
    assert _same(charts(out)["Columns"]) == _same(excel)


def _format(case: str, platform: str) -> str:
    """A case of xlio's capture chart_format: Excel on this same workbook."""
    folder = CAPTURES / "xlio" / ("windows" if platform == "windows" else "")
    for line in (folder / "chart_format.tsv").read_text("utf-8").splitlines():
        row = line.split("\t", 3)
        if row[:2] == [case, "part"]:
            xml = _same(row[3].replace("\\r\\n", " "))
            if platform == "windows" and case == "cells_color":  # a color of the menu's there
                menu = '<a:schemeClr val="bg1"><a:lumMod val="85000"/></a:schemeClr>'
                assert menu in xml
                xml = xml.replace(menu, '<a:srgbClr val="FF0000"/>')
            return xml
    raise AssertionError(case)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(
    ("case", "change"),
    [
        ("auto", _series("Columns", 1, color=None)),
        ("auto_bars", _series("Bars", 1, color=None)),
        ("series_cells", _series("Columns", 1, values="D2:D8")),
        ("line_cells", _series("Lines", 1, values="D2:D8")),
        ("scatter_cells", _series("Points", 1, values="D2:D5")),
        ("pie_cells", _series("Share", 1, values="D2:D8")),
        ("labels_cells", _series("Fixed", 1, values="D2:D8")),
        ("cells_color", _series("Columns", 1, values="D2:D8", color="FF0000")),
    ],
)
def test_a_series_formatting_goes_as_excel_takes_it(
    case: str, change: tuple[str, Change], platform: str, tmp_path: Path
) -> None:
    from capture.chart_change import charts

    if (platform, case) in (("windows", "auto_bars"), ("mac", "series_cells")):
        pytest.skip("recorded on the other platform")
    out = tmp_path / "out.xlsx"
    with xlcraft.open(EXCEL, platform=platform) as book:  # type: ignore[arg-type]
        change[1](book["Data"])
        book.save(out)
    assert _same(charts(out)[change[0]]) == _format(case, platform)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("held", ["line and markers", "markers", "shape and size"])
def test_a_series_given_other_cells_keeps_its_markers(
    held: str, platform: str, tmp_path: Path
) -> None:
    """Excel's own chart before and after (``markers_set``, ``markers_cells``): the line goes,
    the markers stay whole. So too for a series with markers alone, or their shape and size."""
    import zipfile

    from capture.chart_change import charts

    before, after = _format("markers_set", "mac"), _format("markers_cells", platform)
    line = re.compile(r"(</c:tx>)<c:spPr>.*?</c:spPr>(<c:marker>)")
    look = re.compile(r'(<c:size val="9"/>)<c:spPr>.*?</c:spPr>(</c:marker>)')
    assert (len(line.findall(before)), len(line.findall(after))) == (2, 1)  # the second's stays
    assert len(look.findall(before)) == len(look.findall(after)) == 1
    if held != "line and markers":
        before = line.sub(r"\1\2", before, count=1)
    if held == "shape and size":
        before, after = look.sub(r"\1\2", before), look.sub(r"\1\2", after)
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    lines = charts(EXCEL)["Lines"]
    with zipfile.ZipFile(EXCEL) as z, zipfile.ZipFile(base, "w") as made:
        for n in z.namelist():
            data = z.read(n)
            if n.startswith("xl/charts/chart"):
                text = re.sub(r"[\r\n]+", " ", data.decode()).strip()
                if text == lines:
                    data = before.replace("uniqueId", 'uniqueId val="{0}"').encode()
            made.writestr(n, data)
    assert _same(charts(base)["Lines"]) == before
    with xlcraft.open(base, platform=platform) as book:  # type: ignore[arg-type]
        book["Data"].change_chart_series("Lines", 1, values="D2:D8")
        book.save(out)
    assert _same(charts(out)["Lines"]) == after


def test_a_chart_is_deleted_the_others_kept(tmp_path: Path) -> None:
    import zipfile

    from capture.chart_change import charts

    kind, left = _recorded(CAPTURES / "chart_change_mac.tsv")["deleted"][1:]
    out = tmp_path / "out.xlsx"
    with xlcraft.open(EXCEL, platform="mac") as book:
        sheet = book["Data"]
        with pytest.raises(KeyError):
            sheet.delete_chart("Nothing")
        sheet.change_chart("Columns", legend=None)
        sheet.delete_chart("columns")
        assert [c.name for c in book.charts] == left.split()
        book.save(out)
    assert kind == "gone"
    before = charts(EXCEL)
    before.pop("Columns")
    assert charts(out) == before
    with zipfile.ZipFile(out) as z:
        assert len([n for n in z.namelist() if n.startswith("xl/charts/")]) == len(before)


def test_a_chart_xlcraft_does_not_change_is_deleted_too() -> None:
    with xlcraft.open(CAPTURES / "pivot_chart_shapes_excel_mac.xlsx") as book:
        chart = next(c for c in book.charts if c.pivot_table is not None)
        tables = len(book.pivot_tables)
        book[chart.sheet].delete_chart(chart)
        assert chart not in book.charts
        assert len(book.pivot_tables) == tables


def test_a_series_that_cannot_go_is_refused() -> None:
    with xlcraft.open(EXCEL) as book:
        before = book.charts
        with pytest.raises(xlcraft.UnsupportedError):
            book["Data"].remove_chart_series("Bare", 1)
        with pytest.raises(IndexError):
            book["Data"].remove_chart_series("Columns", 3)
        assert book.charts == before


def test_a_color_refused_after_other_cells_leaves_both_undone() -> None:
    with xlcraft.open(EXCEL) as book:
        sheet, before = book["Data"], book.charts
        sheet.set("H200", 5)
        for color, error in (("red", xlcraft.UnsupportedError), (7, TypeError)):
            with pytest.raises(error):
                sheet.change_chart_series("Columns", 1, values="D2:D8", color=color)  # type: ignore[arg-type]
            assert book.charts == before
        with pytest.raises(xlcraft.UnsupportedError):
            sheet.change_chart_series("Share", 1, values="D2:D8", color="FF0000")
        assert book.charts == before
        assert sheet.value("H200") == 5
