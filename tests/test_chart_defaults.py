"""A chart's flags the file leaves out, read as Excel takes them (capture ``chart_defaults``)."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest
from capture import chart_defaults

import xlcraft
from xlcraft import ChartAxis

CAPTURES = Path(__file__).parent / "captures"
RECORDED = ("chart_defaults_mac.tsv", "windows/chart_defaults.tsv")


def _excel(recording: str) -> dict[str, list[list[str]]]:
    out: dict[str, list[list[str]]] = {}
    for line in (CAPTURES / recording).read_text("utf-8").splitlines()[2:]:
        case, *row = line.split("\t")
        out.setdefault(case, []).append(row)
    return out


def _written(parts: dict[str, bytes], path: Path) -> Path:
    with zipfile.ZipFile(path, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def _axes(view: xlcraft.ChartView) -> list[ChartAxis]:
    held = (view.category_axis, view.value_axis, view.x_axis, view.y_axis, view.secondary_axis)
    return [a for a in held if a is not None]


@pytest.mark.parametrize("recording", RECORDED)
def test_an_axis_is_deleted_where_excel_deletes_it(recording: str, tmp_path: Path) -> None:
    excel, seen = _excel(recording), set()
    cases = chart_defaults.cases()
    assert set(excel) == set(cases)
    for case, parts in cases.items():
        with xlcraft.open(_written(parts, tmp_path / "in.xlsx")) as book:
            charts = book.charts
        for view, (_, _, deleted, *_) in zip(charts, excel[case], strict=True):
            axes = [a.deleted for a in _axes(view)]
            # Excel adds the secondary category axis a file leaves out, deleted: no view has it
            theirs = [v == "1" for v in re.findall(r"=(\d)", deleted)][: len(axes)]
            assert axes == theirs, (case, view.name)
            seen |= {(case.partition("-")[0], *axes[:2])}
    assert {("openpyxl", True, True), ("xlsxwriter", False, False)} <= seen


def test_a_hidden_axis_is_deleted_again_without_a_change(tmp_path: Path) -> None:
    for writer, hidden in (("openpyxl", True), ("xlsxwriter", False)):
        path = _written(chart_defaults.cases()[f"{writer}-as_written"], tmp_path / "in.xlsx")
        with xlcraft.open(path, on_notice="ignore") as book:
            sheet, chart = book["Data"], book.charts[0]
            before = book._pkg.read("xl/charts/chart1.xml")
            sheet.change_chart(chart, value_axis=ChartAxis(deleted=hidden))
            assert book._pkg.read("xl/charts/chart1.xml") == before
            sheet.change_chart(chart, value_axis=ChartAxis(deleted=True))
            assert book.charts[0].value_axis == ChartAxis(
                **{**_fields(chart.value_axis), "deleted": True}
            )
            book.save(tmp_path / "out.xlsx")


def _fields(axis: ChartAxis | None) -> dict[str, object]:
    assert axis is not None
    return {f: getattr(axis, f) for f in axis.__dataclass_fields__}


def test_an_axis_openpyxl_leaves_hidden_is_shown(tmp_path: Path) -> None:
    path = _written(chart_defaults.cases()["openpyxl-as_written"], tmp_path / "in.xlsx")
    with xlcraft.open(path, on_notice="ignore") as book:
        book["Data"].change_chart(book.charts[0], value_axis=ChartAxis(deleted=False))
        axis = book.charts[0].value_axis
        assert axis is not None
        assert axis.deleted is False
        assert book.charts[0].category_axis == ChartAxis(
            **{**_fields(book.charts[0].category_axis), "deleted": True}
        )
        book.save(tmp_path / "out.xlsx")
    with xlcraft.open(tmp_path / "out.xlsx") as book:
        assert book.charts[0].value_axis == axis


def test_varied_colors_the_file_leaves_out_are_not_passed_over(tmp_path: Path) -> None:
    """Excel varies the colors of openpyxl's charts: asking for them off is no request met."""
    for writer, refused in (("openpyxl", True), ("xlsxwriter", False)):
        path = _written(chart_defaults.cases()[f"{writer}-as_written"], tmp_path / "in.xlsx")
        with xlcraft.open(path) as book:
            sheet = book["Data"]
            if not refused:
                sheet.change_chart(book.charts[0], vary_colors=False)
                continue
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                sheet.change_chart(book.charts[0], vary_colors=False)
            assert caught.value.code == "chart.feature"
