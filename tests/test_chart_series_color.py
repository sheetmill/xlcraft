"""A line or scatter series' color: its line and its markers (xlio's capture
``chart_series_color``, copied unchanged by ``capture/pivot_import.py``; both platforms)."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

import xlcraft
from tests.test_chart_add import BASE
from xlcraft import ChartSeries, Gradient, ThemeColor

CAPTURES = Path(__file__).parent / "captures"
GREEN, RED, ACCENT = "00B050", "FF0000", ThemeColor(4)
CHARTS = ("line", "line_markers", "scatter", "scatter_lines", "scatter_lines_markers")
ALONE = ("line", "scatter_lines")  # a line without markers
HELD = {"plain": ACCENT, "bare": None, "red": RED}  # what each form's series has


def _recorded(platform: str) -> dict[str, str]:
    place = CAPTURES / "xlio" / ("windows" if platform == "windows" else "")
    lines = (place / "chart_series_color.tsv").read_text("utf-8").split("\n")
    rows = [r for line in lines if len(r := line.split("\t")) == 4 and r[1] == "part"]
    return {r[0]: r[3].replace("\\r\\n", "\r\n") for r in rows}


def _book(xml: str, path: Path) -> Path:
    """A workbook whose chart is the part recorded, without a style part."""
    with xlcraft.open(BASE) as book:
        book["Data"].add_chart("K2", "line", "A1:C8")
        book.save(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["xl/charts/chart1.xml"] = re.sub(
        r"<c:externalData .*?</c:externalData>", "", xml
    ).encode()
    with zipfile.ZipFile(path, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def _color(path: Path) -> Any:
    with xlcraft.open(path) as book:
        return book.charts[0].series[0].color


def _colors(path: Path) -> list[str]:
    """The colors of the first series, in the part's order, and what stands around them."""
    with zipfile.ZipFile(path) as z:
        (ser,) = re.findall(r"<c:ser>.*?</c:ser>", z.read("xl/charts/chart1.xml").decode(), re.S)[
            :1
        ]
    return re.findall(r"<a:(?:ln|solidFill|noFill|srgbClr|schemeClr)\b[^>]*>", ser)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("form", sorted(HELD))
@pytest.mark.parametrize("chart", CHARTS)
def test_a_series_reads_the_color_excel_saved(
    chart: str, form: str, platform: str, tmp_path: Path
) -> None:
    recorded = _recorded(platform)
    if f"{chart}_{form}_saved" not in recorded:
        pytest.skip("not recorded on this platform")
    assert _color(_book(recorded[f"{chart}_{form}_saved"], tmp_path / "in.xlsx")) == HELD[form]


@pytest.mark.parametrize("form", ["plain", "bare"])
@pytest.mark.parametrize("chart", CHARTS)
def test_one_command_colors_a_part_of_a_series_with_markers(
    chart: str, form: str, tmp_path: Path
) -> None:
    """Excel's line format leaves the markers' fill, its fill format the line: no one color."""
    recorded = _recorded("mac")
    by_line = _color(_book(recorded[f"{chart}_{form}_line"], tmp_path / "in.xlsx"))
    by_fill = _color(_book(recorded[f"{chart}_{form}_fill"], tmp_path / "in.xlsx"))
    if chart in ALONE:
        assert (by_line, by_fill) == (GREEN, HELD[form])
    elif (chart, form) == ("scatter", "bare"):  # the line format finds no line to color
        assert (by_line, by_fill) == (None, "other")
    else:
        assert (by_line, by_fill) == ("other", "other")


@pytest.mark.parametrize("form", ["plain", "bare", "red"])
@pytest.mark.parametrize("chart", CHARTS)
def test_a_color_given_is_the_one_read(chart: str, form: str, tmp_path: Path) -> None:
    recorded = _recorded("mac")
    path = _book(recorded[f"{chart}_{form}_saved"], tmp_path / "in.xlsx")
    out = tmp_path / "out.xlsx"
    for color in (GREEN, ThemeColor(6), None):
        with xlcraft.open(path) as book:
            book["Data"].change_chart_series(book.charts[0], 1, color=color)
            assert book.charts[0].series[0].color == color
            book.save(out)
        assert _color(out) == color
        # the same as Excel's one command for a line, and as every element set automatic; on
        # markers alone the Mac's automatic border would draw a line, so there the pane's is ours
        case = None
        if color == GREEN and chart in ALONE and form != "red":
            case = f"{chart}_{form}_line"
        elif color is None and form == "red" and chart != "scatter":
            case = f"{chart}_red_all_auto"
        if case is not None:
            assert _colors(out) == _colors(_book(recorded[case], tmp_path / "excel.xlsx"))


@pytest.mark.parametrize(
    ("kind", "settings"),
    [("line", {}), ("line", {"markers": True}), ("scatter", {}), ("scatter", {"lines": True}),
     ("scatter", {"lines": True, "markers": False}), ("scatter", {"lines": True, "smooth": True})],
)  # fmt: skip
def test_a_new_chart_s_lines_take_their_colors(
    kind: str, settings: dict[str, Any], tmp_path: Path
) -> None:
    across = {"x_values" if kind == "scatter" else "categories": "A2:A8"}
    series = [ChartSeries("B2:B8", color=GREEN, **across), ChartSeries("C2:C8", **across)]  # type: ignore[arg-type]
    with xlcraft.open(BASE) as book:
        book["Data"].add_chart("K2", kind, series=series, **settings)
        assert [s.color for s in book.charts[0].series] == [GREEN, ThemeColor(5)]
        book.save(tmp_path / "out.xlsx")
    assert _color(tmp_path / "out.xlsx") == GREEN


@pytest.mark.parametrize("secondary", [False, True])
@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_a_combination_s_line_takes_its_color(secondary: bool, platform: str) -> None:
    with xlcraft.open(BASE, platform=platform) as book:  # type: ignore[arg-type]
        book["Data"].add_chart("K2", "column", series=[
            ChartSeries("B2:B8", kind="line", secondary=secondary, color=RED),
            ChartSeries("C2:C8", color=GREEN), ChartSeries("B2:B8", kind="line"),
        ])  # fmt: skip
        assert [s.color for s in book.charts[0].series] == [RED, GREEN, ThemeColor(6)]
        book["Data"].change_chart_series(book.charts[0], 3, color=GREEN)
        assert [s.color for s in book.charts[0].series] == [RED, GREEN, GREEN]


def test_what_takes_no_color_is_refused() -> None:
    gradient = Gradient((RED, GREEN))
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        sheet.add_chart("K2", "line", "A1:C8", name="Lines")
        sheet.add_chart("K2", "pie", "A1:B8", name="Share")
        before = book.charts
        for name, color in (("Lines", gradient), ("Share", RED), ("Share", None)):
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                sheet.change_chart_series(name, 1, color=color)
            assert caught.value.code == "chart.feature"
        for kind, color in (("line", gradient), ("pie", RED)):
            with pytest.raises(xlcraft.UnsupportedError):
                sheet.add_chart("K2", kind, series=[ChartSeries("B2:B8", color=color)])
        with pytest.raises(ValueError, match="neither a line nor markers"):
            sheet.add_chart("K2", "scatter", markers=False, series=[
                ChartSeries("B2:B8", x_values="A2:A8", color=RED)])  # fmt: skip
        assert book.charts == before
