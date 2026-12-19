"""Trendlines, error bars and gradient fills of a chart's series, against Excel's (xlio's capture
``chart_additions``, copied unchanged by ``capture/pivot_import.py``; both platforms)."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

import xlcraft
from tests.test_chart_add import BASE
from xlcraft import ChartSeries, ErrorBars, Gradient, Trendline

CAPTURES = Path(__file__).parent / "captures"
STORED = CAPTURES / "chart_change_excel_mac.xlsx"
PLAIN = {"plain_scatter": "Points", "plain_line": "Lines", "plain_column": "Columns"}
PLATFORMS = ["windows", "mac"]
_LINE, _EQUATION, _SQUARED = (
    Trendline(), Trendline(equation=True), Trendline(r_squared=True),
)  # fmt: skip
_SHOWN = Trendline(equation=True, r_squared=True)
_ERROR = ErrorBars()


def _trend(*lines: Trendline) -> dict[str, Any]:
    return {"trendlines": lines}


def _bars(*args: Any, **given: Any) -> dict[str, Any]:
    return {"y_error_bars": ErrorBars(*args, **given)}


# the recorded cases this API says, each with its chart, and what the first series is given
MAC: dict[str, tuple[str, dict[str, Any]]] = {
    "trend_linear": ("scatter", _trend(_LINE)),
    "trend_exp": ("scatter", _trend(Trendline("exponential"))),
    "trend_log": ("scatter", _trend(Trendline("logarithmic"))),
    "trend_power": ("scatter", _trend(Trendline("power"))),
    "trend_poly": ("scatter", _trend(Trendline("polynomial"))),
    "trend_poly_3": ("scatter", _trend(Trendline("polynomial", order=3))),
    "trend_moving": ("scatter", _trend(Trendline("moving_average"))),
    "trend_moving_3": ("scatter", _trend(Trendline("moving_average", period=3))),
    "trend_equation": ("scatter", _trend(_EQUATION)),
    "trend_squared": ("scatter", _trend(_SQUARED)),
    "trend_both": ("scatter", _trend(_SHOWN)),
    "trend_forecast": ("scatter", _trend(Trendline(forward=2, backward=0.5))),
    "trend_intercept": ("scatter", _trend(Trendline(intercept=0))),
    "trend_named": ("scatter", _trend(Trendline(name="Fit"))),
    "trend_two": ("scatter", _trend(_LINE, Trendline("logarithmic"))),
    "trend_line": ("line", _trend(_SHOWN)),
    "trend_column": ("column", _trend(_LINE)),
    "trend_plain_scatter": ("plain_scatter", _trend(_SHOWN)),
    "trend_plain_line": ("plain_line", _trend(_LINE)),
    "trend_plain_column": ("plain_column", _trend(_LINE)),
    "bars_error": ("column", {"error_bars": _ERROR}),
    "bars_deviation": ("column", _bars("standard_deviation")),
    "bars_deviation_2": ("column", _bars("standard_deviation", value=2)),
    "bars_percent": ("column", _bars("percent")),
    "bars_fixed": ("column", _bars("fixed", value=1.5)),
    "bars_custom": ("column", _bars("custom", plus_values=2, minus_values=1)),
    "bars_plus": ("column", _bars(direction="plus")),
    "bars_minus": ("column", _bars(direction="minus")),
    "bars_no_cap": ("column", _bars(end_cap=False)),
    "bars_bar": ("bar", _bars()),
    "bars_line": ("line", {"error_bars": _ERROR}),
    "bars_scatter_y": ("scatter", _bars()),
    "bars_scatter_x": ("scatter", {"x_error_bars": _ERROR}),
    "bars_scatter_both": (
        "scatter", {"x_error_bars": _ERROR, "y_error_bars": ErrorBars("percent")},
    ),
    "bars_plain_column": ("plain_column", _bars()),
    "bars_plain_scatter": ("plain_scatter", _bars()),
    "gradient_horizontal": ("column", {"color": Gradient(("4F81BD", "FFFFFF"))}),
    "gradient_vertical": ("column", {"color": Gradient(("4F81BD", "FFFFFF"), angle=0)}),
    "gradient_diagonal_up": ("column", {"color": Gradient(("4F81BD", "FFFFFF"), angle=45)}),
    "gradient_variant_2": ("column", {"color": Gradient(("4F81BD", "FFFFFF"), angle=270)}),
    "gradient_variant_3": ("column", {"color": Gradient(("4F81BD", "FFFFFF", "4F81BD"))}),
    "gradient_colors": ("column", {"color": Gradient(((0, "FF0000"), (1, "0000FF")))}),
    "gradient_plain": ("plain_column", {"color": Gradient(("0070C0", "FFFFFF"))}),
}  # fmt: skip
WINDOWS: dict[str, tuple[str, dict[str, Any]]] = {
    **{c: MAC[c] for c in (
        "trend_linear", "trend_exp", "trend_moving", "trend_log", "trend_poly", "trend_poly_3",
        "trend_power", "trend_named", "trend_forecast", "trend_intercept", "trend_equation",
        "trend_squared", "trend_both", "trend_line", "trend_column", "trend_plain_scatter",
        "trend_plain_column", "bars_error", "bars_percent", "bars_deviation", "bars_bar",
        "bars_line", "bars_plain_column",
    )},
    "trend_menu_forecast": ("scatter", _trend(Trendline(forward=2))),
    "trend_two": ("scatter", _trend(_LINE, Trendline("exponential"))),
    "bars_fixed_1": ("column", _bars("fixed", value=5)),
    "bars_percent_10": ("column", _bars("percent", value=10)),
    "bars_custom_cells": (
        "column", _bars("custom", plus_values="Data!C2:C4", minus_values="Data!D2:D4"),
    ),
    "bars_minus": ("column", _bars("fixed", value=5, direction="minus")),
    "bars_plus": ("column", _bars("fixed", value=5, direction="plus")),
    "bars_no_cap": ("column", _bars("fixed", value=5, end_cap=False)),
    # Excel's Error Bars menu: a scatter chart's along both axes
    "bars_scatter_both": ("scatter", {"error_bars": _ERROR}),
    "bars_plain_scatter": ("plain_scatter", {"error_bars": _ERROR}),
}  # fmt: skip
# compared apart (removed, set back, given another kind, another series), or beyond this API: a
# point's own fill, a gradient from a corner, and stops that are shades of the series' color
APART = {"trend_both_off", "trend_retyped", "trend_removed", "trend_second", "bars_removed"}
BEYOND = {"gradient_corner", "gradient_one_color", "gradient_point", "gradient_light_down",
          "gradient_light_center", "gradient_dark_down", "gradient_pane", "gradient_angle",
          "gradient_plain_dark"}  # fmt: skip
# the typed amount was not taken (xlio's ``capture/chart_additions.py``)
NOT_MADE = {("windows", "bars_fixed")}


def _recorded(platform: str) -> dict[str, str]:
    place = CAPTURES / "xlio" / ("windows" if platform == "windows" else "")
    out = {}
    for line in (place / "chart_additions.tsv").read_text("utf-8").split("\n"):
        row = line.split("\t", 3)
        if len(row) == 4 and row[1] == "part":
            out[row[0]] = row[3].replace("\\r\\n", " ")
    return out


def _first(xml: str) -> dict[str, list[str]]:
    """What this module writes of a chart part's first series."""
    series = re.search(r"<c:ser>.*?</c:ser>", xml, re.S)
    assert series is not None
    held = series[0]
    found = {k: re.findall(rf"<c:{k}>.*?</c:{k}>", held, re.S) for k in ("trendline", "errBars")}
    own = re.search(r"</c:tx>\s*<c:spPr>(.*?)</c:spPr>", held, re.S)
    found["gradient"] = re.findall(r"<a:gradFill.*?</a:gradFill>", own[1], re.S) if own else []
    return found


def _charts(path: Path) -> dict[str, str]:
    from capture.chart_change import charts

    return charts(path)


def test_every_recorded_case_is_made_or_named() -> None:
    for platform, cases in (("mac", MAC), ("windows", WINDOWS)):
        held = set(_recorded(platform))
        apart = APART | BEYOND | {c for p, c in NOT_MADE if p == platform}
        assert held - set(cases) == held & apart
        assert set(cases) <= held


@pytest.mark.parametrize(
    ("platform", "case"),
    [("mac", c) for c in sorted(MAC)] + [("windows", c) for c in sorted(WINDOWS)],
)
def test_a_series_takes_what_excel_gives_it(platform: str, case: str, tmp_path: Path) -> None:
    """A new chart's series, and (``plain_...``) one the sheet holds, which has no style part."""
    chart, given = (MAC if platform == "mac" else WINDOWS)[case]
    out = tmp_path / "out.xlsx"
    if chart in PLAIN:
        with xlcraft.open(STORED, platform=platform) as book:  # type: ignore[arg-type]
            book["Data"].change_chart_series(PLAIN[chart], 1, **given)
            (view,) = [c for c in book.charts if c.name == PLAIN[chart]]
            book.save(out)
        ours = _charts(out)[PLAIN[chart]]
    else:
        across = {"x_values": "A2:A8"} if chart == "scatter" else {"categories": "A2:A8"}
        with xlcraft.open(BASE, platform=platform) as book:  # type: ignore[arg-type]
            series = ChartSeries("B2:B8", name="Data!B1", **across, **given)  # type: ignore[arg-type]
            book["Data"].add_chart("K2", chart, series=[series])
            (view,) = book.charts
            book.save(out)
        with zipfile.ZipFile(out) as z:
            ours = z.read("xl/charts/chart1.xml").decode()
    excel, mine = _first(_recorded(platform)[case]), _first(ours)
    assert any(excel.values())
    if case == "bars_custom_cells":  # other cells' values: the references alone
        excel, mine = ({k: [re.sub(r"<c:numCache>.*?</c:numCache>", "", x, flags=re.S) for x in v]
                        for k, v in found.items()} for found in (excel, mine))  # fmt: skip
    assert mine == excel
    assert view.modelled
    read = view.series[0]  # the view says what was asked
    if "trendlines" in given:
        assert len(read.trendlines) == len(given["trendlines"])
        assert [t.kind for t in read.trendlines] == [t.kind for t in given["trendlines"]]
    both = given.get("error_bars")
    if both is not None:
        assert (read.y_error_bars, read.x_error_bars) == (both, both if "catter" in chart else None)
    if "color" in given:
        assert isinstance(read.color, Gradient)
        assert read.color.angle == given["color"].angle


@pytest.mark.parametrize("platform", PLATFORMS)
def test_what_a_series_has_is_changed_and_removed(platform: str, tmp_path: Path) -> None:
    """One trendline kept at its place keeps its look, whatever its kind becomes; none is left."""
    before = _charts(STORED)["Points"]
    with xlcraft.open(STORED, platform=platform) as book:  # type: ignore[arg-type]
        sheet = book["Data"]

        def series() -> xlcraft.ChartSeriesView:
            return next(c for c in book.charts if c.name == "Points").series[0]

        sheet.change_chart_series("Points", 1, trendlines=[_SHOWN, Trendline("power")])
        assert series().trendlines == (_SHOWN, Trendline("power"))
        lines = [Trendline("polynomial", order=4, name="Curve")]
        sheet.change_chart_series("Points", 1, trendlines=lines)
        assert series().trendlines == tuple(lines)
        sheet.change_chart_series("Points", 1, trendlines=[_LINE], error_bars=ErrorBars("percent"))
        assert series().trendlines == (_LINE,)
        assert series().x_error_bars == series().y_error_bars == ErrorBars("percent", value=5)
        sheet.change_chart_series("Points", 1, x_error_bars=None)
        assert (series().x_error_bars, series().y_error_bars is None) == (None, False)
        sheet.change_chart_series("Points", 1, trendlines=None, error_bars=None)
        book.save(tmp_path / "out.xlsx")
    assert _charts(tmp_path / "out.xlsx")["Points"] == before


def test_custom_amounts_follow_their_cells(tmp_path: Path) -> None:
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        sheet.set_values("D2", [[k] for k in range(1, 8)])
        bars = ErrorBars("custom", plus_values="D2:D8", minus_values=1)
        sheet.add_chart("K2", "column", series=[ChartSeries("B2:B8", y_error_bars=bars)])
        sheet.insert_rows(3, 1)
        sheet.set("D2", 40)
        assert book.charts[0].series[0].y_error_bars == ErrorBars(
            "custom", plus_values="Data!$D$2:$D$9", minus_values=1
        )
        book.save(out)
    with zipfile.ZipFile(out) as z:
        plus = re.search(r"<c:plus>.*?</c:plus>", z.read("xl/charts/chart1.xml").decode(), re.S)
    assert plus is not None
    assert re.findall(r"<c:v>(.*?)</c:v>", plus[0]) == ["40", "2", "3", "4", "5", "6", "7"]


@pytest.mark.parametrize(
    ("kind", "given"),
    [
        ("pie", {"trendlines": [_LINE]}),
        ("column", {"x_error_bars": _ERROR}),
        ("scatter", {"error_bars": _ERROR, "y_error_bars": _ERROR}),
        ("column", {"trendlines": [Trendline(order=3)]}),
        ("column", {"trendlines": [Trendline("polynomial", order=7)]}),
        ("column", {"trendlines": [Trendline("moving_average", forward=2)]}),
        ("column", {"trendlines": [Trendline("power", intercept=1)]}),
        ("column", {"error_bars": ErrorBars("fixed")}),
        ("column", {"error_bars": ErrorBars("custom", plus_values=1)}),
        ("column", {"error_bars": ErrorBars(value=3)}),
        ("column", {"color": Gradient(("FF0000",))}),
    ],
)
def test_what_a_series_does_not_take_is_refused(kind: str, given: dict[str, Any]) -> None:
    name = {"pie": "Share", "column": "Columns", "scatter": "Points"}[kind]
    across = {"x_values": "A13:A16"} if kind == "scatter" else {}
    with xlcraft.open(STORED) as book:
        before = book.charts
        with pytest.raises(ValueError):  # noqa: PT011 - each says its own
            book["Data"].change_chart_series(name, 1, **given)
        made = ChartSeries("B13:B16", **across, **given)  # type: ignore[arg-type]
        with pytest.raises(ValueError):  # noqa: PT011
            book["Data"].add_chart("Z2", kind, series=[made])
        assert book.charts == before


def _filled(source: Path, target: Path, chart: str, look: str) -> Path:
    """``source`` with the first series of the chart part given the formatting ``look``."""
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(target, "w") as new:
        for name in old.namelist():
            data = old.read(name)
            if name == f"xl/charts/{chart}.xml":
                text, count = re.subn(
                    r"(<c:ser>.*?</c:tx>)(<c:spPr>.*?</c:spPr>)?",
                    lambda m: m[1] + (f"<c:spPr>{look}</c:spPr>" if look else ""),
                    data.decode(), count=1, flags=re.S,
                )  # fmt: skip
                assert count == 1
                data = text.encode()
            new.writestr(name, data)
    return target


_RED = '<a:srgbClr val="FF0000"/>'
_TINTED = '<a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr>'


@pytest.mark.parametrize(
    ("chart", "look", "color"),
    [
        ("chart1", "", None),
        ("chart1", f"<a:ln><a:solidFill>{_RED}</a:solidFill></a:ln>", None),  # the outline's
        ("chart1", f"<a:solidFill>{_RED}</a:solidFill>", "FF0000"),
        ("chart1", f"<a:solidFill>{_TINTED}</a:solidFill>", "other"),
        ("chart1", "<a:noFill/>", "other"),
        (
            "chart1",
            '<a:pattFill prst="pct50"><a:fgClr>' + _RED + "</a:fgClr></a:pattFill>",
            "other",
        ),
        ("chart3", "", None),
        ("chart3", f"<a:ln><a:solidFill>{_RED}</a:solidFill></a:ln>", "FF0000"),
        ("chart3", f"<a:ln><a:solidFill>{_TINTED}</a:solidFill></a:ln>", "other"),
        ("chart3", "<a:ln><a:noFill/></a:ln>", "other"),  # no markers either
    ],
)
def test_a_fill_the_api_cannot_say_reads_other(
    tmp_path: Path, chart: str, look: str, color: str | None
) -> None:
    source = CAPTURES / "chart_xlsxwriter_base.xlsx"
    with xlcraft.open(_filled(source, tmp_path / "in.xlsx", chart, look)) as book:
        view = book.charts[{"chart1": 0, "chart3": 2}[chart]]
        assert view.series[0].color == color
        assert view.modelled
        if color != "other":
            return
        before = book.charts
        sheet = book["Data"]
        with pytest.raises(xlcraft.UnsupportedError, match="leave color out") as refused:
            sheet.change_chart_series(view, 1, values="D2:D8", color="other")
        assert refused.value.code == "chart.feature"
        with pytest.raises(xlcraft.UnsupportedError, match="leave color out"):
            sheet.add_chart("Z2", "column", series=[ChartSeries("B2:B8", color="other")])
        with pytest.raises(xlcraft.UnsupportedError, match="leave color out"):
            sheet.add_chart_series(book.charts[0], ChartSeries("D2:D8", color="other"))
        assert book.charts == before
        sheet.change_chart_series(view, 1, name="First")
        assert book.charts[view.position - 1].series[0].color == "other"
