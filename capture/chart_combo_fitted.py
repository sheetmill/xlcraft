"""What Excel writes of trendlines and error bars given to the series of a combination.

    uv run python -m capture.chart_combo_fitted base        # the base, into tests/captures/
    uv run python -m capture.chart_combo_fitted mac         # drive Excel for Mac
    uv run python -m capture.chart_combo_fitted job DIR     # Windows job, on the base
    uv run python -m capture.chart_combo_fitted record PLATFORM RESULTS

The base (``chart_combo_fitted_base.xlsx``, built with xlcraft): a sheet ``Data`` with two
combinations of a column and a line series, ``First`` with the line on the primary axes and
``Second`` with it on a secondary one. Each case (``CASES``, on either chart) opens it, gives one
series or both a trendline or error bars, and saves; ``none`` changes nothing. On the Mac through
AppleScript's object model; on Windows (``WINDOWS``) as a person does, by the key tips of Chart
Design > Add Chart Element on the chart selected: Trendline > Linear, whose box asks for the
series, and Error Bars > Standard Error, which gives them to every series. There ``inserted_`` is
a combination Insert > Combo makes of the same cells (``INSERTED``, its line on the primary axes or
on a secondary one), which has a style part, as the base's charts have not. Recorded: the chart's
part as saved, whole. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
from pathlib import Path
from typing import Any

from capture.chart_change import charts
from capture.chart_combo import record, run_mac

SUITE = "chart_combo_fitted"
BASE = f"{SUITE}_base.xlsx"
CHARTS = ("First", "Second")
_LINE, _COLUMN = "series 2 of c", "series 1 of c"


def _trend(series: str, kind: str = "linear", more: str = "") -> str:
    return (
        f"make new trendline at {series} with properties {{trendline type:{kind}}}\n"
        f"set t to trendline 1 of {series}\n{more}"
    )


def _bars(series: str, kind: str, amount: str = "") -> str:
    return (
        f"error bar ({series}) direction error bar direction y include error bar include both "
        f"type error bar type {kind}{amount}"
    )


# case: the Mac's statements on the chart ``c``
CASES: dict[str, list[str]] = {
    "none": [],
    "line_trend": [_trend(_LINE)],
    "line_polynomial": [_trend(
        _LINE, "polynomial", "set display equation of t to true\nset display R squared of t to true"
    )],
    "line_error": [_bars(_LINE, "standard error")],
    "line_percent": [_bars(_LINE, "percent", " amount 10")],
    "line_both": [_trend(_LINE), _bars(_LINE, "standard error")],
    "column_trend": [_trend(_COLUMN)],
    "both_error": [_bars(_COLUMN, "standard error"), _bars(_LINE, "standard error")],
}  # fmt: skip
_W = {"wait": 1}
_ADD: list[object] = [{"key": "alt"}, "JC", _W, "A", _W]
_ENTER = {"key": "enter"}
# case: the Windows keys on the chart selected
WINDOWS: dict[str, list[object]] = {
    "none": [],
    "line_trend": [*_ADD, "T", _W, "L", _W, {"picture": "asked"}, {"key": "down"}, _W,
                   {"picture": "chosen"}, _ENTER, _W],
    "column_trend": [*_ADD, "T", _W, "L", _W, _ENTER, _W],
    "both_error": [*_ADD, "E", _W, "S", _W],
}  # fmt: skip

# the chart inserted, the third, selected anew: Excel does not always show its tabs at first
_AGAIN: list[object] = [{"key": "escape"}, _W, {"chord": ["ctrl", "alt", "5"]}, _W,
                        {"key": "tab"}, _W, {"key": "tab"}, _W]  # fmt: skip
# Insert > Combo: Clustered Column - Line, and the same on a secondary axis
INSERTED: dict[str, list[object]] = {
    "inserted_first": ["SD", _W, _ENTER, {"wait": 4}],
    "inserted_second": ["SD", _W, {"key": "right"}, _W, _ENTER, {"wait": 4}],
}


def base(path: Path) -> None:
    import xlcraft
    from xlcraft import ChartSeries

    with xlcraft.new(now=dt.datetime(2026, 12, 18, 9, 0)) as book:
        book.rename_sheet("Sheet1", "Data")
        sheet = book["Data"]
        names = ["North", "South", "East", "West", "Central"]
        rows = [[n, 10 + 3 * k, 24 - 2 * k + k * k % 5] for k, n in enumerate(names)]
        sheet.set_values("A1", [["Region", "Q1", "Q2"], *rows])
        for name, cell in zip(CHARTS, ("F1", "F20"), strict=True):
            sheet.add_chart(cell, "column", name=name, title="Sales", series=[
                ChartSeries("B2:B6", categories="A2:A6", name="=Data!B1"),
                ChartSeries("C2:C6", categories="A2:A6", name="=Data!C1", kind="line",
                            secondary=name == "Second"),
            ])  # fmt: skip
        book.save(path)


def job(stamp: str) -> dict[str, Any]:
    from capture.chart_caches import _job

    steps = {}
    for k, chart in enumerate(CHARTS):
        select: list[object] = [{"chord": ["ctrl", "alt", "5"]}, _W, *[{"key": "tab"}, _W] * k]
        for case, keys in WINDOWS.items():
            steps[f"{chart.lower()}_{case}"] = [
                {"op": "press_keys", "sheet": "Data", "select": "A20",
                 "keys": [*select, *keys, {"picture": "after"}, {"key": "escape"}]}
            ] if keys else []  # fmt: skip
    for made_by, insert in INSERTED.items():
        for case, keys in WINDOWS.items():
            steps[f"{made_by}_{case}"] = [
                {"op": "press_keys", "sheet": "Data", "select": "A1:C6",
                 "keys": [{"key": "alt"}, "N", *insert, *_AGAIN, *keys, {"picture": "after"},
                          {"key": "escape"}]}
            ]  # fmt: skip
    made = _job(stamp, "chart-combo-fitted", BASE, steps)
    made["purpose"] = "xlcraft charts: trendlines and error bars on a combination's series"
    return made


def main() -> None:
    parser = argparse.ArgumentParser(description=(__doc__ or "").splitlines()[0])
    parser.add_argument("action", choices=["base", "mac", "job", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    source = ROOT / "tests" / "captures" / BASE
    if args.action == "base":
        base(source)
    elif args.action == "mac":
        head = 'set c to chart of chart object "{}" of worksheet "Data" of active workbook\n'
        run_mac(SUITE, source, {
            f"{chart.lower()}_{case}": [head.format(chart) + s for s in statements]
            for chart in CHARTS for case, statements in CASES.items()
        })  # fmt: skip
    elif args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.paths[0]), job(stamp), [source]))
    else:
        platform = args.paths[0]
        made = WINDOWS if platform == "windows" else CASES
        for_chart = [f"{chart.lower()}_{case}" for chart in CHARTS for case in made]
        if platform == "windows":
            for_chart += [f"{chart}_{case}" for chart in INSERTED for case in made]

        def rows(path: Path) -> list[str]:
            if path.name.startswith("inserted_"):
                (name,) = set(charts(path)) - set(CHARTS)
            else:
                name = next(n for n in CHARTS if f"_{n.lower()}_" in f"_{path.name}")
            return [f"part\t{charts(path)[name]}"]

        print(record(SUITE, platform, Path(args.paths[1]), for_chart, "kind\tvalue", rows))


if __name__ == "__main__":
    main()
