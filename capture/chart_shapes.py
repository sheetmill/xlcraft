"""What Excel writes into the caches of references of rarer shapes, on both platforms.

    uv run python -m capture.chart_shapes base                 # the base, into tests/captures/
    uv run python -m capture.chart_shapes job DIR              # Windows job: every case
    uv run python -m capture.chart_shapes mac                  # drive Excel for Mac
    uv run python -m capture.chart_shapes record PLATFORM RESULTS

The base (built with openpyxl, which writes charts without caches): sheet ``D`` holds five columns
of numbers whose cells have mixed number formats (``MIXED``: which cell's format the series' own
``formatCode`` takes: the first, the second, the most common, after a blank first cell), series
names read from three cells (texts; a text, a number and a blank), categories over three columns
and five rows and over five columns and three rows, and two rows of labels for categories of a
series laid out along a row; sheet ``C`` a chart over each. Each case (``CASES``) opens a copy,
makes its edits by the object model (the job format's ``write``; AppleScript's ``set value``) and
saves: ``none`` shows the caches Excel writes from nothing, ``edit`` one cell of each shape
changed. ``capture.chart_read`` records every chart part. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
from pathlib import Path
from typing import Any

BASE = "chart_shapes_base.xlsx"
# each column's cells' number formats, rows 2 to 6 (None: the cell is left blank)
MIXED = {
    "B": ["0.00", "#,##0", "#,##0", "General", "General"],
    "C": ["General", "0%", "0%", "0%", "0.00"],
    "D": ["0.00", "0.00", "#,##0", "#,##0", "#,##0"],
    "E": ["0.00", "General", "General", "0%", "0%"],
    "F": [None, "0%", "0.00", "0.00", "0%"],
}
CASES: dict[str, list[dict[str, Any]]] = {
    "none": [],
    "edit": [
        {"op": "write", "range": "D!B20", "values": [["b2"]]},
        {"op": "write", "range": "D!B31", "values": [["new"]]},
        {"op": "write", "range": "D!C51", "values": [["z"]]},
        {"op": "write", "range": "D!C3", "values": [[0.25]]},
    ],
}


def base(path: Path) -> None:
    import openpyxl
    from openpyxl.chart import BarChart, LineChart, Reference, Series
    from openpyxl.chart.data_source import StrRef
    from openpyxl.chart.series import SeriesLabel

    wb = openpyxl.Workbook()
    d = wb.active
    d.title = "D"
    for column, formats in MIXED.items():
        d[f"{column}1"] = f"mixed {column}"
        for k, code in enumerate(formats):
            cell = d[f"{column}{k + 2}"]
            if code is not None:
                cell.value = k + 1.5
                cell.number_format = code
    for column, value in zip("ABC", ["a", "b", "c"], strict=True):
        d[f"{column}20"] = value
    d["A21"], d["B21"] = "x", 5
    for r in range(30, 35):  # categories over three columns and five rows
        for c, column in enumerate("ABC"):
            d[f"{column}{r}"] = f"r{r - 29}c{c + 1}"
        d[f"E{r}"] = r - 29
    for r in range(40, 43):  # and over five columns and three rows
        for c, column in enumerate("ABCDE"):
            d[f"{column}{r}"] = f"r{r - 39}c{c + 1}"
    for c, column in enumerate("ABCDE"):
        d[f"{column}43"] = c + 1
    for c, column in enumerate("BCDEFGHI"):  # two rows of labels, a series along row 52
        d[f"{column}50"] = {"B": "North", "F": "South"}.get(column)
        d[f"{column}51"] = f"city{c + 1}"
        d[f"{column}52"] = c + 1
    sheet = wb.create_sheet("C")
    charts: list[Any] = []
    for column in MIXED:
        chart = LineChart()
        chart.add_data(
            Reference(d, min_col=ord(column) - 64, min_row=1, max_row=6), titles_from_data=True
        )
        chart.title = f"mixed {column}"
        charts.append(chart)
    for row in (20, 21):
        chart = BarChart()
        series = Series(Reference(d, min_col=2, min_row=2, max_row=6))
        series.tx = SeriesLabel(strRef=StrRef(f"'D'!$A${row}:$C${row}"))
        chart.series.append(series)
        chart.title = f"name {row}"
        charts.append(chart)
    chart = BarChart()
    chart.add_data(Reference(d, min_col=5, min_row=30, max_row=34))
    chart.set_categories(Reference(d, min_col=1, max_col=3, min_row=30, max_row=34))
    chart.title = "categories 3x5"
    charts.append(chart)
    chart = BarChart()
    chart.add_data(Reference(d, min_col=1, max_col=5, min_row=43, max_row=43), from_rows=True)
    chart.set_categories(Reference(d, min_col=1, max_col=5, min_row=40, max_row=42))
    chart.title = "categories 5x3"
    charts.append(chart)
    chart = BarChart()
    chart.add_data(Reference(d, min_col=2, max_col=9, min_row=52, max_row=52), from_rows=True)
    chart.set_categories(Reference(d, min_col=2, max_col=9, min_row=50, max_row=51))
    chart.title = "levels by rows"
    charts.append(chart)
    for n, chart in enumerate(charts):
        sheet.add_chart(chart, f"{'AJ'[n % 2]}{1 + 16 * (n // 2)}")
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def record(platform: str, results: Path) -> Path:
    from capture.chart_read import rows
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {c: results / "artifacts" / f"{c}.xlsx" for c in CASES}
        head = (
            f"# capture/chart_shapes.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        )
        target = folder / "windows" / "chart_shapes.tsv"
    else:
        files = {c: results / f"shapes_{c}_mac.xlsx" for c in CASES}
        head = "# capture/chart_shapes.py mac; Excel for Mac"
        target = folder / "chart_shapes_mac.tsv"
    lines = [head] + [f"{c}\t{line}" for c, path in files.items() for line in rows(path)]
    target.write_text(
        "case\tpart\twhere\tfield\tvalues\n" + "\n".join(lines) + "\n", encoding="utf-8"
    )
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "job", "mac", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.chart_caches import _job, _mac
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if args.action == "base":
        base(folder / BASE)
        print(folder / BASE)
    elif args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        made = _job(stamp, "chart-shapes", BASE, CASES)
        print(write_job(Path(args.paths[0]), made, [folder / BASE]))
    elif args.action == "mac":
        _mac(folder / BASE, CASES, "shapes")
    else:
        print(record(args.paths[0], Path(args.paths[1])))


if __name__ == "__main__":
    main()
