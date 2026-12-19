"""What formats a chart's caches take from blank cells and from texts, on both platforms.

    uv run python -m capture.chart_cache_formats base                 # into tests/captures/
    uv run python -m capture.chart_cache_formats job DIR              # Windows job: every case
    uv run python -m capture.chart_cache_formats mac                  # drive Excel for Mac
    uv run python -m capture.chart_cache_formats record PLATFORM RESULTS

The base (built with openpyxl, which writes charts without caches): sheet ``D`` holds columns of
numbers with a number format a cell (``COLUMNS``), blank cells first, second, last or everywhere,
formatted or not, one under a column's own format; a column of built-in format 22 (a date with a
time); labels and series names whose formats show a text otherwise than it is (``TEXTS``: spaces
around it, other characters, nothing at all); sheet ``C`` a line chart over each. Each case
(``CASES``) opens a copy, makes its edits by the object model and saves: ``none`` shows the caches
Excel writes from nothing, ``edit`` a cell of each range changed. ``capture.chart_read`` records
every chart part. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
from pathlib import Path
from typing import Any

BASE = "chart_cache_formats_base.xlsx"
# each column's cells, rows 2 to 7: whether it has a value, and its format (None: no cell format)
COLUMNS: dict[str, list[tuple[bool, str | None]]] = {
    # blank second, unformatted or formatted: the first's format, the next value's, its own
    "B": [(True, "0.0"), (False, None), (True, "0.00"), (True, "0%"), (True, "0%"), (True, "0%")],
    "C": [(True, "0.0"), (False, "0.000"), (True, "0.00"), (True, "0%"), (True, "0%"),
          (True, "0%")],
    # two blanks first: the first value's format, or the second's
    "D": [(False, None), (False, None), (True, "0.0"), (True, "0.00"), (True, "0%"),
          (True, "0%")],
    "E": [(False, "0.000"), (False, "0.000"), (True, "0.0"), (True, "0.00"), (True, "0%"),
          (True, "0%")],
    # no value at all, formatted cell by cell, and by its column (the cells not in the file)
    "F": [(False, "0.0"), (False, "0.00"), (False, "0%"), (False, "0%"), (False, "0%"),
          (False, "0%")],
    "G": [(False, None)] * 6,
    # values that end in blanks, and one value alone
    "H": [(True, "0.0"), (True, "0.00"), (True, "0%"), (False, None), (False, "0%"),
          (False, None)],
    "I": [(False, None), (False, None), (False, None), (True, "0.0"), (False, "0.00"),
          (False, None)],
}  # fmt: skip
COLUMN_FORMAT = ("G", "0.000")
# a label or a name, and its format
TEXTS = [
    ("plain", "General"), ("padded", "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)"),
    ("marked", '0;0;0;"<"@">"'), ("numbers", "#,##0.00"), ("hidden", ";;;"),
    (12.5, "0.00"), ("last", ";;;"),
]  # fmt: skip
CASES: dict[str, list[dict[str, Any]]] = {
    "none": [],
    "edit": [
        *({"op": "write", "range": f"D!{c}5", "values": [[7.5]]} for c in "BCDEHI"),
        {"op": "write", "range": "D!J3", "values": [[45000.5]]},
        {"op": "write", "range": "D!A22", "values": [["spaced"]]},
        {"op": "write", "range": "D!B30", "values": [["boxed"]]},
        {"op": "write", "range": "D!C30", "values": [["signed"]]},
    ],
}


def base(path: Path) -> None:
    import openpyxl
    from openpyxl.chart import LineChart, Reference, Series
    from openpyxl.chart.data_source import StrRef
    from openpyxl.chart.series import SeriesLabel

    wb = openpyxl.Workbook()
    d = wb.active
    d.title = "D"
    for column, cells in COLUMNS.items():
        d[f"{column}1"] = f"values {column}"
        for k, (filled, code) in enumerate(cells):
            if filled or code is not None:
                cell = d[f"{column}{k + 2}"]
                cell.number_format = code or "General"
                cell.value = k + 1.5 if filled else None
    d.column_dimensions[COLUMN_FORMAT[0]].number_format = COLUMN_FORMAT[1]
    d["J1"] = "times"
    for k in range(6):
        d[f"J{k + 2}"] = 44900.25 + k
        d[f"J{k + 2}"].number_format = "m/d/yy h:mm"  # built-in 22
    for k, (text, code) in enumerate(TEXTS):  # labels, and the same cells as names along a row
        for cell in (d[f"A{21 + k}"], d.cell(30, 1 + k)):
            cell.value, cell.number_format = text, code
        d[f"K{21 + k}"] = k + 1
    sheet = wb.create_sheet("C")
    charts = []
    for column in [*COLUMNS, "J"]:
        chart = LineChart()
        chart.add_data(
            Reference(d, min_col=ord(column) - 64, min_row=1, max_row=7), titles_from_data=True
        )
        if column == "J":
            chart.set_categories(Reference(d, min_col=10, min_row=2, max_row=7))
        chart.title = f"column {column}"
        charts.append(chart)
    chart = LineChart()
    chart.add_data(Reference(d, min_col=11, min_row=21, max_row=27))
    chart.set_categories(Reference(d, min_col=1, min_row=21, max_row=27))
    chart.title = "labels"
    charts.append(chart)
    chart = LineChart()
    for k in range(len(TEXTS)):
        series = Series(Reference(d, min_col=11, min_row=21, max_row=27))
        series.tx = SeriesLabel(strRef=StrRef(f"'D'!${chr(65 + k)}$30"))
        chart.series.append(series)
    chart.title = "names"
    charts.append(chart)
    for n, chart in enumerate(charts):
        sheet.add_chart(chart, f"{'AJ'[n % 2]}{1 + 16 * (n // 2)}")
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def record(platform: str, results: Path) -> Path:
    from capture.chart_read import rows
    from capture.excel import ROOT, headed, mac_head

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {c: results / "artifacts" / f"{c}.xlsx" for c in CASES}
        head = (
            f"# capture/chart_cache_formats.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        )
        target = folder / "windows" / "chart_cache_formats.tsv"
    else:
        files = {c: results / f"cache_formats_{c}_mac.xlsx" for c in CASES}
        head = mac_head("chart_cache_formats.py mac", results, "cache_formats")
        target = folder / "chart_cache_formats_mac.tsv"
    lines = [head] + [f"{c}\t{line}" for c, path in files.items() for line in rows(path)]
    target.write_text(headed("case\tpart\twhere\tfield\tvalues", lines), encoding="utf-8")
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
        made = _job(stamp, "chart-cache-formats", BASE, CASES)
        made["purpose"] = "xlcraft charts: the formats a chart's caches take from blanks and texts"
        print(write_job(Path(args.paths[0]), made, [folder / BASE]))
    elif args.action == "mac":
        _mac(folder / BASE, CASES, "cache_formats")
    else:
        print(record(args.paths[0], Path(args.paths[1])))


if __name__ == "__main__":
    main()
