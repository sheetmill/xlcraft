"""What Excel writes when charts are copied with their sheet, or copied or moved with a block.

    uv run python -m capture.chart_copy base             # the base, into tests/captures/
    uv run python -m capture.chart_copy mac              # drive Excel for Mac
    uv run python -m capture.chart_copy job DIR          # Windows job, on the base
    uv run python -m capture.chart_copy record PLATFORM RESULTS

The base (``chart_copy_base.xlsx``, built with xlcraft): sheets ``Data`` and ``Other``, each with
its data. ``Data`` shows ``Own`` (its own cells, its title a cell of the sheet), ``Chart 2`` (the
other sheet's cells) and ``Chart 3`` (a series of each sheet); ``Other`` shows ``Chart 1``
(``Data``'s cells). Each case (``CASES``) copies a sheet (``copy_sheet``; AppleScript's ``copy
worksheet``), or copies or cuts a block holding a chart, its data, both or the chart's corner alone
(``copy_range``, ``cut_range``; ``copy range``, ``cut range``), and saves. Recorded: the sheets'
names, and every drawing, chart and relationship part of them, whole. Nothing here drives Excel
unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import zipfile
from pathlib import Path
from typing import Any

from capture.chart_combo import record, run_mac

BASE = "chart_copy_base.xlsx"
# case: its acts: ("sheet", source, after), ("copy" or "cut", block, destination)
CASES: dict[str, list[tuple[str, str, str]]] = {
    "none": [],
    "sheet_data": [("sheet", "Data", "Other")],
    "sheet_other": [("sheet", "Other", "Other")],
    "sheet_twice": [("sheet", "Data", "Other"), ("sheet", "Data", "Other")],
    "copy_both": [("copy", "Data!A1:M18", "Data!A60")],
    "copy_chart": [("copy", "Data!E1:M18", "Data!P1")],
    "copy_corner": [("copy", "Data!E1:G6", "Data!P1")],
    "copy_both_across": [("copy", "Data!A1:M18", "Other!P30")],
    "copy_chart_across": [("copy", "Data!E1:M18", "Other!P30")],
    "copy_far_across": [("copy", "Data!E19:M36", "Other!P30")],
    "copy_data": [("copy", "Data!A1:C8", "Data!A60")],
    "cut_both": [("cut", "Data!A1:M18", "Data!A60")],
    "cut_chart": [("cut", "Data!E1:M18", "Data!P1")],
    "cut_both_across": [("cut", "Data!A1:M18", "Other!P30")],
    "cut_chart_across": [("cut", "Data!E1:M18", "Other!P30")],
}


def base(path: Path) -> None:
    import xlcraft
    from xlcraft import ChartSeries

    with xlcraft.new(now=dt.datetime(2026, 12, 18, 9, 0)) as book:
        book.rename_sheet("Sheet1", "Data")
        book.create_sheet("Other")
        data, other = book["Data"], book["Other"]
        names = ["North", "South", "East", "West", "Central", "Coast", "Hills"]
        data.set_values(
            "A1", [["Region", "Q1", "Q2"]] + [[n, 10 + k, 20 + k] for k, n in enumerate(names)]
        )
        other.set_values("A1", [["Kind", "Count"]] + [[n, 5 + k] for k, n in enumerate("ABCDE")])
        data.add_chart("E2", "column", "A1:C8", title="=Data!A1", name="Own")
        data.add_chart("E20", "line", "Other!A1:B6")
        data.add_chart("E38", "column", series=[
            ChartSeries("B2:B6", categories="A2:A6", name="=Data!B1"),
            ChartSeries("Other!B2:B6", categories="A2:A6", name="=Other!B1"),
        ])  # fmt: skip
        other.add_chart("E2", "column", "Data!A1:C8")
        book.save(path)


def _windows(act: tuple[str, str, str]) -> dict[str, Any]:
    kind, source, to = act
    if kind == "sheet":
        return {"op": "copy_sheet", "sheet": source, "after": to}
    return {"op": f"{kind}_range", "range": source, "destination": to}


def _mac(act: tuple[str, str, str]) -> list[str]:
    kind, source, to = act
    if kind == "sheet":
        return [f'copy worksheet (worksheet "{source}" of active workbook) after '
                f'(worksheet "{to}" of active workbook)']  # fmt: skip
    (s_sheet, s_ref), (d_sheet, d_ref) = source.split("!"), to.split("!")
    s_ws, d_ws = (f'worksheet "{s}" of active workbook' for s in (s_sheet, d_sheet))
    if kind == "copy":
        return [f'copy range (range "{s_ref}" of {s_ws}) destination (range "{d_ref}" of {d_ws})']
    return [f'cut range (range "{s_ref}" of {s_ws})',
            f'paste worksheet ({d_ws}) destination (range "{d_ref}" of {d_ws})']  # fmt: skip


def _rows(path: Path) -> list[str]:
    """The sheets' names, then each chart, drawing and relationship part, on one line."""
    with zipfile.ZipFile(path) as z:
        names = re.findall(r'<sheet name="([^"]+)"', z.read("xl/workbook.xml").decode())
        parts = sorted(n for n in z.namelist() if re.match(r"xl/(charts|drawings)/", n)
                       or re.match(r"xl/worksheets/_rels/", n))  # fmt: skip
        return ["sheets\t\t" + " ".join(names)] + [
            f"part\t{n}\t" + re.sub(r"[\r\n]+", " ", z.read(n).decode()).strip() for n in parts
        ]


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "mac", "job", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    source = ROOT / "tests" / "captures" / BASE
    if args.action == "base":
        base(source)
    elif args.action == "mac":
        run_mac("chart_copy", source, {c: [s for a in acts for s in _mac(a)]
                                       for c, acts in CASES.items()})  # fmt: skip
    elif args.action == "job":
        from capture.accept import write_job
        from capture.chart_caches import _job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        steps = {c: [_windows(a) for a in acts] for c, acts in CASES.items()}
        made = _job(stamp, "chart-copy", BASE, steps)
        made["purpose"] = "xlcraft charts: charts copied with a sheet, copied or moved with a block"
        print(write_job(Path(args.paths[0]), made, [source]))
    else:
        print(record("chart_copy", args.paths[0], Path(args.paths[1]), list(CASES),
                     "kind\tpart\tvalue", _rows))  # fmt: skip


if __name__ == "__main__":
    main()
