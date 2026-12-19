"""What Excel writes when a combination's secondary value axis, or the chart around it, is changed.

    uv run python -m capture.chart_combo base             # the base, into tests/captures/
    uv run python -m capture.chart_combo mac              # drive Excel for Mac
    uv run python -m capture.chart_combo job DIR          # Windows job, on the base
    uv run python -m capture.chart_combo record PLATFORM RESULTS

The base (``chart_combo_base.xlsx``, built with xlcraft): a sheet ``Data`` with a column chart
``Combo`` whose second series is a line on a secondary axis. Each case (``CASES``) opens it, makes
one change through the object model (the job format's ``chart_axis``; AppleScript) and saves;
``none`` changes nothing. Recorded: the chart's part as saved, whole. Nothing here drives Excel
unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
from collections.abc import Callable
from pathlib import Path
from typing import Any

from capture.chart_change import charts

BASE = "chart_combo_base.xlsx"
_SECOND = "(get axis c axis type value axis which axis secondary axis)"
_FIRST = "(get axis c axis type value axis which axis primary axis)"
_CATEGORY = "(get axis c axis type category axis which axis primary axis)"
# case: the settings of chart_axis (Windows; none: the Mac alone) and the Mac's statements
CASES: dict[str, tuple[dict[str, Any], list[str]]] = {
    "none": ({}, []),
    "second_min": ({"minimum_scale": 5}, [f"set minimum scale of {_SECOND} to 5"]),
    "second_max": ({"maximum_scale": 40}, [f"set maximum scale of {_SECOND} to 40"]),
    "second_units": (
        {"major_unit": 10, "minor_unit": 2.5},
        [f"set major unit of {_SECOND} to 10", f"set minor unit of {_SECOND} to 2.5"],
    ),
    "second_format": (
        {"number_format": "0.0"},
        [f'set number format of tick labels of {_SECOND} to "0.0"'],
    ),
    "second_reversed": (
        {"reverse_plot_order": True},
        [f"set reverse plot order of {_SECOND} to true"],
    ),
    "second_deleted": (
        {},
        ["set has axis c axis exists false axis type value axis axis group secondary axis"],
    ),
    "first_min": (
        {"group": "primary", "minimum_scale": 5},
        [f"set minimum scale of {_FIRST} to 5"],
    ),
    "category_reversed": (
        {"group": "primary", "axis": "category", "reverse_plot_order": True},
        [f"set reverse plot order of {_CATEGORY} to true"],
    ),
    "category_text": (
        {"group": "primary", "axis": "category", "category_type": "category"},
        [f"set category type of {_CATEGORY} to category scale"],
    ),
    "gap_width": ({}, ["set gap width of column group 1 of c to 50"]),
    "legend_top": ({}, ["set position of legend object of c to legend position top"]),
}


def base(path: Path) -> None:
    import xlcraft
    from xlcraft import ChartSeries

    with xlcraft.new(now=dt.datetime(2026, 12, 18, 9, 0)) as book:
        book.rename_sheet("Sheet1", "Data")
        sheet = book["Data"]
        names = ["North", "South", "East", "West"]
        rows = [[n, 10 + 3 * k, 24 - 2 * k] for k, n in enumerate(names)]
        sheet.set_values("A1", [["Region", "Q1", "Q2"], *rows])
        sheet.add_chart("F1", "column", name="Combo", title="Sales", series=[
            ChartSeries("B2:B5", categories="A2:A5", name="=Data!B1"),
            ChartSeries("C2:C5", categories="A2:A5", name="=Data!C1", kind="line", secondary=True),
        ])  # fmt: skip
        book.save(path)


def run_mac(suite: str, source: Path, cases: dict[str, list[str]]) -> None:
    """Each case's statements in Excel for Mac, on a copy of ``source`` it then saves."""
    from capture.excel import BUILD, CONTAINER, note_run
    from capture.keys_probe import osascript

    note_run(suite)
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, list[str]] = {}
    for case, statements in cases.items():
        path = CONTAINER / f"{suite}_{case}_mac.xlsx"
        shutil.copy(source, path)
        for script in (
            'tell application "Microsoft Excel"\nset display alerts to false\nactivate\n'
            f'open workbook workbook file name "{path}" update links do not update links\n'
            "delay 1\nend tell",
            *(f'tell application "Microsoft Excel"\n{s}\nend tell' for s in statements),
            'tell application "Microsoft Excel"\nsave active workbook\n'
            "close active workbook saving no\nset display alerts to true\nend tell",
        ):
            r = osascript(script)
            log.setdefault(case, []).append(f"{r.returncode} {(r.stdout + r.stderr).strip()[:200]}")
        shutil.copy(path, BUILD / path.name)
    (BUILD / f"{suite}_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps({k: [x for x in v if x[0] != "0"] for k, v in log.items()}, indent=1))


def record(
    suite: str,
    platform: str,
    results: Path,
    cases: list[str],
    columns: str,
    rows: Callable[[Path], list[str]],
) -> Path:
    """Write a suite's recording from a job's results or a Mac run's build folder."""
    from capture.excel import ROOT, mac_head

    folder = ROOT / "tests" / "captures"
    refused: dict[str, str] = {}
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {c: results / "artifacts" / f"{c}.xlsx" for c in cases}
        head = (
            f"# capture/{suite}.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        )
        target = folder / "windows" / f"{suite}.tsv"
    else:
        files = {c: results / f"{suite}_{c}_mac.xlsx" for c in cases}
        head = mac_head(f"{suite}.py mac", results, suite)
        target = folder / f"{suite}_mac.tsv"
        log = json.loads((results / f"{suite}_mac_log.json").read_text(encoding="utf-8"))
        refused = {c: " ".join(x.split()) for c in cases for x in log[c][1:-1] if x[0] != "0"}
    lines = [head, f"case\t{columns}"]
    for case, path in files.items():
        if case in refused:
            lines.append(f"{case}\trefused\t{refused[case]}")
        elif not path.exists():
            lines.append(f"{case}\tnot saved\t")
        else:
            lines += [f"{case}\t{row}" for row in rows(path)]
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def _rows(path: Path) -> list[str]:
    return [f"part\t{charts(path)['Combo']}"]


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "mac", "job", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    source = ROOT / "tests" / "captures" / BASE
    windows = {c: given for c, (given, _) in CASES.items() if given or c == "none"}
    if args.action == "base":
        base(source)
    elif args.action == "mac":
        head = 'set c to chart of chart object "Combo" of worksheet "Data" of active workbook\n'
        run_mac("chart_combo", source, {c: [head + s for s in ss] for c, (_, ss) in CASES.items()})
    elif args.action == "job":
        from capture.accept import write_job
        from capture.chart_caches import _job

        at = {"op": "chart_axis", "sheet": "Data", "chart": "Combo", "axis": "value",
              "group": "secondary"}  # fmt: skip
        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        steps = {c: [{**at, **given}] if given else [] for c, given in windows.items()}
        made = _job(stamp, "chart-combo", BASE, steps)
        made["purpose"] = "xlcraft charts: what changes to a combination's axes write"
        print(write_job(Path(args.paths[0]), made, [source]))
    else:
        platform = args.paths[0]
        cases = list(windows if platform == "windows" else CASES)
        print(record("chart_combo", platform, Path(args.paths[1]), cases, "kind\tvalue", _rows))


if __name__ == "__main__":
    main()
