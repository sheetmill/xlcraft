"""Area, doughnut, radar and stock charts xlcraft makes, opened and saved by Excel: no repair.

    uv run python -m capture.chart_kinds_open base          # the base, into tests/captures/
    uv run python -m capture.chart_kinds_open job DIR       # Windows job: open, no repair, save
    uv run python -m capture.chart_kinds_open mac           # drive Excel for Mac
    uv run python -m capture.chart_kinds_open record PLATFORM RESULTS

The base (``chart_kinds_open_base.xlsx``): ``chart_kinds_insert``'s base with the charts
``Sheet.add_chart`` makes of the four kinds (``charts``): each as inserted, a stacked area chart
with data labels, a doughnut without a legend or title, a radar chart without its value axis's
gridlines and with a legend at the right and a typed title, two stock charts (dates and day
names, one with data labels), and a pie without a legend; then a chart sheet of a radar chart,
and the area chart changed (a typed title, its legend at the top). As ``capture.chart_open``:
Windows opens it with repairs refused and saves a copy, the Mac opens it and saves;
``capture.chart_read`` records every chart part of the copy. Nothing here drives Excel unless
told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
from pathlib import Path
from typing import Any

BASE = "chart_kinds_open_base.xlsx"


def charts() -> list[tuple[str, str, str, dict[str, Any]]]:
    """The cell, kind, range and arguments of each chart."""
    from xlcraft import ChartAxis, DataLabels

    shown = DataLabels(value=True)
    return [
        ("K1", "area", "A1:C8", {}),
        ("K17", "area", "A1:C8", {"grouping": "stacked", "data_labels": shown}),
        ("K33", "doughnut", "A50:A55", {}),
        ("K49", "doughnut", "A48:E48", {"legend": None, "title": None}),
        ("K65", "radar", "A1:C8", {}),
        ("K81", "radar", "A10:H12", {"value_axis": ChartAxis(major_gridlines=False),
                                     "legend": "right", "title": "Sales"}),
        ("K97", "stock", "A77:D81", {}),
        ("K113", "stock", "A83:D87", {"data_labels": shown}),
        ("K129", "pie", "A50:A55", {"legend": None}),
    ]  # fmt: skip


def base(path: Path) -> None:
    import xlcraft
    from capture.excel import ROOT

    source = ROOT / "tests" / "captures" / "chart_kinds_insert_base.xlsx"
    with xlcraft.open(source, now=dt.datetime(2026, 12, 20, 9, 0)) as book:
        for cell, kind, data, given in charts():
            book["Data"].add_chart(cell, kind, data, **given)
        book.add_chart_sheet("Chart1", "radar", "Data!A1:C8", activate=False)
        book["Data"].change_chart("Chart 1", title="Regions", legend="top")
        book.save(path)


def job(stamp: str) -> dict[str, Any]:
    from capture.chart_caches import _job

    made = _job(stamp, "chart-kinds-open", BASE, {"saved": []})
    made["purpose"] = "xlcraft charts: area, doughnut, radar and stock charts opened and saved"
    made["workbooks"][0]["steps"][0]["repair"] = "refuse"
    return made


def mac() -> None:
    from capture.excel import BUILD, CONTAINER, ROOT, note_run
    from capture.keys_probe import osascript

    note_run("chart_kinds_open")
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "chart_kinds_open_saved_mac.xlsx"
    shutil.copy(ROOT / "tests" / "captures" / BASE, path)
    log = []
    for script in (
        'tell application "Microsoft Excel"\nset display alerts to false\nactivate\n'
        f'open workbook workbook file name "{path}" update links do not update links\n'
        "delay 3\nend tell",
        'tell application "Microsoft Excel" to get name of active workbook',
        'tell application "Microsoft Excel" to get count of chart objects of worksheet "Data" '
        "of active workbook",
        'tell application "Microsoft Excel"\nsave active workbook\nclose active workbook saving '
        "no\nset display alerts to true\nend tell",
    ):
        r = osascript(script)
        log.append(f"{r.returncode} {(r.stdout + r.stderr).strip()[:200]}")
    shutil.copy(path, BUILD / path.name)
    (BUILD / "chart_kinds_open_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1))


def record(platform: str, results: Path) -> Path:
    from capture.chart_read import rows
    from capture.excel import ROOT, headed, mac_head

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        saved = results / "artifacts" / "saved.xlsx"
        head = (
            f"# capture/chart_kinds_open.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        )
        target = folder / "windows" / "chart_kinds_open.tsv"
    else:
        saved = results / "chart_kinds_open_saved_mac.xlsx"
        head = mac_head("chart_kinds_open.py mac", results, "chart_kinds_open")
        target = folder / "chart_kinds_open_mac.tsv"
    lines = [head] + [
        f"saved\t{line}" for line in (rows(saved) if saved.exists() else ["not saved"])
    ]
    target.write_text(headed("case\tpart\twhere\tfield\tvalues", lines), encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "job", "mac", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if args.action == "base":
        base(folder / BASE)
        print(folder / BASE)
    elif args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.paths[0]), job(stamp), [folder / BASE]))
    elif args.action == "mac":
        mac()
    else:
        print(record(args.paths[0], Path(args.paths[1])))


if __name__ == "__main__":
    main()
