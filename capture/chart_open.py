"""Charts xlcraft inserts, opened and saved by Excel: no repair, and the parts as written.

    uv run python -m capture.chart_open base          # the base, into tests/captures/
    uv run python -m capture.chart_open job DIR       # Windows job: open (repairs refused), save
    uv run python -m capture.chart_open mac           # drive Excel for Mac
    uv run python -m capture.chart_open record PLATFORM RESULTS

The base (``chart_open_base.xlsx``): ``chart_data_rule``'s base with charts ``Sheet.add_chart``
inserts (``CHARTS``): each kind, the groupings, a typed title, a title from a cell, none,
legends right, left, at the top, automatic and none, dates as categories, text as a scatter
chart's x values, a hidden row, a chart's size.
Windows opens it with repairs refused (the job format's ``open`` with ``repair: refuse``) and saves
a copy; the Mac opens it and saves. ``capture.chart_read`` records every chart part of the
copy; the base is compared with it by the test. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
from pathlib import Path
from typing import Any

BASE = "chart_open_base.xlsx"
# the cell, kind, range and arguments of each chart
CHARTS: list[tuple[str, str, str, dict[str, Any]]] = [
    ("K1", "column", "A1:C8", {}),
    ("K17", "column", "A1:C8", {"grouping": "percent_stacked"}),
    ("K33", "line", "A1:C8", {"grouping": "stacked", "title": "Sales"}),
    ("K49", "pie", "A1:B8", {"title": "Data!A1"}),
    ("K65", "scatter", "A1:C8", {"legend": "right"}),
    ("T1", "column", "A10:H12", {"grouping": "stacked", "title": None, "legend": "top"}),
    ("T17", "line", "A36:C40", {"legend": None}),
    ("T33", "column", "A69:C74", {"width": 240, "height": 144}),
    ("T49", "bar", "A18:C22", {"legend": "left", "name": "Regions"}),
]


def base(path: Path) -> None:
    import xlcraft
    from capture.excel import ROOT

    source = ROOT / "tests" / "captures" / "chart_data_rule_base.xlsx"
    with xlcraft.open(source) as book:
        for cell, kind, data, given in CHARTS:
            book["Data"].add_chart(cell, kind, data, **given)
        book.save(path)


def job(stamp: str) -> dict[str, Any]:
    from capture.chart_caches import _job

    made = _job(stamp, "chart-open", BASE, {"saved": []})
    made["purpose"] = "xlcraft charts: charts xlcraft inserts, opened and saved by Excel"
    made["workbooks"][0]["steps"][0]["repair"] = "refuse"
    return made


def mac() -> None:
    from capture.excel import BUILD, CONTAINER, ROOT, note_run
    from capture.keys_probe import osascript

    note_run("chart_open")
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "chart_open_saved_mac.xlsx"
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
    (BUILD / "chart_open_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1))


def record(platform: str, results: Path) -> Path:
    from capture.chart_read import rows
    from capture.excel import ROOT, headed, mac_head

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        saved = results / "artifacts" / "saved.xlsx"
        head = (
            f"# capture/chart_open.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        )
        target = folder / "windows" / "chart_open.tsv"
    else:
        saved = results / "chart_open_saved_mac.xlsx"
        head = mac_head("chart_open.py mac", results, "chart_open")
        target = folder / "chart_open_mac.tsv"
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
