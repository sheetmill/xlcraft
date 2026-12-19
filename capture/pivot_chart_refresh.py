"""A pivot chart's references and caches after its pivot table is refreshed, on both platforms.

    uv run python -m capture.pivot_chart_refresh base          # the base, into tests/captures/
    uv run python -m capture.pivot_chart_refresh job DIR       # Windows job: every case
    uv run python -m capture.pivot_chart_refresh mac           # drive Excel for Mac
    uv run python -m capture.pivot_chart_refresh record PLATFORM RESULTS

The base (built with xlcraft; its two pivot charts written in as parts, as ``pivot_whole``'s):
sheet ``Data`` holds twelve rows of regions, days and amounts; ``P`` the pivot table ``PT``
(regions as rows, the sum of amounts) with a pivot chart of it below it, and ``G`` a second pivot
chart of ``PT``. Each case (``CASES``) changes the source by the object model (the job format's
``write``; AppleScript's ``set value``), refreshes the table (``refresh_pivot``; ``refresh
table``) and saves: ``none`` neither; ``grow`` gives a fifth region (the table one row longer);
``shrink`` takes one away (one row shorter); ``rename`` renames a region (its item's place
changes). ``capture.chart_read`` records every chart part as saved, ``pivotSource`` included.
Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
from pathlib import Path
from typing import Any

BASE = "pivot_chart_refresh_base.xlsx"
_REFRESH = {"op": "refresh_pivot", "pivot": "PT"}
CASES: dict[str, list[dict[str, Any]]] = {
    "none": [],
    "grow": [{"op": "write", "range": "Data!A2", "values": [["Central"]]}, _REFRESH],
    "shrink": [
        *({"op": "write", "range": f"Data!A{r}", "values": [["North"]]} for r in (5, 9, 13)),
        _REFRESH,
    ],
    "rename": [
        *({"op": "write", "range": f"Data!A{r}", "values": [["Alpha"]]} for r in (3, 7, 11)),
        _REFRESH,
    ],
}


def base(path: Path) -> None:
    import xlcraft
    from capture.pivot_whole import _add_pivot_charts

    with xlcraft.new(now=dt.datetime(2026, 12, 17, 9, 0)) as book:
        book.rename_sheet("Sheet1", "Data")
        regions = ["North", "South", "East", "West"]
        book["Data"].set_values(
            "A1",
            [["Region", "Day", "Amount"]]
            + [
                [regions[k % 4], dt.datetime(2026, 1 + k % 3, 1 + k), 10 * (k + 1)]
                for k in range(12)
            ],
        )
        book.create_sheet("P")
        book.create_sheet("G")
        book["P"].add_pivot_table(
            "Data!A1:C13", "A3", rows=["Region"], values=[("Amount", "sum")], name="PT"
        )
        book.save(path)
    # the table's items in rows 4 to 7 (East, North, South, West), the grand total in row 8
    _add_pivot_charts(path, [("P", "PT", "P", 4, 7, 4, 10), ("G", "PT", "P", 4, 7, 2, 2)], BASE)


def job(stamp: str) -> dict[str, Any]:
    from capture.chart_caches import _job

    made = _job(stamp, "pivot-chart-refresh", BASE, CASES)
    made["purpose"] = "xlcraft charts: a pivot chart's references and caches after a refresh"
    return made


def _mac_lines(step: dict[str, Any]) -> list[str]:
    ws = 'worksheet "{}" of active workbook'
    if step["op"] == "refresh_pivot":
        return [f'refresh table (pivot table "{step["pivot"]}" of {ws.format("P")})']
    sheet, ref = step["range"].split("!")
    value = step["values"][0][0]
    return [f'set value of range "{ref}" of {ws.format(sheet)} to "{value}"']


def mac() -> None:
    from capture.excel import BUILD, CONTAINER, ROOT, note_run
    from capture.keys_probe import osascript

    note_run("pcrefresh")
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / BASE
    log: dict[str, list[str]] = {}
    osascript('tell application "Microsoft Excel"\nset display alerts to false\nend tell')
    for case, steps in CASES.items():
        path = CONTAINER / f"pcrefresh_{case}_mac.xlsx"
        shutil.copy(source, path)
        osascript(
            'tell application "Microsoft Excel"\nactivate\n'
            f'open workbook workbook file name "{path}" update links do not update links\n'
            "delay 1\nend tell"
        )
        for step in steps:
            for line in _mac_lines(step):
                r = osascript(f'tell application "Microsoft Excel"\n{line}\nend tell')
                log.setdefault(case, []).append(f"{r.returncode} {r.stderr.strip()[:160]}")
        osascript(
            'tell application "Microsoft Excel"\nsave active workbook\n'
            "close active workbook saving no\nend tell"
        )
        shutil.copy(path, BUILD / path.name)
    osascript('tell application "Microsoft Excel"\nset display alerts to true\nend tell')
    (BUILD / "pcrefresh_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:3000])


def record(platform: str, results: Path) -> Path:
    from capture.chart_read import rows
    from capture.excel import ROOT, headed, mac_head

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {c: results / "artifacts" / f"{c}.xlsx" for c in CASES}
        head = (
            f"# capture/pivot_chart_refresh.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        )
        target = folder / "windows" / "pivot_chart_refresh.tsv"
    else:
        files = {c: results / f"pcrefresh_{c}_mac.xlsx" for c in CASES}
        head = mac_head("pivot_chart_refresh.py mac", results, "pcrefresh")
        target = folder / "pivot_chart_refresh_mac.tsv"
    lines = [head] + [f"{c}\t{line}" for c, path in files.items() for line in rows(path)]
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
