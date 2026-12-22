"""A radar chart's axes deleted, and a number format given to a date axis, as Excel does them.

    uv run python -m capture.chart_axis_more job DIR       # Windows job: every case
    uv run python -m capture.chart_axis_more mac           # drive Excel for Mac
    uv run python -m capture.chart_axis_more record PLATFORM RESULTS

On ``chart_kinds_insert``'s base (``capture.chart_kinds_insert``). Each case inserts a chart as
that capture does, the first of its gallery, then changes one axis (``CASES``).

A radar chart's category axis, value axis or both are deleted. On Windows the value axis goes by
Chart Design > Add Chart Element > Axes > Primary Vertical (key tips Alt, JC, A, X, V). That menu
offers nothing else for a radar chart, so the category axis is selected as Category Labels in
Format > Chart Elements and deleted by the Delete key. On the Mac ``has axis`` is set false through
AppleScript, as xlio's capture ``chart_features`` deletes an axis.

A column, line, area and stock chart over dates has its date axis given the number format
``d-mmm``, through ``TickLabels.NumberFormat``, which the Format Axis pane's Number section sets:
the job format's ``chart_axis`` on Windows, AppleScript's ``number format of tick labels`` on the
Mac, as xlio's ``axis_val_format``.

Every chart part is recorded whole, as ``chart_kinds_insert`` records it. Nothing here drives
Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
from pathlib import Path
from typing import Any

from capture.chart_kinds_insert import BASE, KINDS

FORMAT = "d-mmm"
_W = {"wait": 1}
_ADD = [{"key": "alt"}, "JC", _W, "A", _W, "X", _W]  # Chart Design > Add Chart Element > Axes
# a radar chart's Axes menu has Primary Vertical alone: its category axis is selected in Format >
# Chart Elements (Alt+Down opens the list; Category Labels is the item above Chart Area) and
# deleted by the Delete key
_LABELS = [
    {"key": "alt"},
    _W,
    "J",
    _W,
    "A",
    _W,
    "E",
    {"wait": 2},
    {"chord": ["alt", "down"]},
    {"wait": 2},
    {"key": "up"},
    _W,
    {"key": "enter"},
    {"wait": 2},
    {"key": "delete"},
    _W,
]
_COLUMN = (["C1", {"wait": 2}], "Column")
_LINE = (["N1", {"wait": 2}], "Line")
# case: the range, the kind's insert (keys after Alt, N; the Mac's Insert > Chart item), then the
# change: Windows keys after the insert, or a chart_axis step's fields; the Mac's statements on c
CASES: dict[str, tuple[str, tuple[list[Any], str], list[Any] | dict[str, Any], str]] = {
    "radar_delete_category": ("A1:C8", KINDS["radar"], _LABELS,
                              "set has axis c axis exists false axis type category axis axis "
                              "group primary axis\n"),
    "radar_delete_value": ("A1:C8", KINDS["radar"], [*_ADD, "V", _W],
                           "set has axis c axis exists false axis type value axis axis group "
                           "primary axis\n"),
    "radar_delete_both": ("A1:C8", KINDS["radar"], [*_LABELS, *_ADD, "V", _W],
                          "set has axis c axis exists false axis type category axis axis group "
                          "primary axis\nset has axis c axis exists false axis type value axis "
                          "axis group primary axis\n"),
    **{
        f"{name}_date_format": (cells, insert, {"axis": "category", "number_format": FORMAT},
                                "set number format of tick labels of (get axis c axis type "
                                f'category axis which axis primary axis) to "{FORMAT}"\n')
        for name, cells, insert in (
            ("column", "A36:C40", _COLUMN), ("line", "A36:C40", _LINE),
            ("area", "A36:C40", KINDS["area"]), ("stock", "A77:D81", KINDS["stock"]),
        )
    },
}  # fmt: skip


def job(stamp: str) -> dict[str, Any]:
    from capture.chart_caches import _job

    steps: dict[str, list[dict[str, Any]]] = {}
    for case, (cells, (keys, _), change, _mac) in CASES.items():
        insert = {
            "op": "press_keys",
            "sheet": "Data",
            "select": cells,
            "keys": [{"key": "alt"}, "N", *keys, _W, {"key": "enter"}, {"wait": 2}],
        }
        after = (
            {"op": "chart_axis", "sheet": "Data", "chart": "Chart 1", **change}
            if isinstance(change, dict) else {"op": "press_keys", "sheet": "Data", "keys": change}
        )  # fmt: skip
        steps[case] = [insert, after]
    made = _job(stamp, "chart-axis-more", BASE, steps)
    made["purpose"] = "xlcraft charts: a radar chart's axes deleted, a date axis's number format"
    return made


def mac() -> None:
    from capture.excel import BUILD, CONTAINER, ROOT, note_run
    from capture.keys_probe import osascript

    note_run("chart_axis_more")
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / BASE
    top = 'menu "Insert" of menu bar item "Insert" of menu bar 1'
    log: dict[str, list[str]] = {}
    for case, (cells, (_, item), _change, statements) in CASES.items():
        path = CONTAINER / f"axis_{case}_mac.xlsx"
        shutil.copy(source, path)
        for script in (
            'tell application "Microsoft Excel"\nset display alerts to false\nactivate\n'
            f'open workbook workbook file name "{path}" update links do not update links\n'
            f'delay 1\nselect range "{cells}" of worksheet "Data" of active workbook\n'
            "end tell\ndelay 1",
            'tell application "System Events" to tell process "Microsoft Excel"\n'
            f'click menu item "{item}" of menu "Chart" of menu item "Chart" of {top}\n'
            "end tell\ndelay 2",
            'tell application "Microsoft Excel" to get count of chart objects of active sheet',
        ):
            r = osascript(script)
            log.setdefault(case, []).append(f"{r.returncode} {(r.stdout + r.stderr).strip()[:160]}")
        if log[case][-1].split(" ", 1)[-1].strip() in ("", "0"):  # a gallery: its first item
            r = osascript('tell application "System Events" to key code 36\ndelay 2')
            log[case].append(f"{r.returncode} gallery")
        r = osascript(
            'tell application "Microsoft Excel"\nset c to chart of chart object 1 of active '
            f"sheet\n{statements}end tell\ndelay 1"
        )
        log[case].append(f"{r.returncode} change {(r.stdout + r.stderr).strip()[:160]}")
        osascript(
            'tell application "System Events" to key code 53\n'  # Escape: a menu left open
            'tell application "Microsoft Excel"\nsave active workbook\n'
            "close active workbook saving no\nset display alerts to true\nend tell"
        )
        shutil.copy(path, BUILD / path.name)
    (BUILD / "chart_axis_more_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:4000])


def record(platform: str, results: Path) -> Path:
    from capture.chart_kinds_insert import whole
    from capture.chart_read import rows
    from capture.excel import ROOT, headed, mac_head

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {c: results / "artifacts" / f"{c}.xlsx" for c in CASES}
        head = (
            f"# capture/chart_axis_more.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        )
        target = folder / "windows" / "chart_axis_more.tsv"
    else:
        files = {c: results / f"axis_{c}_mac.xlsx" for c in CASES}
        head = mac_head("chart_axis_more.py mac", results, "chart_axis_more")
        target = folder / "chart_axis_more_mac.tsv"
    lines = [head] + [
        f"{c}\t{line}" for c, path in files.items()
        for line in (rows(path) + whole(path) if path.exists() else ["not saved"])
    ]  # fmt: skip
    target.write_text(headed("case\tpart\twhere\tfield\tvalues", lines), encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "mac", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    if args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        base = ROOT / "tests" / "captures" / BASE
        print(write_job(Path(args.paths[0]), job(stamp), [base]))
    elif args.action == "mac":
        mac()
    else:
        print(record(args.paths[0], Path(args.paths[1])))


if __name__ == "__main__":
    main()
