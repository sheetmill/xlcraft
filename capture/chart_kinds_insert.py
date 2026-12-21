"""Insert > Chart for area, doughnut, radar and stock charts, over ranges of different shapes.

    uv run python -m capture.chart_kinds_insert base          # the base, into tests/captures/
    uv run python -m capture.chart_kinds_insert job DIR       # Windows job: every case
    uv run python -m capture.chart_kinds_insert mac           # drive Excel for Mac
    uv run python -m capture.chart_kinds_insert record PLATFORM RESULTS

The base (built with xlcraft): sheet ``Data`` holds the blocks of ``capture.chart_data_rule``'s
base, at the same cells (``RANGES``), and below them four blocks of a stock chart's high, low and
close (``STOCK``): by date with a header row, by a day's name, by date without a header row, and
the three along the rows. Each case selects its range and inserts a chart as a person does, the
first of the kind's gallery: an area chart, a doughnut and a radar chart over every range of
``RANGES``, a stock chart (high, low, close) over each of ``STOCK``. On Windows by the ribbon's key
tips (the job format's ``press_keys``; Alt, N, then ``N1`` and Down three times for Area, ``Q``
and Down twice for Doughnut, ``I1`` and Down four times for Radar or twice for Stock, then Enter,
xlio's routes in its capture ``chart_kinds``). On the Mac by Insert > Chart > Area, Radar or
Stock and Return, through System Events; its menu has no doughnut, so a doughnut case inserts the
Pie item's chart and gives it the doughnut type through AppleScript, as xlio's capture does.
``capture.chart_read`` records every chart part as saved, and each chart part's text follows
whole (``xml`` rows, its tabs and line breaks escaped as ``\t``, ``\r`` and ``\n``). Nothing here
drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import zipfile
from pathlib import Path
from typing import Any

from capture.chart_data_rule import RANGES

BASE = "chart_kinds_insert_base.xlsx"
STOCK = {
    "stock_dates": "A77:D81",
    "stock_days": "A83:D87",
    "stock_no_header": "A89:D92",
    "stock_rows": "A94:E97",
}
_DOWN = {"key": "down"}
KINDS: dict[str, tuple[list[Any], str]] = {
    "area": (["N1", {"wait": 2}, _DOWN, _DOWN, _DOWN], "Area"),
    "doughnut": (["Q", {"wait": 2}, _DOWN, _DOWN], "Pie"),
    "radar": (["I1", {"wait": 2}, _DOWN, _DOWN, _DOWN, _DOWN], "Radar"),
    "stock": (["I1", {"wait": 2}, _DOWN, _DOWN], "Stock"),
}
_MAC_AFTER = {"doughnut": "set chart type of c to doughnut"}


def cases() -> dict[str, tuple[str, str]]:
    """Each case's range and chart kind."""
    out = {
        f"{k}_{name}": (cells, k)
        for k in ("area", "doughnut", "radar") for name, cells in RANGES.items()
    }  # fmt: skip
    out.update({name: (cells, "stock") for name, cells in STOCK.items()})
    return out


def base(path: Path) -> None:
    import xlcraft
    from capture.chart_data_rule import base as rule_base

    rule_base(path)
    days = [dt.datetime(2026, 1, 5 + k) for k in range(4)]
    prices = [(12, 8, 10), (14, 9, 13), (13, 10, 11), (15, 11, 14)]  # high, low, close
    with xlcraft.open(path, now=dt.datetime(2026, 12, 20, 9, 0)) as book:
        sheet = book["Data"]
        head = ["Day", "High", "Low", "Close"]
        sheet.set_values("A77", [head] + [[d, *p] for d, p in zip(days, prices, strict=True)])
        names = ["Mon", "Tue", "Wed", "Thu"]
        sheet.set_values("A83", [head] + [[n, *p] for n, p in zip(names, prices, strict=True)])
        sheet.set_values("A89", [[d, *p] for d, p in zip(days, prices, strict=True)])
        sheet.set_values("A94", [["Day", *days]] + [
            [h, *(p[k] for p in prices)] for k, h in enumerate(head[1:])
        ])  # fmt: skip
        for cells in ("A78:A81", "A89:A92", "B94:E94"):
            sheet.format(cells, number_format="yyyy-mm-dd")
        book.save(path)


def job(stamp: str) -> dict[str, Any]:
    from capture.chart_caches import _job

    steps = {
        case: [{
            "op": "press_keys", "sheet": "Data", "select": cells,
            "keys": [{"key": "alt"}, "N", *KINDS[kind][0], {"wait": 1}, {"key": "enter"},
                     {"wait": 2}],
        }]
        for case, (cells, kind) in cases().items()
    }  # fmt: skip
    made = _job(stamp, "chart-kinds-insert", BASE, steps)
    made["purpose"] = "xlcraft charts: Insert > Chart's area, doughnut, radar and stock charts"
    return made


def mac() -> None:
    from capture.excel import BUILD, CONTAINER, ROOT, note_run
    from capture.keys_probe import osascript

    note_run("chart_kinds_insert")
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / BASE
    top = 'menu "Insert" of menu bar item "Insert" of menu bar 1'
    log: dict[str, list[str]] = {}
    for case, (cells, kind) in cases().items():
        path = CONTAINER / f"kinds_{case}_mac.xlsx"
        shutil.copy(source, path)
        scripts = [
            'tell application "Microsoft Excel"\nset display alerts to false\nactivate\n'
            f'open workbook workbook file name "{path}" update links do not update links\n'
            f'delay 1\nselect range "{cells}" of worksheet "Data" of active workbook\n'
            "end tell\ndelay 1",
            'tell application "System Events" to tell process "Microsoft Excel"\n'
            f'click menu item "{KINDS[kind][1]}" of menu "Chart" of menu item "Chart" of {top}\n'
            "end tell\ndelay 2",
            'tell application "Microsoft Excel" to get count of chart objects of active sheet',
        ]
        for script in scripts:
            r = osascript(script)
            log.setdefault(case, []).append(f"{r.returncode} {(r.stdout + r.stderr).strip()[:160]}")
        if log[case][-1].split(" ", 1)[-1].strip() in ("", "0"):  # a gallery: its first item
            r = osascript('tell application "System Events" to key code 36\ndelay 2')
            log[case].append(f"{r.returncode} gallery")
        if kind in _MAC_AFTER:
            r = osascript(
                'tell application "Microsoft Excel"\nset c to chart of chart object 1 of '
                f"active sheet\n{_MAC_AFTER[kind]}\nend tell\ndelay 1"
            )
            log[case].append(f"{r.returncode} {_MAC_AFTER[kind]} {(r.stdout + r.stderr)[:120]}")
        osascript(
            'tell application "System Events" to key code 53\n'  # Escape: a menu left open
            'tell application "Microsoft Excel"\nsave active workbook\n'
            "close active workbook saving no\nset display alerts to true\nend tell"
        )
        shutil.copy(path, BUILD / path.name)
    (BUILD / "chart_kinds_insert_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:4000])


def escaped(text: str) -> str:
    """A part's text on one line: backslashes, tabs and line breaks escaped."""
    return (text.replace("\\", "\\\\").replace("\t", "\\t").replace("\r", "\\r")
            .replace("\n", "\\n"))  # fmt: skip


def unescaped(text: str) -> str:
    """:func:`escaped`'s text as it was."""
    marks = {"\\": "\\", "t": "\t", "r": "\r", "n": "\n"}
    return re.sub(r"\\(.)", lambda m: marks[m[1]], text)


def whole(path: Path) -> list[str]:
    """Each chart part of the workbook at ``path``, whole, as ``xml`` rows."""
    with zipfile.ZipFile(path) as z:
        names = sorted(n for n in z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n))
        return [f"xml\t{n}\t\t{escaped(z.read(n).decode('utf-8'))}" for n in names]


def record(platform: str, results: Path) -> Path:
    from capture.chart_read import rows
    from capture.excel import ROOT, headed, mac_head

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {c: results / "artifacts" / f"{c}.xlsx" for c in cases()}
        head = (
            f"# capture/chart_kinds_insert.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        )
        target = folder / "windows" / "chart_kinds_insert.tsv"
    else:
        files = {c: results / f"kinds_{c}_mac.xlsx" for c in cases()}
        head = mac_head("chart_kinds_insert.py mac", results, "chart_kinds_insert")
        target = folder / "chart_kinds_insert_mac.tsv"
    lines = [head] + [
        f"{c}\t{line}" for c, path in files.items()
        for line in (rows(path) + whole(path) if path.exists() else ["not saved"])
    ]  # fmt: skip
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
