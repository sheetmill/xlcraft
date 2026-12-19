"""Insert > Chart's data rule: where series, names and categories come from, by the range's shape.

    uv run python -m capture.chart_data_rule base          # the base, into tests/captures/
    uv run python -m capture.chart_data_rule job DIR       # Windows job: every case
    uv run python -m capture.chart_data_rule mac           # drive Excel for Mac
    uv run python -m capture.chart_data_rule record PLATFORM RESULTS
    uv run python -m capture.chart_data_rule job-more DIR  # the same ranges: bar, line, pie
    uv run python -m capture.chart_data_rule mac-more
    uv run python -m capture.chart_data_rule record-more PLATFORM RESULTS

The base (built with xlcraft): sheet ``Data`` holds one block a range (``RANGES``): more rows than
columns, more columns than rows, square, a blank top-left cell, number headers (with a text and a
blank top-left cell), dates down the first column, numbers alone, one row, one column, numbers
down the first column under text headers, a table's range, and a hidden row inside. Each case
selects its range and inserts a chart as a person does: a column chart and a scatter chart (with
markers), each the first of its gallery. On Windows by the ribbon's key tips (the job format's
``press_keys``: Alt, N, ``C1`` or ``D``, Enter), on the Mac by Insert > Chart > Column or X Y
(Scatter) and Return, through System Events, as xlio's capture ``chart_template`` inserts them.
The ``-more`` actions give the same ranges to Insert > Chart as a bar, a line and a pie chart
(``MORE``: Alt, N, ``C1``, Down twice; ``N1``; ``Q``; the Mac's Bar, Line and Pie), recorded apart
(``chart_data_rule_more``). ``capture.chart_read`` records every chart part as saved. Nothing here
drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
from pathlib import Path
from typing import Any

BASE = "chart_data_rule_base.xlsx"
RANGES = {
    "tall": "A1:C8",
    "wide": "A10:H12",
    "square": "A14:C16",
    "blank_corner": "A18:C22",
    "number_headers": "A24:C28",
    "number_headers_blank": "A30:C34",
    "dates_first": "A36:C40",
    "numbers_only": "A42:C46",
    "one_row": "A48:E48",
    "one_column": "A50:A55",
    "numbers_first": "A57:C61",
    "table": "A63:C67",
    "hidden_row": "A69:C74",
}
KINDS = {"column": (["C1"], "Column"), "scatter": (["D"], "X Y (Scatter)")}
MORE = {
    "bar": (["C1", {"wait": 1}, {"key": "down"}, {"key": "down"}], "Bar"),
    "line": (["N1"], "Line"),
    "pie": (["Q"], "Pie"),
}


def cases(kinds: dict[str, Any] = KINDS) -> dict[str, tuple[str, str]]:
    """Each case's range and chart kind."""
    return {f"{k}_{name}": (cells, k) for k in kinds for name, cells in RANGES.items()}


def base(path: Path) -> None:
    import xlcraft

    def block(rows: list[list[Any]], at: int) -> None:
        sheet.set_values(f"A{at}", rows)

    with xlcraft.new(now=dt.datetime(2026, 12, 17, 9, 0)) as book:
        book.rename_sheet("Sheet1", "Data")
        sheet = book["Data"]
        names = ["North", "South", "East", "West", "Central", "Coast", "Hills"]
        block([["Region", "Q1", "Q2"]] + [[n, 10 + k, 20 + k] for k, n in enumerate(names)], 1)
        block([["Region", *names], ["Q1", *range(1, 8)], ["Q2", *range(11, 18)]], 10)
        block([["Region", "Q1", "Q2"], ["North", 1, 2], ["South", 3, 4]], 14)
        block([[None, "Q1", "Q2"]] + [[n, 5 + k, 9 + k] for k, n in enumerate(names[:4])], 18)
        block([["Region", 2024, 2025]] + [[n, 3 + k, 7 + k] for k, n in enumerate(names[:4])], 24)
        block([[None, 2024, 2025]] + [[n, 2 + k, 6 + k] for k, n in enumerate(names[:4])], 30)
        block(
            [["Day", "Q1", "Q2"]] + [[dt.datetime(2026, 1, 1 + k), 4 + k, 8 + k] for k in range(4)],
            36,
        )
        block([[1, 2, 3], [4, 5, 6], [7, 8, 9], [10, 11, 12], [13, 14, 15]], 42)
        block([[3, 1, 4, 1, 5]], 48)
        block([[k] for k in (2, 7, 1, 8, 2, 8)], 50)
        block([["Size", "Q1", "Q2"]] + [[10 * (k + 1), 1 + k, 5 + k] for k in range(4)], 57)
        block([["Region", "Q1", "Q2"]] + [[n, 6 + k, 2 + k] for k, n in enumerate(names[:4])], 63)
        sheet.add_table("A63:C67", name="Sales")
        block([["Region", "Q1", "Q2"]] + [[n, 1 + k, 3 + k] for k, n in enumerate(names[:5])], 69)
        sheet.hide_rows(72)
        book.save(path)


def job(stamp: str, kinds: dict[str, Any] = KINDS) -> dict[str, Any]:
    from capture.chart_caches import _job

    steps = {
        case: [{
            "op": "press_keys", "sheet": "Data", "select": cells,
            "keys": [{"key": "alt"}, "N", *kinds[kind][0], {"wait": 1}, {"key": "enter"},
                     {"wait": 1}],
        }]
        for case, (cells, kind) in cases(kinds).items()
    }  # fmt: skip
    made = _job(stamp, "chart-data-rule" if kinds is KINDS else "chart-data-rule-more", BASE, steps)
    made["purpose"] = "xlcraft charts: Insert > Chart's data rule over ranges of different shapes"
    return made


def mac(kinds: dict[str, Any] = KINDS) -> None:
    from capture.excel import BUILD, CONTAINER, ROOT, note_run
    from capture.keys_probe import osascript

    note_run("chart_data_rule")
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / BASE
    top = 'menu "Insert" of menu bar item "Insert" of menu bar 1'
    log: dict[str, list[str]] = {}
    for case, (cells, kind) in cases(kinds).items():
        path = CONTAINER / f"rule_{case}_mac.xlsx"
        shutil.copy(source, path)
        item = kinds[kind][1]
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
        osascript(
            'tell application "System Events" to key code 53\n'  # Escape: a menu left open
            'tell application "Microsoft Excel"\nsave active workbook\n'
            "close active workbook saving no\nset display alerts to true\nend tell"
        )
        shutil.copy(path, BUILD / path.name)
    (BUILD / "chart_data_rule_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:4000])


def record(platform: str, results: Path, kinds: dict[str, Any] = KINDS) -> Path:
    from capture.chart_read import rows
    from capture.excel import ROOT, headed, mac_head

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {c: results / "artifacts" / f"{c}.xlsx" for c in cases(kinds)}
        head = (
            f"# capture/chart_data_rule.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        )
        target = folder / "windows" / f"chart_data_rule{'' if kinds is KINDS else '_more'}.tsv"
    else:
        files = {c: results / f"rule_{c}_mac.xlsx" for c in cases(kinds)}
        head = mac_head("chart_data_rule.py mac", results, "chart_data_rule")
        target = folder / f"chart_data_rule{'' if kinds is KINDS else '_more'}_mac.tsv"
    lines = [head] + [
        f"{c}\t{line}" for c, path in files.items()
        for line in (rows(path) if path.exists() else ["not saved"])
    ]  # fmt: skip
    target.write_text(headed("case\tpart\twhere\tfield\tvalues", lines), encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "action", choices=["base", "job", "mac", "record", "job-more", "mac-more", "record-more"]
    )
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if args.action == "base":
        base(folder / BASE)
        print(folder / BASE)
    elif args.action in ("job", "job-more"):
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        kinds = KINDS if args.action == "job" else MORE
        print(write_job(Path(args.paths[0]), job(stamp, kinds), [folder / BASE]))
    elif args.action in ("mac", "mac-more"):
        mac(KINDS if args.action == "mac" else MORE)
    else:
        kinds = KINDS if args.action == "record" else MORE
        print(record(args.paths[0], Path(args.paths[1]), kinds))


if __name__ == "__main__":
    main()
