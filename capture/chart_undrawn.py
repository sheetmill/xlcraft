"""Charts' lost references as Excel writes them for charts it has not drawn, on both platforms.

    uv run python -m capture.chart_undrawn base           # the base, into tests/captures/
    uv run python -m capture.chart_undrawn job DIR        # Windows job: every sequence
    uv run python -m capture.chart_undrawn mac            # drive Excel for Mac
    uv run python -m capture.chart_undrawn mac-rule       # the Mac's rule: RULE_SEQUENCES
    uv run python -m capture.chart_undrawn record PLATFORM RESULTS
    uv run python -m capture.chart_undrawn record-rule BUILD

The base is ``chart_structure``'s (``capture.chart_structure.base``) with a first sheet ``Blank``,
empty and without charts, the one the workbook opens on: Excel draws a chart only when its sheet
is shown, so no chart of the base is drawn while the edits are made and saved. Each sequence
(``SEQUENCES``) is made on its own copy by the object model, never showing another sheet (the job
format's ``delete`` and ``delete_sheet``; AppleScript's ``delete range`` and ``delete``), and
saved; ``capture.chart_read`` records every chart part as saved. The sequences lose references in
each way: every row of the series (two areas among them), one of a reference's two areas, a
series' column, the categories' column, and the sheet the charts read. Nothing here drives Excel
unless told to.

Excel for Mac writes the drawn form for the charts on the edited sheet though none is shown.
``RULE_SEQUENCES`` tell that reading from the others those sequences allow, on the Mac alone:
``cells_up`` deletes cells with the rows below shifting up, losing the same references as
``rows_delete_all`` but moving no chart (against: the charts the edit moves); ``touch_other`` reads
a cell of ``Other`` before deleting ``S``'s rows (against: a sheet whose cells the driver reaches);
``rows_other`` deletes rows of ``Other``, which its own second chart reads (the same rule on another
sheet). AppleScript reaches the cells as ``range ... of worksheet ... of active workbook``, which
neither selects nor activates; the active sheet is read back after each sequence.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
from pathlib import Path
from typing import Any

BASE = "chart_undrawn_base.xlsx"
SEQUENCES: dict[str, list[dict[str, Any]]] = {
    "none": [],
    "rows_delete_all": [{"op": "delete", "range": "S!2:10"}],
    "rows_delete_area": [{"op": "delete", "range": "S!2:4"}],
    "columns_delete": [{"op": "delete", "range": "S!C:C"}],
    "columns_delete_categories": [{"op": "delete", "range": "S!A:A"}],
    "delete_s": [{"op": "delete_sheet", "sheet": "S"}],
    "delete_other": [{"op": "delete_sheet", "sheet": "Other"}],
}
RULE_SEQUENCES: dict[str, list[dict[str, Any]]] = {
    "none": [],
    "cells_up": [{"op": "delete", "range": "S!A2:D10", "shift": "up"}],
    "touch_other": [{"op": "touch", "range": "Other!A1"}, {"op": "delete", "range": "S!2:10"}],
    "rows_other": [{"op": "delete", "range": "Other!1:5"}],
}


def base(path: Path) -> None:
    from capture.chart_structure import base as structure_base

    structure_base(path, blank_first=True)


def job(stamp: str) -> dict[str, Any]:
    books = [
        {
            "file": BASE,
            "steps": [
                {"op": "open"},
                *({**s, "id": f"{n}_{i}"} for i, s in enumerate(steps)),
                {"op": "save_as", "name": f"{n}.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ],
        }
        for n, steps in SEQUENCES.items()
    ]
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-chart-undrawn",
        "package": "xlcraft",
        "purpose": "xlcraft charts: lost references in charts Excel has not drawn",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def _mac_lines(step: dict[str, Any]) -> list[str]:
    from capture.chart_structure import _mac_lines as lines
    from capture.structure_accept import _mac_lines as structural

    if step["op"] == "touch":
        sheet, ref = step["range"].split("!")
        return [f'get value of range "{ref}" of worksheet "{sheet}" of active workbook']
    if step["op"] == "delete" and "shift" in step:
        return structural(("delete", step["range"], step["shift"]))
    return lines(step)


def mac(rule: bool = False) -> None:
    from capture.excel import BUILD, CONTAINER, ROOT
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / BASE
    log: dict[str, list[str]] = {}
    osascript('tell application "Microsoft Excel"\nset display alerts to false\nend tell')
    prefix = "chartrule" if rule else "chartund"
    for name, steps in (RULE_SEQUENCES if rule else SEQUENCES).items():
        path = CONTAINER / f"{prefix}_{name}_mac.xlsx"
        shutil.copy(source, path)
        osascript(
            'tell application "Microsoft Excel"\nactivate\n'
            f'open workbook workbook file name "{path}" update links do not update links\n'
            "delay 1\nend tell"
        )
        for step in steps:
            for line in _mac_lines(step):
                r = osascript(f'tell application "Microsoft Excel"\n{line}\nend tell')
                log.setdefault(name, []).append(f"{r.returncode} {r.stderr.strip()[:160]}")
        r = osascript('tell application "Microsoft Excel"\nget name of active sheet\nend tell')
        log.setdefault(name, []).append(f"active sheet: {r.stdout.strip()}")
        osascript(
            'tell application "Microsoft Excel"\nsave active workbook\n'
            "close active workbook saving no\nend tell"
        )
        shutil.copy(path, BUILD / path.name)
    osascript('tell application "Microsoft Excel"\nset display alerts to true\nend tell')
    (BUILD / f"{prefix}_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:3000])


def record_rule(build: Path) -> Path:
    from capture.chart_read import rows
    from capture.excel import ROOT

    target = ROOT / "tests" / "captures" / "chart_undrawn_rule_mac.tsv"
    lines = ["# capture/chart_undrawn.py mac-rule; Excel for Mac"]
    for n in RULE_SEQUENCES:
        lines += [f"{n}\t{line}" for line in rows(build / f"chartrule_{n}_mac.xlsx")]
    target.write_text(
        "case\tpart\twhere\tfield\tvalues\n" + "\n".join(lines) + "\n", encoding="utf-8"
    )
    return target


def record(platform: str, results: Path) -> Path:
    from capture.chart_read import rows
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {n: results / "artifacts" / f"{n}.xlsx" for n in SEQUENCES}
        lines = [
            f"# capture/chart_undrawn.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        ]
        target = folder / "windows" / "chart_undrawn.tsv"
    else:
        files = {n: results / f"chartund_{n}_mac.xlsx" for n in SEQUENCES}
        lines = ["# capture/chart_undrawn.py mac; Excel for Mac"]
        target = folder / "chart_undrawn_mac.tsv"
    lines += [f"{n}\t{line}" for n, path in files.items() for line in rows(path)]
    target.write_text(
        "case\tpart\twhere\tfield\tvalues\n" + "\n".join(lines) + "\n", encoding="utf-8"
    )
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    actions = ["base", "job", "mac", "mac-rule", "record", "record-rule"]
    parser.add_argument("action", choices=actions)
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
    elif args.action == "mac-rule":
        mac(rule=True)
    elif args.action == "record-rule":
        print(record_rule(Path(args.paths[0])))
    else:
        print(record(args.paths[0], Path(args.paths[1])))


if __name__ == "__main__":
    main()
