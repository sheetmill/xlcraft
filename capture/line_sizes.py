"""What Excel writes when it moves whole columns or rows with sizes of their own: ``line_sizes``.

    uv run python -m capture.line_sizes job OUT_DIR       # the Windows job's folder
    uv run python -m capture.line_sizes record RESULTS    # windows/line_sizes.tsv
    uv run python -m capture.line_sizes mac               # Excel for Mac: drives it
    uv run python -m capture.line_sizes mac-record BUILD  # line_sizes_mac.tsv

Excel is driven only by the job and the ``mac`` action. A new workbook, one sheet per case: texts
in the lines moved, then a width, a height, hiding or a format given to them, then the lines cut
and pasted elsewhere on the sheet through the object model (the job format's ``cut_range``,
``Range.Cut`` with a destination, the lines given as the cells they span, as the format takes them;
on the Mac AppleScript's ``cut range`` then ``paste worksheet``). Recorded per sheet, as
``whole_lines`` records it: its ``<col>`` elements, rows and cells, each format resolved.
"""

from __future__ import annotations

import argparse
import datetime as dt
import itertools
import json
from pathlib import Path
from typing import Any

from capture.whole_lines import sheets

# case -> (cells set, sizes: [("columns"|"rows", lines, width/height)], hidden: [(kind, lines)],
#          bold lines, the cut (source, destination))
CASES: dict[str, dict[str, Any]] = {
    "column_width": {
        "cells": ["B2", "B5"],
        "sizes": [("columns", "B:B", 20)],
        "cut": ("B:B", "E:E"),
    },
    "row_height": {"cells": ["B3", "D3"], "sizes": [("rows", "3:3", 30)], "cut": ("3:3", "8:8")},
    "hidden_column": {"cells": ["C2"], "hidden": [("columns", "C:C")], "cut": ("C:C", "G:G")},
    "two_columns": {
        "cells": ["B2", "C2"],
        "sizes": [("columns", "B:B", 20)],
        "cut": ("B:C", "F:G"),
    },
    "column_format": {"cells": ["C2"], "bold": "C:C", "cut": ("C:C", "H:H")},
    "onto_sized": {
        "cells": ["B2"],
        "sizes": [("columns", "B:B", 20), ("columns", "E:E", 5)],
        "cut": ("B:B", "E:E"),
    },
}


def _cells(lines: str) -> str:
    """Whole lines as the cells they span (the job format takes cells): B:C, 3:4."""
    first, last = lines.split(":")
    if first.isdigit():
        return f"A{first}:XFD{last}"
    return f"{first}1:{last}1048576"


def job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    names = list(CASES)
    steps.append({"op": "rename_sheet", "sheet": "Sheet1", "name": names[0]})
    for before, name in itertools.pairwise(names):
        steps.append({"op": "add_sheet", "name": name, "after": before})
    for name, case in CASES.items():
        steps += [{"op": "set_text", "range": f"{name}!{ref}", "text": [[ref]]}
                  for ref in case["cells"]]  # fmt: skip
        for kind, lines, size in case.get("sizes", []):
            key = "width" if kind == "columns" else "height"
            steps.append({"op": "set_size", kind: f"{name}!{lines}", key: size})
        for kind, lines in case.get("hidden", []):
            steps.append({"op": "hide", kind: f"{name}!{lines}", "hidden": True})
        if "bold" in case:
            steps.append({"op": "format", "range": f"{name}!{case['bold']}",
                          "font": {"bold": True}})  # fmt: skip
        source, target = (_cells(lines) for lines in case["cut"])
        steps.append({"op": "cut_range", "id": name, "range": f"{name}!{source}",
                      "destination": f"{name}!{target}"})  # fmt: skip
    steps.append({"op": "save_as", "name": "line_sizes.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-line-sizes",
        "package": "xlcraft",
        "purpose": "xlcraft line sizes: whole columns and rows cut and pasted with their sizes",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/line_sizes.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, rows in sheets(results / "artifacts" / "line_sizes.xlsx").items():
        lines.append(f"{name}\tstatus\t{steps.get(name, {}).get('status', 'absent')}")
        lines += [f"{name}\t{row}" for row in rows]
    target = ROOT / "tests" / "captures" / "windows" / "line_sizes.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Run every case in Excel for Mac and save the workbook into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "line_sizes_mac.xlsx"
    path.unlink(missing_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": []}

    def tell(*lines: str) -> None:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log["steps"].append(f"{lines[0][:90]!r}: {r.returncode} {r.stderr.strip()[:160]}")

    def ws(name: str) -> str:
        return f'worksheet "{name}" of active workbook'

    names = list(CASES)
    tell("activate", "make new workbook", "delay 1")
    tell(f'set name of worksheet 1 of active workbook to "{names[0]}"')
    for before, name in itertools.pairwise(names):
        tell(f'make new worksheet at after {ws(before)} with properties {{name:"{name}"}}')
    for name, case in CASES.items():
        for ref in case["cells"]:
            tell(f'set value of range "{ref}" of {ws(name)} to "{ref}"')
        for kind, lines, size in case.get("sizes", []):
            prop = "column width" if kind == "columns" else "row height"
            tell(f'set {prop} of range "{lines}" of {ws(name)} to {size}')
        for kind, lines in case.get("hidden", []):
            line = "entire column" if kind == "columns" else "entire row"
            first = lines.split(":")[0] + ("1" if kind == "columns" else "")
            tell(f'set hidden of {line} of range "{first}" of {ws(name)} to true')
        if "bold" in case:
            tell(f'set bold of font object of range "{case["bold"]}" of {ws(name)} to true')
        source, target = case["cut"]
        tell(f"activate object {ws(name)}", f'cut range range "{source}" of {ws(name)}',
             f'paste worksheet {ws(name)} destination range "{target}" of {ws(name)}')  # fmt: skip
    tell(f"activate object {ws(names[0])}")
    tell("set display alerts to false",
         f'save workbook as active workbook filename "{path}" file format workbook normal '
         "file format", "set display alerts to true")  # fmt: skip
    tell("close active workbook saving no")
    shutil.copy(path, BUILD / path.name)
    (BUILD / "line_sizes_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print("\n".join(s for s in log["steps"] if ": 0 " not in s) or "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "line_sizes_mac.json").read_text(encoding="utf-8"))
    failed = [s for s in log["steps"] if ": 0 " not in s]
    lines = [f"# capture/line_sizes.py mac; Excel for Mac {log['excel']}, AppleScript's cut "
             f"range; {len(failed)} steps failed"]  # fmt: skip
    for name, rows in sheets(build / "line_sizes_mac.xlsx").items():
        lines += [f"{name}\t{row}" for row in rows]
    target = ROOT / "tests" / "captures" / "line_sizes_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record", "mac", "mac-record"])
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.path), job(stamp), []))
    elif args.action == "mac":
        mac()
    elif args.action == "mac-record":
        print(mac_record(Path(args.path)))
    else:
        print(record(Path(args.path)))


if __name__ == "__main__":
    main()
