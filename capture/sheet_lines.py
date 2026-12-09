"""What Excel writes formatting or clearing the whole sheet over formatted rows: ``sheet_lines``.

    uv run python -m capture.sheet_lines job OUT_DIR       # the Windows job's folder
    uv run python -m capture.sheet_lines record RESULTS    # windows/sheet_lines.tsv
    uv run python -m capture.sheet_lines mac               # Excel for Mac (AppleScript): drives it
    uv run python -m capture.sheet_lines mac-record BUILD  # sheet_lines_mac.tsv

Excel is driven only by the job and the ``mac`` action. A new workbook, one sheet per case, each
with the cells of ``capture/whole_lines.py``, a row (and in some cases a column) formatted first
through the object model's range formats (the job format's ``format``); then the whole sheet
formatted through the object model (``format`` on ``A:XFD``; the Mac: AppleScript's range
properties), or its formats cleared: on Windows by a person's keys (the empty cell H20 selected,
Ctrl+A for the whole sheet, then Alt H E F for Clear Formats or Alt H E A for Clear All), on the
Mac through AppleScript (``clear range formats``, ``clear range``) on ``A:XFD``. Recorded per
sheet as ``capture/whole_lines.py`` records it.
"""

from __future__ import annotations

import argparse
import datetime as dt
import itertools
import json
import re
from pathlib import Path
from typing import Any

from capture.whole_lines import SETUP_CELLS, YELLOW, _mac_format, sheets

SUITE = "sheet_lines"
BOLD_YELLOW = {"font": {"bold": True}, "interior": {"color": YELLOW}}
GREEN = 0x50D092  # r + 256 g + 65536 b, as YELLOW
ROW = [{"range": "3:3", **BOLD_YELLOW}]
ROW_AND_COLUMN = [
    {"range": "3:3", "font": {"bold": True}},
    {"range": "C:C", "interior": {"color": YELLOW}},
]
# Each case: formats first (``before``), then the whole sheet formatted (``format``: the format
# step without ``op`` and ``range``) or cleared (``clear``: "formats" or "all").
CASES: dict[str, dict[str, Any]] = {
    "format_italic": {"before": ROW, "format": {"font": {"italic": True}}},
    "format_fill": {"before": ROW, "format": {"interior": {"color": GREEN}}},
    "format_row_column": {"before": ROW_AND_COLUMN, "format": {"font": {"italic": True}}},
    "clear_formats": {"before": ROW, "clear": "formats"},
    "clear_row_column": {"before": ROW_AND_COLUMN, "clear": "formats"},
    "clear_all": {"before": ROW, "clear": "all"},
}
_KEYS = {
    what: [
        {"chord": ["ctrl", "a"]},
        {"wait": 1},
        {"key": "alt"},
        {"wait": 1},
        "h",
        {"wait": 1},
        "e",
        {"wait": 1},
        letter,
        {"wait": 2},
    ]
    for what, letter in (("formats", "f"), ("all", "a"))
}


def job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    names = list(CASES)
    steps.append({"op": "rename_sheet", "sheet": "Sheet1", "name": names[0]})
    for before, name in itertools.pairwise(names):
        steps.append({"op": "add_sheet", "name": name, "after": before})
    for name, case in CASES.items():
        steps += [{"op": "set_text", "range": f"{name}!{ref}", "text": [[text]]}
                  for ref, text in SETUP_CELLS.items()]  # fmt: skip
        steps += [{"op": "format", **f, "range": f"{name}!{f['range']}"}
                  for f in case["before"]]  # fmt: skip
        if "format" in case:
            steps.append({"op": "format", "id": name, "range": f"{name}!A:XFD", **case["format"]})
        else:
            steps.append({"op": "press_keys", "id": name, "sheet": name,
                          "select": f"{name}!H20", "keys": _KEYS[case["clear"]]})  # fmt: skip
    steps.append({"op": "save_as", "name": f"{SUITE}.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-sheet-lines",
        "package": "xlcraft",
        "purpose": "xlcraft whole-sheet formats: what Excel writes formatting or clearing the "
        "whole sheet over rows with formats of their own",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, rows in sheets(results / "artifacts" / f"{SUITE}.xlsx").items():
        lines.append(f"{name}\tstatus\t{steps.get(name, {}).get('status', 'absent')}")
        lines += [f"{name}\t{row}" for row in rows]
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Run every case in Excel for Mac and save the workbook into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / f"{SUITE}_mac.xlsx"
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
        for ref, text in SETUP_CELLS.items():
            value = text if re.fullmatch(r"[\d.]+", text) else f'"{text}"'
            tell(f'set value of range "{ref}" of {ws(name)} to {value}')
        for fmt in case["before"]:
            for line in _mac_format(f'range "{fmt["range"]}" of {ws(name)}', fmt):
                tell(line)
        sheet = f'range "A:XFD" of {ws(name)}'
        if "format" in case:
            for line in _mac_format(sheet, case["format"]):
                tell(line)
        else:
            verb = "clear range formats" if case["clear"] == "formats" else "clear range"
            tell(f"{verb} {sheet}")
    tell(f"activate object {ws(names[0])}")
    tell("set display alerts to false",
         f'save workbook as active workbook filename "{path}" file format workbook normal '
         "file format", "set display alerts to true")  # fmt: skip
    tell("close active workbook saving no")
    shutil.copy(path, BUILD / path.name)
    (BUILD / f"{SUITE}_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print("\n".join(s for s in log["steps"] if ": 0 " not in s) or "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / f"{SUITE}_mac.json").read_text(encoding="utf-8"))
    failed = [s for s in log["steps"] if ": 0 " not in s]
    lines = [f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}, AppleScript; "
             f"{len(failed)} steps failed"]  # fmt: skip
    for name, rows in sheets(build / f"{SUITE}_mac.xlsx").items():
        lines += [f"{name}\t{row}" for row in rows]
    target = ROOT / "tests" / "captures" / f"{SUITE}_mac.tsv"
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
