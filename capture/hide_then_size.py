"""What Excel does when a hidden row or column is given a size: ``hide_then_size``.

    uv run python -m capture.hide_then_size job OUT_DIR       # the Windows job's folder
    uv run python -m capture.hide_then_size record RESULTS    # windows/hide_then_size.tsv
    uv run python -m capture.hide_then_size mac               # Excel for Mac: drives it
    uv run python -m capture.hide_then_size mac-record BUILD  # hide_then_size_mac.tsv

Excel is driven only by the job and the ``mac`` action. A new workbook, one sheet per case: row 5
or column C hidden through the object model, then given a size, through the object model
(``RowHeight``, ``ColumnWidth``: the job format's ``set_size``; AppleScript's ``row height`` and
``column width``) or by a person's keys on a selection spanning the hidden line (Format > Row
Height, Alt H O H; Format > Column Width, Alt H O W; the size typed, Enter). Recorded per sheet
as ``outline`` records it: its ``<col>`` elements and rows.
"""

from __future__ import annotations

import argparse
import datetime as dt
import itertools
import json
from pathlib import Path
from typing import Any

from capture.outline import outline

CASES = ["om_row", "om_col", "keys_row", "keys_col"]


def job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    steps.append({"op": "rename_sheet", "sheet": "Sheet1", "name": CASES[0]})
    for before, name in itertools.pairwise(CASES):
        steps.append({"op": "add_sheet", "name": name, "after": before})
    for name in CASES:
        steps.append({"op": "write", "range": f"{name}!A1:E8",
                      "values": [[f"{c}{r}" for c in "ABCDE"] for r in range(1, 9)]})  # fmt: skip
        row = name.endswith("row")
        steps.append({"op": "hide", **({"rows": f"{name}!5:5"} if row else
                                        {"columns": f"{name}!C:C"}), "hidden": True})  # fmt: skip
        if name.startswith("om"):
            size = {"rows": f"{name}!5:5", "height": 30} if row else {
                "columns": f"{name}!C:C", "width": 20}  # fmt: skip
            steps.append({"op": "set_size", "id": name, **size})
        else:
            select, whole, tip, value = (
                ("A4:A6", ["shift", "space"], "h", "30") if row
                else ("B1:D1", ["ctrl", "space"], "w", "20"))  # fmt: skip
            keys: list[Any] = [{"chord": whole}, {"wait": 1}, {"key": "alt"}, {"wait": 1}, "h",
                               {"wait": 1}, "o", {"wait": 1}, tip, {"wait": 2}, value,
                               {"key": "enter"}, {"wait": 2}]  # fmt: skip
            steps.append({"op": "press_keys", "id": name, "sheet": name, "select": select,
                          "keys": keys})  # fmt: skip
    steps.append({"op": "save_as", "name": "hide_then_size.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-hide-then-size",
        "package": "xlcraft",
        "purpose": "xlcraft sizes: a hidden row or column given a height or width",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/hide_then_size.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, found in outline(results / "artifacts" / "hide_then_size.xlsx").items():
        lines.append(f"{name}\tstatus\t{steps.get(name, {}).get('status', 'absent')}")
        lines += [f"{name}\t{line}" for line in found if not line.startswith("sheetPr")]
    target = ROOT / "tests" / "captures" / "windows" / "hide_then_size.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """The object model's cases in Excel for Mac, saved into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "hide_then_size_mac.xlsx"
    path.unlink(missing_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": []}

    def tell(*lines: str) -> None:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log["steps"].append(f"{lines[0][:90]!r}: {r.returncode} {r.stderr.strip()[:160]}")

    def ws(name: str) -> str:
        return f'worksheet "{name}" of active workbook'

    names = CASES[:2]
    tell("activate", "set display alerts to false", "make new workbook", "delay 1")
    tell(f'set name of worksheet 1 of active workbook to "{names[0]}"')
    tell(f'make new worksheet at after {ws(names[0])} with properties {{name:"{names[1]}"}}')
    for name in names:
        for r in range(1, 9):
            for c in "ABCDE":
                tell(f'set value of range "{c}{r}" of {ws(name)} to "{c}{r}"')
        if name == "om_row":
            tell(f'set hidden of entire row of range "A5" of {ws(name)} to true')
            tell(f'set row height of range "5:5" of {ws(name)} to 30')
        else:
            tell(f'set hidden of entire column of range "C1" of {ws(name)} to true')
            tell(f'set column width of range "C:C" of {ws(name)} to 20')
    tell(f'save workbook as active workbook filename "{path}" file format workbook normal '
         "file format")  # fmt: skip
    tell("close active workbook saving no", "set display alerts to true")
    shutil.copy(path, BUILD / path.name)
    (BUILD / "hide_then_size_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print("\n".join(s for s in log["steps"] if ": 0 " not in s) or "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "hide_then_size_mac.json").read_text(encoding="utf-8"))
    failed = [s for s in log["steps"] if ": 0 " not in s]
    lines = [f"# capture/hide_then_size.py mac; Excel for Mac {log['excel']}, AppleScript; "
             f"{len(failed)} steps failed"]  # fmt: skip
    for name, found in outline(build / "hide_then_size_mac.xlsx").items():
        lines += [f"{name}\t{line}" for line in found if not line.startswith("sheetPr")]
    target = ROOT / "tests" / "captures" / "hide_then_size_mac.tsv"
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
