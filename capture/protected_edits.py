"""Which edits a protected sheet refuses: ``protected_edits``.

    uv run python -m capture.protected_edits job OUT_DIR     # the Windows job's folder
    uv run python -m capture.protected_edits record RESULTS  # windows/protected_edits.tsv
    uv run python -m capture.protected_edits mac             # Excel for Mac: drives it
    uv run python -m capture.protected_edits mac-record BUILD  # protected_edits_mac.tsv

Excel is driven only by the job. A new workbook: A1:A5 hold locked texts, B1:B5 unlocked ones
(``Locked`` off). The sheet is protected by a person's keys through Review > Protect Sheet
(Alt R P S, then Enter: no password, the dialog's defaults, which allow selecting cells only).
Then one edit, made through the object model as the job format's step makes it, and the copy
saved: one workbook per edit, so that an edit Excel stops on leaves the others alone. Recorded
per edit: made, refused (the step's or a cell's) or an error, with Excel's message, and whether
the saved sheet is still protected.

The Mac twin (``mac``) protects one sheet per case through AppleScript's ``protect worksheet``,
with the dialog's defaults or with one of its ``allow ...`` options, makes the case's edit and
reads it back (AppleScript reports no error for an edit a protected sheet refuses): made when the
read shows the edit. The Mac has no threaded comments in AppleScript, and conditional formats and
validation are not tried there.
"""

from __future__ import annotations

import argparse
import datetime as dt
import itertools
import json
import re
import zipfile
from pathlib import Path
from typing import Any

S = "Sheet1"
# step id -> the job step (without op's id); each made on the protected sheet, in this order
EDITS: dict[str, dict[str, Any]] = {
    "value_locked": {"op": "set_text", "range": f"{S}!A1", "text": [["new"]]},
    "value_unlocked": {"op": "set_text", "range": f"{S}!B1", "text": [["new"]]},
    "bold_locked": {"op": "format", "range": f"{S}!A2", "font": {"bold": True}},
    "bold_unlocked": {"op": "format", "range": f"{S}!B2", "font": {"bold": True}},
    "clear_locked": {"op": "clear", "range": f"{S}!A3", "what": "contents"},
    "clear_unlocked": {"op": "clear", "range": f"{S}!B3", "what": "contents"},
    "copy_to_unlocked": {"op": "copy_range", "range": f"{S}!A4", "destination": f"{S}!B4"},
    "copy_to_locked": {"op": "copy_range", "range": f"{S}!B5", "destination": f"{S}!A5"},
    "insert_row": {"op": "insert", "range": f"{S}!8:8"},
    "delete_row": {"op": "delete", "range": f"{S}!9:9"},
    "insert_column": {"op": "insert", "range": f"{S}!E:E"},
    "delete_column": {"op": "delete", "range": f"{S}!F:F"},
    "insert_cells": {"op": "insert", "range": f"{S}!D8", "shift": "down"},
    "column_width": {"op": "set_size", "columns": f"{S}!C:C", "width": 20},
    "row_height": {"op": "set_size", "rows": f"{S}!7:7", "height": 30},
    "hide_row": {"op": "hide", "rows": f"{S}!10:10", "hidden": True},
    "merge": {"op": "merge", "range": f"{S}!C1:C2"},
    "link_unlocked": {"op": "add_hyperlink", "range": f"{S}!B6", "address": "https://example.com/"},
    "note_unlocked": {"op": "add_note", "range": f"{S}!B6", "text": "a note"},
    "comment_unlocked": {"op": "add_threaded_comment", "range": f"{S}!B6", "text": "a comment"},
    "table": {
        "op": "add_table",
        "range": f"{S}!A1:B5",
        "has_headers": True,
        "name": "T",
        "style": "",
    },
    "conditional_format": {
        "op": "add_conditional_format",
        "range": f"{S}!B1:B5",
        "type": "blanks",
        "format": {"interior": {"color": 65535}},
    },
    "validation": {
        "op": "add_data_validation",
        "range": f"{S}!B1:B5",
        "type": "whole",
        "operator": "greater",
        "formula1": "0",
    },
    "tab_color": {"op": "tab_color", "sheet": S, "color": 255},
    "rename": {"op": "rename_sheet", "sheet": S, "name": "Renamed"},
}


def _setup() -> list[dict[str, Any]]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    for row in range(1, 6):
        steps.append({"op": "set_text", "range": f"{S}!A{row}", "text": [[f"locked {row}"]]})
        steps.append({"op": "set_text", "range": f"{S}!B{row}", "text": [[f"unlocked {row}"]]})
    steps.append({"op": "format", "range": f"{S}!B1:B6", "locked": False})
    keys: list[Any] = [{"key": "alt"}, {"wait": 1}, "r", {"wait": 1}, "p", {"wait": 1}, "s",
                       {"wait": 2}, {"key": "enter"}, {"wait": 2}]  # fmt: skip
    steps.append({"op": "press_keys", "id": "protect", "sheet": S, "select": f"{S}!A1",
                  "keys": keys})  # fmt: skip
    return steps


def job(stamp: str) -> dict[str, Any]:
    books = [
        {"steps": [*_setup(), {**step, "id": name},
                   {"op": "save_as", "name": f"{name}.xlsx", "format": "xlsx"}]}
        for name, step in EDITS.items()
    ]  # fmt: skip
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-protected-edits",
        "package": "xlcraft",
        "purpose": "xlcraft protection: which edits a sheet protected by Protect Sheet refuses",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def _outcome(step: dict[str, Any]) -> tuple[str, str]:
    """A step's outcome (made, refused, error, absent) and Excel's message."""
    if not step:
        return "absent", ""
    found = re.search(r'"status": "refused".*?"description": "((?:[^"\\]|\\.)*)"',
                      json.dumps(step.get("result")))  # fmt: skip
    if step.get("status") == "ok" and found:
        return "refused", found.group(1)
    error = step.get("error") or {}
    text = error.get("description", "") if isinstance(error, dict) else str(error)
    return ("made" if step.get("status") == "ok" else str(step.get("status"))), text


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/protected_edits.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    lines.append("edit	outcome	protected_after	message")
    for name, book in zip(EDITS, result["workbooks"], strict=True):
        steps = {s.get("id"): s for s in book["steps"] if s.get("id")}
        if _outcome(steps.get("protect", {}))[0] != "made":
            lines.append(f"{name}\tprotect failed\t-\t")
            continue
        outcome, text = _outcome(steps.get(name, {}))
        saved = results / "artifacts" / f"{name}.xlsx"
        protected = "-"
        if saved.exists():
            with zipfile.ZipFile(saved) as z:
                sheet = z.read("xl/worksheets/sheet1.xml").decode()
            protected = "yes" if "<sheetProtection" in sheet else "no"
        lines.append(f"{name}\t{outcome}\t{protected}\t{_one(text)}")
    target = ROOT / "tests" / "captures" / "windows" / "protected_edits.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def _one(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


# Mac: case -> (the protection's allow option or "", the edit, the read, what the read shows
# when the edit was made). In each case's sheet: A1:A5 locked, B1:B6 unlocked, markers in C8,
# C10, E1, G1, D8.
_MAC_EDITS: dict[str, tuple[str, str, str, str]] = {
    "value_locked": ("", 'set value of range "A1" of WS to "new"', 'value of range "A1"', "new"),
    "value_unlocked": ("", 'set value of range "B1" of WS to "new"', 'value of range "B1"', "new"),
    "bold_locked": (
        "",
        'set bold of font object of range "A2" of WS to true',
        'bold of font object of range "A2"',
        "true",
    ),
    "bold_unlocked": (
        "",
        'set bold of font object of range "B2" of WS to true',
        'bold of font object of range "B2"',
        "true",
    ),
    "clear_locked": ("", 'clear contents range "A3" of WS', 'value of range "A3"', ""),
    "clear_unlocked": ("", 'clear contents range "B3" of WS', 'value of range "B3"', ""),
    "copy_to_unlocked": (
        "",
        'copy range range "A4" of WS destination range "B4" of WS',
        'value of range "B4"',
        "locked 4",
    ),
    "copy_to_locked": (
        "",
        'copy range range "B5" of WS destination range "A5" of WS',
        'value of range "A5"',
        "unlocked 5",
    ),
    "insert_row": (
        "",
        'insert into range (range "8:8" of WS) shift shift down',
        'value of range "C9"',
        "r8",
    ),
    "delete_row": (
        "",
        'delete range (range "9:9" of WS) shift shift up',
        'value of range "C9"',
        "r10",
    ),
    "insert_column": (
        "",
        'insert into range (range "E:E" of WS) shift shift to right',
        'value of range "F1"',
        "colE",
    ),
    "delete_column": (
        "",
        'delete range (range "F:F" of WS) shift shift to left',
        'value of range "F1"',
        "colG",
    ),
    "insert_cells": (
        "",
        'insert into range (range "D8" of WS) shift shift down',
        'value of range "D9"',
        "d8",
    ),
    "column_width": (
        "",
        'set column width of range "C:C" of WS to 20',
        'column width of range "C1"',
        "20.0",
    ),
    "row_height": (
        "",
        'set row height of range "7:7" of WS to 30',
        'row height of range "7:7"',
        "30.0",
    ),
    "hide_row": (
        "",
        'set hidden of entire row of range "A10" of WS to true',
        'hidden of entire row of range "A10"',
        "true",
    ),
    "merge": ("", 'merge range "C1:C2" of WS', 'merge cells of range "C1"', "true"),
    "link_unlocked": (
        "",
        'make new hyperlink at range "B6" of WS with properties {address:"https://example.com/"}',
        'count of hyperlinks of range "B6"',
        "1",
    ),
    "note_unlocked": (
        "",
        'add comment range "B6" of WS comment text "a note"',
        "count of comments of WS",
        "1",
    ),
    "tab_color": (
        "",
        "set color of sheet tab of WS to {255, 0, 0}",
        "color of sheet tab",
        "255, 0, 0",
    ),
    "allow_format_cells": (
        "allow formatting cells",
        'set bold of font object of range "A2" of WS to true',
        'bold of font object of range "A2"',
        "true",
    ),
    "allow_format_columns": (
        "allow formatting columns",
        'set column width of range "C:C" of WS to 20',
        'column width of range "C1"',
        "20.0",
    ),
    "allow_format_rows": (
        "allow formatting rows",
        'set row height of range "7:7" of WS to 30',
        'row height of range "7:7"',
        "30.0",
    ),
    "allow_hide_rows": (
        "allow formatting rows",
        'set hidden of entire row of range "A10" of WS to true',
        'hidden of entire row of range "A10"',
        "true",
    ),
    "allow_insert_rows": (
        "allow inserting rows",
        'insert into range (range "8:8" of WS) shift shift down',
        'value of range "C9"',
        "r8",
    ),
    "allow_insert_columns": (
        "allow inserting columns",
        'insert into range (range "E:E" of WS) shift shift to right',
        'value of range "F1"',
        "colE",
    ),
    "allow_delete_rows_locked": (
        "allow deleting rows",
        'delete range (range "9:9" of WS) shift shift up',
        'value of range "C9"',
        "r10",
    ),
    "allow_delete_columns": (
        "allow deleting columns",
        'delete range (range "F:F" of WS) shift shift to left',
        'value of range "F1"',
        "colG",
    ),
    "allow_merge": (
        "allow formatting cells",
        'merge range "C1:C2" of WS',
        'merge cells of range "C1"',
        "true",
    ),
    "allow_note": (
        "drawing objects false",
        'add comment range "B6" of WS comment text "a note"',
        "count of comments of WS",
        "1",
    ),
    "allow_links_unlocked": (
        "allow inserting hyperlinks",
        'make new hyperlink at range "B6" of WS with properties {address:"https://example.com/"}',
        'count of hyperlinks of range "B6"',
        "1",
    ),
}

# The statement failed, or its read showed nothing, even where the option allows the edit: the
# script's AppleScript is not shown to work, so these outcomes say nothing about Excel.
_MAC_UNVERIFIED = {"merge", "allow_merge", "note_unlocked", "allow_note"}


def _same(shown: str, made: str) -> bool:
    """Whether a read shows the edit: the same text, or the same number."""
    try:
        return float(shown) == float(made)
    except ValueError:
        return shown == made


def mac() -> None:
    """Run every Mac case in Excel for Mac and save the workbook into ``capture/build``."""
    import shutil
    import subprocess

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "protected_edits_mac.xlsx"
    path.unlink(missing_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "cases": {}}

    def tell(*lines: str) -> tuple[int, str, str]:
        script = 'tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell"
        try:
            r = osascript(script)
        except subprocess.TimeoutExpired:
            osascript('tell application "System Events" to tell process "Microsoft Excel" to '
                      "key code 53")  # fmt: skip
            return -1, "", "dialog"
        return r.returncode, r.stdout.strip(), r.stderr.strip()[:200]

    tell("activate", "set display alerts to false", "make new workbook", "delay 1")
    names = list(_MAC_EDITS)
    tell(f'set name of worksheet 1 of active workbook to "{names[0][:31]}"')
    for before, name in itertools.pairwise(names):
        tell(f'make new worksheet at after worksheet "{before[:31]}" of active workbook '
             f'with properties {{name:"{name[:31]}"}}')  # fmt: skip
    for name, (allow, edit, read, made) in _MAC_EDITS.items():
        ws = f'worksheet "{name[:31]}" of active workbook'
        setup = [f'set value of range "A{r}" of {ws} to "locked {r}"' for r in range(1, 6)]
        setup += [f'set value of range "B{r}" of {ws} to "unlocked {r}"' for r in range(1, 6)]
        setup += [
            f'set value of range "{ref}" of {ws} to "{text}"'
            for ref, text in (
                ("C8", "r8"),
                ("C10", "r10"),
                ("E1", "colE"),
                ("G1", "colG"),
                ("D8", "d8"),
            )
        ]
        setup.append(f'set locked of range "B1:B6" of {ws} to false')
        tell(*setup)
        option = f" {allow}" if allow.endswith(" false") else (f" {allow} true" if allow else "")
        protect = tell(f"protect worksheet {ws}{option}")
        code, _, err = tell(edit.replace("WS", ws))
        _, shown, _ = tell(f"get {read} of {ws}")
        log["cases"][name] = {"protect": protect[0], "edit": code, "error": err, "read": shown,
                              "made": _same(shown, made)}  # fmt: skip
    tell("set display alerts to false",
         f'save workbook as active workbook filename "{path}" file format workbook normal '
         "file format", "close active workbook saving no",
         "set display alerts to true")  # fmt: skip
    shutil.copy(path, BUILD / path.name)
    (BUILD / "protected_edits_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    for name, case in log["cases"].items():
        print(name, case["protect"], case["edit"], case["read"], case["made"], sep="\t")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "protected_edits_mac.json").read_text(encoding="utf-8"))
    lines = [f"# capture/protected_edits.py mac; Excel for Mac {log['excel']}, AppleScript's "
             "protect worksheet, each edit read back"]  # fmt: skip
    lines.append("edit\tallow\toutcome\tread")
    for name, case in log["cases"].items():
        allow = _MAC_EDITS[name][0] or "-"
        if name in _MAC_UNVERIFIED:
            outcome = "unverified"
        elif case["protect"] != 0:
            outcome = "protect failed"
        else:
            outcome = "made" if case["made"] else "refused"
        lines.append(f"{name}\t{allow}\t{outcome}\t{case['read']}")
    target = ROOT / "tests" / "captures" / "protected_edits_mac.tsv"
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
