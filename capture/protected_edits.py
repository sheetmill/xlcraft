"""Which edits a protected sheet refuses: ``protected_edits``.

    uv run python -m capture.protected_edits job OUT_DIR     # the Windows job's folder
    uv run python -m capture.protected_edits record RESULTS  # windows/protected_edits.tsv

Excel is driven only by the job. A new workbook: A1:A5 hold locked texts, B1:B5 unlocked ones
(``Locked`` off). The sheet is protected by a person's keys through Review > Protect Sheet
(Alt R P S, then Enter: no password, the dialog's defaults, which allow selecting cells only).
Then one edit, made through the object model as the job format's step makes it, and the copy
saved: one workbook per edit, so that an edit Excel stops on leaves the others alone. Recorded
per edit: made, refused (the step's or a cell's) or an error, with Excel's message, and whether
the saved sheet is still protected.
"""

from __future__ import annotations

import argparse
import datetime as dt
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


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record"])
    parser.add_argument("path")
    args = parser.parse_args()
    if args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.path), job(stamp), []))
    else:
        print(record(Path(args.path)))


if __name__ == "__main__":
    main()
