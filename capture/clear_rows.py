"""What Excel writes when it clears the formats of whole rows: ``clear_rows``.

    uv run python -m capture.clear_rows job OUT_DIR       # the Windows job's folder
    uv run python -m capture.clear_rows record RESULTS    # tests/captures/windows/clear_rows.tsv
    uv run python -m capture.clear_rows mac               # Excel for Mac (AppleScript): drives it
    uv run python -m capture.clear_rows mac-record BUILD  # tests/captures/clear_rows_mac.tsv

Excel is driven only by the job and the ``mac`` action. A new workbook, one sheet per case, each
with the cells of ``capture/whole_lines.py``, rows (and a column) formatted first through the
object model's range formats (the job format's ``format``), a row's height set where the case
says; then Clear Formats or Clear All on whole rows: on Windows by a person's keys (Shift+Space
from the row's first cell, Shift+Down for more rows, then Alt H E F or Alt H E A), on the Mac
through AppleScript (``clear range formats``, ``clear range``). Recorded per sheet as
``capture/whole_lines.py`` records it.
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

BOLD_YELLOW = {"font": {"bold": True}, "interior": {"color": YELLOW}}
# Each case: formats first (job ``format`` steps without ``op``), a row's height (``height``:
# (rows, points)), then the clear: (rows, "formats" | "all").
CASES: dict[str, dict[str, Any]] = {
    "row_formats": {"before": [{"range": "3:3", **BOLD_YELLOW}], "clear": ("3:3", "formats")},
    "rows_formats": {"before": [{"range": "2:4", **BOLD_YELLOW}], "clear": ("2:4", "formats")},
    "row_crosses_col": {
        "before": [
            {"range": "B:B", "interior": {"color": YELLOW}},
            {"range": "3:3", "font": {"bold": True}},
        ],
        "clear": ("3:3", "formats"),
    },
    "row_height": {
        "before": [{"range": "3:3", **BOLD_YELLOW}],
        "height": ("3:3", 30),
        "clear": ("3:3", "formats"),
    },
    "row_all": {"before": [{"range": "3:3", **BOLD_YELLOW}], "clear": ("3:3", "all")},
    "row_plain": {"clear": ("3:3", "formats")},
}


def _keys(rows: str, what: str) -> list[Any]:
    first, last = (int(n) for n in rows.split(":"))
    keys: list[Any] = [{"chord": ["shift", "space"]}, {"wait": 1}]
    for _ in range(last - first):
        keys += [{"chord": ["shift", "down"]}, {"wait": 1}]
    keys += [{"key": "alt"}, {"wait": 1}, "h", {"wait": 1}, "e", {"wait": 1},
             "f" if what == "formats" else "a", {"wait": 2}]  # fmt: skip
    return keys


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
                  for f in case.get("before", [])]  # fmt: skip
        if "height" in case:
            rows, points = case["height"]
            steps.append({"op": "set_size", "rows": f"{name}!{rows}", "height": points})
        rows, what = case["clear"]
        first = rows.split(":")[0]
        steps.append({"op": "press_keys", "id": name, "sheet": name,
                      "select": f"{name}!A{first}", "keys": _keys(rows, what)})  # fmt: skip
    steps.append({"op": "save_as", "name": "clear_rows.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-clear-rows",
        "package": "xlcraft",
        "purpose": "xlcraft whole-row clears: what Excel writes clearing the formats of whole rows",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/clear_rows.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, rows in sheets(results / "artifacts" / "clear_rows.xlsx").items():
        lines.append(f"{name}\tstatus\t{steps.get(name, {}).get('status', 'absent')}")
        lines += [f"{name}\t{row}" for row in rows]
    target = ROOT / "tests" / "captures" / "windows" / "clear_rows.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Run every case in Excel for Mac and save the workbook into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "clear_rows_mac.xlsx"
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
        for fmt in case.get("before", []):
            for line in _mac_format(f'range "{fmt["range"]}" of {ws(name)}', fmt):
                tell(line)
        if "height" in case:
            rows, points = case["height"]
            tell(f'set row height of range "{rows}" of {ws(name)} to {points}')
        rows, what = case["clear"]
        verb = "clear range formats" if what == "formats" else "clear range"
        tell(f'{verb} range "{rows}" of {ws(name)}')
    tell(f"activate object {ws(names[0])}")
    tell("set display alerts to false",
         f'save workbook as active workbook filename "{path}" file format workbook normal '
         "file format", "set display alerts to true")  # fmt: skip
    tell("close active workbook saving no")
    shutil.copy(path, BUILD / path.name)
    (BUILD / "clear_rows_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print("\n".join(s for s in log["steps"] if ": 0 " not in s) or "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "clear_rows_mac.json").read_text(encoding="utf-8"))
    failed = [s for s in log["steps"] if ": 0 " not in s]
    lines = [f"# capture/clear_rows.py mac; Excel for Mac {log['excel']}, AppleScript; "
             f"{len(failed)} steps failed"]  # fmt: skip
    for name, rows in sheets(build / "clear_rows_mac.xlsx").items():
        lines += [f"{name}\t{row}" for row in rows]
    target = ROOT / "tests" / "captures" / "clear_rows_mac.tsv"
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
