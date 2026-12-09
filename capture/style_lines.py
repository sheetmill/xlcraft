"""What Excel writes when it gives whole columns and rows a cell style: ``style_lines``.

    uv run python -m capture.style_lines job OUT_DIR       # the Windows job's folder
    uv run python -m capture.style_lines record RESULTS    # tests/captures/windows/style_lines.tsv
    uv run python -m capture.style_lines mac               # Excel for Mac (AppleScript): drives it
    uv run python -m capture.style_lines mac-record BUILD  # tests/captures/style_lines_mac.tsv

Excel is driven only by the job and the ``mac`` action. A new workbook, one sheet per case, each
with the cells of ``capture/whole_lines.py`` and, where the case needs it, a row or column
formatted first (the job format's ``format``); then a built-in cell style given to whole columns
or rows through the object model (Windows: the job format's ``style``, ``Range.Style``; the Mac:
AppleScript's ``style object`` of the range). Recorded per sheet as ``capture/whole_lines.py``
records it: its ``<col>`` elements, each row's element without its cells, and each cell with its
format resolved.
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

# Each case: formats applied first (job ``format`` steps without ``op``), then the style given
# to whole lines (``range``, ``name``).
CASES: dict[str, dict[str, Any]] = {
    "col_good": {"style": ("B:B", "Good")},
    "row_good": {"style": ("3:3", "Good")},
    "cols_good": {"style": ("B:D", "Good")},
    "col_over_format": {
        "before": [{"range": "C:C", "font": {"bold": True}}],
        "style": ("C:C", "Good"),
    },
    "col_crosses_row": {
        "before": [{"range": "3:3", "interior": {"color": YELLOW}}],
        "style": ("B:B", "Good"),
    },
    "row_crosses_col": {
        "before": [{"range": "B:B", "interior": {"color": YELLOW}}],
        "style": ("3:3", "Good"),
    },
    "col_heading": {"style": ("B:B", "Heading 1")},
    "row_heading": {"style": ("3:3", "Heading 1")},
    "col_normal": {
        "before": [{"range": "C:C", "font": {"bold": True}}],
        "style": ("C:C", "Normal"),
    },
}


PURPOSE = "xlcraft whole-line styles: what Excel writes giving whole columns and rows a cell style"


def job(
    stamp: str,
    cases: dict[str, dict[str, Any]] = CASES,
    suite: str = "style_lines",
    purpose: str = PURPOSE,
) -> dict[str, Any]:
    """The Windows job of ``cases`` (each module's own suite: ``capture/border_lines.py``)."""
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    names = list(cases)
    steps.append({"op": "rename_sheet", "sheet": "Sheet1", "name": names[0]})
    for before, name in itertools.pairwise(names):
        steps.append({"op": "add_sheet", "name": name, "after": before})
    for name, case in cases.items():
        steps += [{"op": "set_text", "range": f"{name}!{ref}", "text": [[text]]}
                  for ref, text in SETUP_CELLS.items()]  # fmt: skip
        steps += [{"op": "format", **f, "range": f"{name}!{f['range']}"}
                  for f in case.get("before", [])]  # fmt: skip
        lines, style = case["style"]
        steps.append({"op": "style", "id": name, "range": f"{name}!{lines}", "name": style})
    steps.append({"op": "save_as", "name": f"{suite}.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-{suite.replace('_', '-')}",
        "package": "xlcraft",
        "purpose": purpose,
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def record(results: Path, suite: str = "style_lines") -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/{suite}.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, rows in sheets(results / "artifacts" / f"{suite}.xlsx").items():
        status = steps.get(name, {}).get("status", "absent")
        lines.append(f"{name}\tstatus\t{status}")
        lines += [f"{name}\t{row}" for row in rows]
    target = ROOT / "tests" / "captures" / "windows" / f"{suite}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac(cases: dict[str, dict[str, Any]] = CASES, suite: str = "style_lines") -> None:
    """Run every case in Excel for Mac and save the workbook into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / f"{suite}_mac.xlsx"
    path.unlink(missing_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": []}

    def tell(*lines: str) -> None:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log["steps"].append(f"{lines[0][:90]!r}: {r.returncode} {r.stderr.strip()[:160]}")

    def ws(name: str) -> str:
        return f'worksheet "{name}" of active workbook'

    names = list(cases)
    tell("activate", "make new workbook", "delay 1")
    tell(f'set name of worksheet 1 of active workbook to "{names[0]}"')
    for before, name in itertools.pairwise(names):
        tell(f'make new worksheet at after {ws(before)} with properties {{name:"{name}"}}')
    for name, case in cases.items():
        for ref, text in SETUP_CELLS.items():
            value = text if re.fullmatch(r"[\d.]+", text) else f'"{text}"'
            tell(f'set value of range "{ref}" of {ws(name)} to {value}')
        for fmt in case.get("before", []):
            for line in _mac_format(f'range "{fmt["range"]}" of {ws(name)}', fmt):
                tell(line)
        lines, style = case["style"]
        tell(f'set style object of range "{lines}" of {ws(name)} to style "{style}" of '
             "active workbook")  # fmt: skip
    tell(f"activate object {ws(names[0])}")
    tell("set display alerts to false",
         f'save workbook as active workbook filename "{path}" file format workbook normal '
         "file format", "set display alerts to true")  # fmt: skip
    tell("close active workbook saving no")
    shutil.copy(path, BUILD / path.name)
    (BUILD / f"{suite}_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print("\n".join(s for s in log["steps"] if ": 0 " not in s) or "every step ok")


def mac_record(build: Path, suite: str = "style_lines") -> Path:
    from capture.excel import ROOT

    log = json.loads((build / f"{suite}_mac.json").read_text(encoding="utf-8"))
    failed = [s for s in log["steps"] if ": 0 " not in s]
    lines = [f"# capture/{suite}.py mac; Excel for Mac {log['excel']}, AppleScript; "
             f"{len(failed)} steps failed"]  # fmt: skip
    for name, rows in sheets(build / f"{suite}_mac.xlsx").items():
        lines += [f"{name}\t{row}" for row in rows]
    target = ROOT / "tests" / "captures" / f"{suite}_mac.tsv"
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
