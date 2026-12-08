"""What Excel writes when it freezes panes: ``freeze_panes``.

    uv run python -m capture.freeze_panes job OUT_DIR       # the Windows job's folder
    uv run python -m capture.freeze_panes record RESULTS    # tests/captures/windows/freeze_panes.tsv
    uv run python -m capture.freeze_panes mac               # Excel for Mac (AppleScript): drives it
    uv run python -m capture.freeze_panes mac-record BUILD  # tests/captures/freeze_panes_mac.tsv

Excel is driven only by the job and the ``mac`` action. A new workbook, one sheet per case: the
sheet scrolled and a cell selected (the job format's ``view``), then View > Freeze Panes and its
two other commands by a person's keys (Alt W F, then F, R or C), once or twice. Recorded per sheet:
its ``<sheetView>`` as saved, the pane and the selections in it. The Mac twin selects and scrolls
through AppleScript and freezes through the window's ``freeze panes`` (its object model; the Mac
has no key tips), for the cases that have no Freeze Top Row or First Column.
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

# case -> the commands, each (selected cell, scroll row, scroll column, command key)
CASES: dict[str, list[tuple[str, int, int, str]]] = {
    "at_b2": [("B2", 1, 1, "f")],
    "at_a2": [("A2", 1, 1, "f")],
    "at_b1": [("B1", 1, 1, "f")],
    "at_d5": [("D5", 1, 1, "f")],
    "at_a1": [("A1", 1, 1, "f")],
    "scrolled": [("E15", 10, 3, "f")],
    "scrolled_above": [("C3", 10, 1, "f")],
    "top_row": [("D5", 1, 1, "r")],
    "top_row_scrolled": [("D15", 10, 1, "r")],
    "first_column": [("D5", 1, 1, "c")],
    "refreeze_unfreezes": [("B2", 1, 1, "f"), ("C3", 1, 1, "f")],
    "top_row_over_frozen": [("C3", 1, 1, "f"), ("D5", 1, 1, "r")],
}
MAC_CASES = [name for name, commands in CASES.items() if all(c[3] == "f" for c in commands)]


def job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    names = list(CASES)
    steps.append({"op": "rename_sheet", "sheet": "Sheet1", "name": names[0]})
    for before, name in itertools.pairwise(names):
        steps.append({"op": "add_sheet", "name": name, "after": before})
    for name, commands in CASES.items():
        for n, (cell, row, column, key) in enumerate(commands):
            steps.append({"op": "view", "sheet": name, "select": f"{name}!{cell}",
                          "scroll_row": row, "scroll_column": column})  # fmt: skip
            keys: list[Any] = [{"key": "alt"}, {"wait": 1}, "w", {"wait": 1}, "f", {"wait": 1},
                               key, {"wait": 2}]  # fmt: skip
            steps.append({"op": "press_keys", "id": f"{name}.{n}", "sheet": name, "keys": keys})
    steps.append({"op": "view", "sheet": names[0], "select": f"{names[0]}!B2"})
    steps.append({"op": "save_as", "name": "freeze_panes.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-freeze-panes",
        "package": "xlcraft",
        "purpose": "xlcraft freeze panes: what Excel writes for Freeze Panes, Top Row, First Column",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def views(path: Path) -> dict[str, list[str]]:
    """Each sheet's ``<sheetView>`` elements, one line per element inside them."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n).decode("utf-8", "replace") for n in z.namelist()
                 if n.endswith((".xml", ".rels"))}  # fmt: skip
    rels = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"',
                           parts["xl/_rels/workbook.xml.rels"]))  # fmt: skip
    out: dict[str, list[str]] = {}
    for name, rid in re.findall(
        r'<sheet name="([^"]+)" sheetId="\d+"[^>]*?r:id="([^"]+)"', parts["xl/workbook.xml"]
    ):
        xml = parts["xl/" + rels[rid].removeprefix("/xl/")]
        block = re.search(r"<sheetViews>(.*?)</sheetViews>", xml, re.S)
        out[name] = re.findall(r"<[^/][^>]*>", block.group(1)) if block else ["-"]
    return out


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/freeze_panes.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, elements in views(results / "artifacts" / "freeze_panes.xlsx").items():
        status = sorted(
            {str(s.get("status")) for k, s in steps.items() if k.startswith(name + ".")}
        )
        lines.append(f"{name}\tstatus\t{','.join(status) or 'absent'}")
        lines += [f"{name}\tview\t{e}" for e in elements]
    target = ROOT / "tests" / "captures" / "windows" / "freeze_panes.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Run the Freeze Panes cases in Excel for Mac and save the workbook into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "freeze_panes_mac.xlsx"
    path.unlink(missing_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": []}

    def tell(*lines: str) -> None:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log["steps"].append(f"{lines[0][:90]!r}: {r.returncode} {r.stderr.strip()[:160]}")

    def ws(name: str) -> str:
        return f'worksheet "{name}" of active workbook'

    tell("activate", "make new workbook", "delay 1")
    tell(f'set name of worksheet 1 of active workbook to "{MAC_CASES[0]}"')
    for before, name in itertools.pairwise(MAC_CASES):
        tell(f'make new worksheet at after {ws(before)} with properties {{name:"{name}"}}')
    for name in MAC_CASES:
        for cell, row, column, _ in CASES[name]:
            tell(f"activate object {ws(name)}")
            tell(f'select range "{cell}" of {ws(name)}')
            tell(f"set scroll row of active window to {row}",
                 f"set scroll column of active window to {column}")  # fmt: skip
            tell("set freeze panes of active window to not (freeze panes of active window)")
    tell(f"activate object {ws(MAC_CASES[0])}")
    tell("set display alerts to false",
         f'save workbook as active workbook filename "{path}" file format workbook normal '
         "file format", "set display alerts to true")  # fmt: skip
    tell("close active workbook saving no")
    shutil.copy(path, BUILD / path.name)
    (BUILD / "freeze_panes_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print("\n".join(s for s in log["steps"] if ": 0 " not in s) or "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "freeze_panes_mac.json").read_text(encoding="utf-8"))
    failed = [s for s in log["steps"] if ": 0 " not in s]
    lines = [f"# capture/freeze_panes.py mac; Excel for Mac {log['excel']}, AppleScript's "
             f"freeze panes; {len(failed)} steps failed"]  # fmt: skip
    for name, elements in views(build / "freeze_panes_mac.xlsx").items():
        lines += [f"{name}\tview\t{e}" for e in elements]
    target = ROOT / "tests" / "captures" / "freeze_panes_mac.tsv"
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
