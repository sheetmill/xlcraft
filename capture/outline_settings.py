"""What Excel writes when Outline Settings changes where summaries go: ``outline_settings``.

    uv run python -m capture.outline_settings job OUT_DIR       # the Windows job's folder
    uv run python -m capture.outline_settings record RESULTS    # windows/outline_settings.tsv
    uv run python -m capture.outline_settings mac               # Excel for Mac: drives it
    uv run python -m capture.outline_settings mac-record BUILD  # outline_settings_mac.tsv

Excel is driven only by the job and the ``mac`` action. A new workbook, one sheet per case, with
texts in A1:A10 and A1:F1, as ``capture/outline.py`` makes them. Each case groups whole rows or
columns and hides their detail as ``capture/outline.py``'s Mac twin does (the lines selected through
AppleScript, Command+Shift+K; the Data menu's Group and Outline items), then sets where the
outline's summary rows or columns go through AppleScript's ``outline object`` of the sheet
(``summary row``, ``summary column``: the object model's ``Outline.SummaryRow`` and
``SummaryColumn``, which Data > Outline Settings sets), in the order the case gives. Recorded per
sheet as ``capture/outline.py`` records it: its ``<sheetPr>``, its ``<sheetFormatPr>``, its
``<col>`` elements and its rows' elements, as saved; so whether a change of setting moves or keeps
the collapse marks and hidden lines already there. The Windows job groups and hides by a person's
keys as ``capture/outline.py``'s job does, and sets the summaries' side through the job format's
``outline_settings`` (``Outline.SummaryRow``, ``SummaryColumn``).
"""

from __future__ import annotations

import argparse
import datetime as dt
import itertools
import json
from pathlib import Path
from typing import Any

from capture.outline import COLUMNS, GROUP, HIDE, ROWS, SHOW, outline

# case -> steps: ("group", lines), ("hide", cell), ("show", cell), ("row", "above"|"below"),
# ("column", "left"|"right")
CASES: dict[str, list[tuple[str, str]]] = {
    "setting_only": [("row", "above")],
    "expanded_rows": [("group", "3:5"), ("row", "above")],
    "collapsed_rows": [("group", "3:5"), ("hide", "A3"), ("row", "above")],
    "collapse_after": [("group", "3:5"), ("row", "above"), ("hide", "A3")],
    "back_below": [("row", "above"), ("group", "3:5"), ("hide", "A3"), ("row", "below")],
    "nested_inner": [("group", "3:7"), ("group", "4:5"), ("hide", "A4"), ("row", "above")],
    "collapsed_columns": [("group", "C:D"), ("hide", "C1"), ("column", "left")],
    "show_after": [("group", "3:5"), ("hide", "A3"), ("row", "above"), ("show", "A2")],
}
SETTINGS = {
    ("row", "above"): "set summary row of outline object of {ws} to summary above",
    ("row", "below"): "set summary row of outline object of {ws} to summary below",
    ("column", "left"): "set summary column of outline object of {ws} to summary on left",
    ("column", "right"): "set summary column of outline object of {ws} to summary on right",
}


def _cells(lines: str) -> tuple[str, list[Any]]:
    """The cells the Windows keys start from for whole ``lines`` (``3:5``, ``C:D``), and the keys
    that select the lines from them."""
    first, last = lines.split(":")
    if first.isdigit():
        return f"A{first}:A{last}", ROWS
    return f"{first}1:{last}1", COLUMNS


def job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    names = list(CASES)
    steps.append({"op": "rename_sheet", "sheet": "Sheet1", "name": names[0]})
    for before, name in itertools.pairwise(names):
        steps.append({"op": "add_sheet", "name": name, "after": before})
    for name, case in CASES.items():
        steps.append({"op": "write", "range": f"{name}!A1:A10",
                      "values": [[f"row {r}"] for r in range(1, 11)]})  # fmt: skip
        steps.append({"op": "write", "range": f"{name}!B1:F1",
                      "values": [[f"col {c}" for c in "BCDEF"]]})  # fmt: skip
        for n, (kind, arg) in enumerate(case):
            step_id = f"{name}__{n}"
            if kind == "group":
                cells, select = _cells(arg)
                steps.append({"op": "press_keys", "id": step_id, "sheet": name,
                              "select": f"{name}!{cells}", "keys": select + GROUP})  # fmt: skip
            elif kind in ("hide", "show"):
                keys = HIDE if kind == "hide" else SHOW
                steps.append({"op": "press_keys", "id": step_id, "sheet": name,
                              "select": f"{name}!{arg}", "keys": keys})  # fmt: skip
            else:
                key = "summary_row" if kind == "row" else "summary_column"
                steps.append({"op": "outline_settings", "id": step_id, "sheet": name, key: arg})
    steps.append({"op": "save_as", "name": "outline_settings.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-outline-settings",
        "package": "xlcraft",
        "purpose": "xlcraft outline settings: where summaries go, set before or after lines are "
        "grouped and collapsed",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/outline_settings.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, found in outline(results / "artifacts" / "outline_settings.xlsx").items():
        status = sorted(
            {str(s.get("status")) for k, s in steps.items() if k.startswith(name + "__")}
        )
        lines.append(f"{name}\tstatus\t{','.join(status) or 'absent'}")
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / "outline_settings.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Run every case in Excel for Mac and save the workbook into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "outline_settings_mac.xlsx"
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
    for name, steps in CASES.items():
        for r in range(1, 11):
            tell(f'set value of range "A{r}" of {ws(name)} to "row {r}"')
        for c in "BCDEF":
            tell(f'set value of range "{c}1" of {ws(name)} to "col {c}"')
        tell(f"activate object {ws(name)}")
        for kind, arg in steps:
            if kind == "group":
                tell(f'select range "{arg}" of {ws(name)}', "activate")
                osascript("delay 0.5")
                r = osascript('tell application "System Events" to keystroke "k" using '
                              "{command down, shift down}")  # fmt: skip
                log["steps"].append(f"keys k: {r.returncode} {r.stderr.strip()[:160]}")
                osascript("delay 1")
            elif kind in ("hide", "show"):
                item = "Show Detail" if kind == "show" else "Hide Detail"
                tell(f'select range "{arg}" of {ws(name)}', "activate")
                r = osascript('tell application "System Events" to tell process "Microsoft Excel" '
                              f'to click menu item "{item}" of menu 1 of menu item "Group and '
                              'Outline" of menu "Data" of menu bar 1')  # fmt: skip
                log["steps"].append(f"menu {item}: {r.returncode} {r.stderr.strip()[:160]}")
                osascript("delay 1")
            else:
                tell(SETTINGS[kind, arg].format(ws=ws(name)))
    tell(f"activate object {ws(names[0])}")
    tell("set display alerts to false",
         f'save workbook as active workbook filename "{path}" file format workbook normal '
         "file format", "set display alerts to true")  # fmt: skip
    tell("close active workbook saving no")
    shutil.copy(path, BUILD / path.name)
    (BUILD / "outline_settings_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print("\n".join(s for s in log["steps"] if ": 0 " not in s) or "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "outline_settings_mac.json").read_text(encoding="utf-8"))
    failed = [s for s in log["steps"] if ": 0 " not in s]
    lines = [
        f"# capture/outline_settings.py mac; Excel for Mac {log['excel']}, Command+Shift+K, "
        f"the Data menu, AppleScript's outline object; {len(failed)} steps failed"
    ]
    for name, found in outline(build / "outline_settings_mac.xlsx").items():
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "outline_settings_mac.tsv"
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
    elif args.action == "record":
        print(record(Path(args.path)))
    elif args.action == "mac":
        mac()
    else:
        print(mac_record(Path(args.path)))


if __name__ == "__main__":
    main()
