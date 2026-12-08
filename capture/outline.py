"""What Excel writes when it groups rows and columns: ``outline``.

    uv run python -m capture.outline job OUT_DIR      # the Windows job's folder
    uv run python -m capture.outline record RESULTS   # windows/outline.tsv
    uv run python -m capture.outline levels-job OUT_DIR       # Windows: the level buttons
    uv run python -m capture.outline levels-record RESULTS    # windows/outline_levels.tsv
    uv run python -m capture.outline mac              # Excel for Mac: drives it
    uv run python -m capture.outline mac-record BUILD # outline_mac.tsv

Excel is driven only by the job and the ``mac`` action. A new workbook, one sheet per case, with
texts in A1:A10 and A1:F1. Each case's commands are a person's keys on whole rows or columns,
selected from their cells (Shift+Space, Ctrl+Space): Data > Group (Shift+Alt+Right), Ungroup
(Shift+Alt+Left), Hide Detail and Show Detail (Alt A H, Alt A J). Recorded per sheet: its
``<sheetPr>``, its ``<sheetFormatPr>``, its ``<col>`` elements and its rows' elements, as saved.

The Mac twin selects the lines through AppleScript and groups and ungroups them by the Mac's keys
(Command+Shift+K, Command+Shift+J), and hides and shows detail through the Data menu's Group and
Outline items, with the same cells selected as on Windows.

The levels job groups rows 2 to 9 and 3 to 5 and columns C to E through the object model (the
job format's ``group``) and then shows outline levels as the level buttons do
(``Outline.ShowLevels``, the job format's ``show_levels``), one case per sheet.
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

GROUP = [{"chord": ["shift", "alt", "right"]}, {"wait": 1}]
UNGROUP = [{"chord": ["shift", "alt", "left"]}, {"wait": 1}]
HIDE = [{"key": "alt"}, {"wait": 1}, "a", {"wait": 1}, "h", {"wait": 2}]
SHOW = [{"key": "alt"}, {"wait": 1}, "a", {"wait": 1}, "j", {"wait": 2}]
ROWS = [{"chord": ["shift", "space"]}, {"wait": 1}]
COLUMNS = [{"chord": ["ctrl", "space"]}, {"wait": 1}]
# case -> commands, each (cells selected first, keys)
CASES: dict[str, list[tuple[str, list[Any]]]] = {
    "rows_3_5": [("A3:A5", ROWS + GROUP)],
    "nested": [("A3:A7", ROWS + GROUP), ("A4:A5", ROWS + GROUP)],
    "columns_c_d": [("C1:D1", COLUMNS + GROUP)],
    "ungroup_inner": [("A3:A7", ROWS + GROUP), ("A4:A5", ROWS + GROUP), ("A4:A5", ROWS + UNGROUP)],
    "collapse_rows": [("A3:A5", ROWS + GROUP), ("A3", HIDE)],
    "collapse_columns": [("C1:D1", COLUMNS + GROUP), ("C1", HIDE)],
    "row_1": [("A1:A2", ROWS + GROUP)],
    "expand": [("A3:A5", ROWS + GROUP), ("A3", HIDE), ("A6", SHOW)],
}


def job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    names = list(CASES)
    steps.append({"op": "rename_sheet", "sheet": "Sheet1", "name": names[0]})
    for before, name in itertools.pairwise(names):
        steps.append({"op": "add_sheet", "name": name, "after": before})
    for name, commands in CASES.items():
        steps.append({"op": "write", "range": f"{name}!A1:A10",
                      "values": [[f"row {r}"] for r in range(1, 11)]})  # fmt: skip
        steps.append({"op": "write", "range": f"{name}!B1:F1",
                      "values": [[f"col {c}" for c in "BCDEF"]]})  # fmt: skip
        for n, (cells, keys) in enumerate(commands):
            steps.append({"op": "press_keys", "id": f"{name}__{n}", "sheet": name,
                          "select": f"{name}!{cells}", "keys": keys})  # fmt: skip
    steps.append({"op": "save_as", "name": "outline.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-outline",
        "package": "xlcraft",
        "purpose": "xlcraft outline: rows and columns grouped, ungrouped, collapsed by keys",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def outline(path: Path) -> dict[str, list[str]]:
    """Each sheet's ``<sheetPr>``, ``<sheetFormatPr>``, ``<col>`` and row elements."""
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
        pr = re.search(r"<sheetPr\b.*?(?:/>|</sheetPr>)", xml, re.S)
        found = [f"sheetPr\t{pr.group(0) if pr else '-'}"]
        fmt = re.search(r"<sheetFormatPr\b[^>]*/>", xml)
        found.append(f"sheetFormatPr\t{fmt.group(0) if fmt else '-'}")
        found += [f"col\t{c}" for c in re.findall(r"<col\b[^>]*/>", xml)]
        found += [f"row\t{r}>" for r in re.findall(r"<row\b[^>]*?(?=/?>)", xml)]
        out[name] = found
    return out


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/outline.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, found in outline(results / "artifacts" / "outline.xlsx").items():
        status = sorted(
            {str(s.get("status")) for k, s in steps.items() if k.startswith(name + "__")}
        )
        lines.append(f"{name}\tstatus\t{','.join(status) or 'absent'}")
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / "outline.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def _mac_lines(cells: str, keys: list[Any]) -> str:
    """The whole lines the Windows keys select from ``cells`` (Shift+Space rows, Ctrl+Space)."""
    first, _, last = cells.partition(":")
    last = last or first
    if keys[:1] == ROWS[:1]:
        return f"{first.lstrip('ABCDEFG')}:{last.lstrip('ABCDEFG')}"
    return f"{first.rstrip('0123456789')}:{last.rstrip('0123456789')}"


# case -> show_levels steps, each (row_levels, column_levels), after the levels job's groups
LEVELS: dict[str, list[tuple[int | None, int | None]]] = {
    "rows_1": [(1, None)],
    "rows_2": [(2, None)],
    "rows_1_then_3": [(1, None), (3, None)],
    "columns_1": [(None, 1)],
}


def levels_job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    names = list(LEVELS)
    steps.append({"op": "rename_sheet", "sheet": "Sheet1", "name": names[0]})
    for before, name in itertools.pairwise(names):
        steps.append({"op": "add_sheet", "name": name, "after": before})
    for name, shows in LEVELS.items():
        steps.append({"op": "write", "range": f"{name}!A1:A10",
                      "values": [[f"row {r}"] for r in range(1, 11)]})  # fmt: skip
        steps.append({"op": "group", "rows": f"{name}!2:9"})
        steps.append({"op": "group", "rows": f"{name}!3:5"})
        steps.append({"op": "group", "columns": f"{name}!C:E"})
        for n, (rows, columns) in enumerate(shows):
            step: dict[str, Any] = {"op": "show_levels", "id": f"{name}__{n}", "sheet": name}
            if rows is not None:
                step["row_levels"] = rows
            if columns is not None:
                step["column_levels"] = columns
            steps.append(step)
    steps.append({"op": "save_as", "name": "outline_levels.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-outline-levels",
        "package": "xlcraft",
        "purpose": "xlcraft outline: levels shown as the level buttons show them",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def levels_record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/outline.py levels job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, found in outline(results / "artifacts" / "outline_levels.xlsx").items():
        status = sorted(
            {str(s.get("status")) for k, s in steps.items() if k.startswith(name + "__")}
        )
        lines.append(f"{name}\tstatus\t{','.join(status) or 'absent'}")
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / "outline_levels.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Run every case in Excel for Mac and save the workbook into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "outline_mac.xlsx"
    path.unlink(missing_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": []}

    def tell(*lines: str) -> None:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log["steps"].append(f"{lines[0][:90]!r}: {r.returncode} {r.stderr.strip()[:160]}")

    def press(key: str) -> None:
        r = osascript('tell application "System Events" to keystroke "' + key
                      + '" using {command down, shift down}')  # fmt: skip
        log["steps"].append(f"keys {key}: {r.returncode} {r.stderr.strip()[:160]}")
        osascript("delay 1")

    def ws(name: str) -> str:
        return f'worksheet "{name}" of active workbook'

    names = list(CASES)
    tell("activate", "make new workbook", "delay 1")
    tell(f'set name of worksheet 1 of active workbook to "{names[0]}"')
    for before, name in itertools.pairwise(names):
        tell(f'make new worksheet at after {ws(before)} with properties {{name:"{name}"}}')
    for name, commands in CASES.items():
        for r in range(1, 11):
            tell(f'set value of range "A{r}" of {ws(name)} to "row {r}"')
        for c in "BCDEF":
            tell(f'set value of range "{c}1" of {ws(name)} to "col {c}"')
        tell(f"activate object {ws(name)}")
        for cells, keys in commands:
            if keys in (HIDE, SHOW):
                item = "Show Detail" if keys == SHOW else "Hide Detail"
                tell(f'select range "{cells}" of {ws(name)}', "activate")
                r = osascript('tell application "System Events" to tell process "Microsoft Excel" '
                              f'to click menu item "{item}" of menu 1 of menu item "Group and '
                              'Outline" of menu "Data" of menu bar 1')  # fmt: skip
                log["steps"].append(f"menu {item}: {r.returncode} {r.stderr.strip()[:160]}")
                osascript("delay 1")
                continue
            tell(f'select range "{_mac_lines(cells, keys)}" of {ws(name)}', "activate")
            osascript("delay 0.5")
            press("k" if keys[-2:] == GROUP else "j")
    tell(f"activate object {ws(names[0])}")
    tell("set display alerts to false",
         f'save workbook as active workbook filename "{path}" file format workbook normal '
         "file format", "set display alerts to true")  # fmt: skip
    tell("close active workbook saving no")
    shutil.copy(path, BUILD / path.name)
    (BUILD / "outline_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print("\n".join(s for s in log["steps"] if ": 0 " not in s) or "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "outline_mac.json").read_text(encoding="utf-8"))
    failed = [s for s in log["steps"] if ": 0 " not in s]
    lines = [f"# capture/outline.py mac; Excel for Mac {log['excel']}, Command+Shift+K and J, "
             f"the Data menu; {len(failed)} steps failed"]  # fmt: skip
    for name, found in outline(build / "outline_mac.xlsx").items():
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "outline_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "action", choices=["job", "record", "levels-job", "levels-record", "mac", "mac-record"]
    )
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.path), job(stamp), []))
    elif args.action == "levels-job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.path), levels_job(stamp), []))
    elif args.action == "levels-record":
        print(levels_record(Path(args.path)))
    elif args.action == "mac":
        mac()
    elif args.action == "mac-record":
        print(mac_record(Path(args.path)))
    else:
        print(record(Path(args.path)))


if __name__ == "__main__":
    main()
