"""Excel's Slicer Settings dialog taken step by step: ``slicer_settings``.

    uv run python -m capture.slicer_settings job OUT_DIR       # the Windows job's folder
    uv run python -m capture.slicer_settings record RESULTS    # windows/<suite>.tsv
    uv run python -m capture.slicer_settings mac               # Excel for Mac: drives it
    uv run python -m capture.slicer_settings mac-record BUILD  # <suite>_mac.tsv

Excel is driven only by the job and the ``mac`` action. Every workbook is ``dates.xlsx`` of xlio's
capture ``pivot_slicer_filters``, made by Excel: a pivot table on sheet ``Pivot`` with a slicer on
Product, whose item ``cherry`` a date filter leaves without data. The slicer is selected by keys
(Ctrl+G, Special, Objects) and its settings opened from its menu (Shift+F10, Slicer Settings); each
control is turned over by its own letter: A ascending, G descending, M "Use Custom Lists when
sorting", H "Hide items with no data", V "Visually indicate items with no data", I "Show items with
no data last", O "Show items deleted from the data source". Each case is a list of acts
(:data:`CASES`): the dialog with its letters and OK; the copy saved last opened again; a second
slicer, on Region, put on sheet ``Data``; a sheet protected; an item chosen through the object
model; a sheet's first drawing looked for by Ctrl+Alt+5, which reaches one where Go To Special is
off.
Operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
Recorded after each act: the step's status, with the error or the box Excel showed; from the copy
saved then, each slicer cache's settings and items (``s``: chosen, ``nd``: without data), each
slicer's attributes and the pivot table's cells.

On the Mac the slicer is selected through AppleScript (``select shape``), its settings opened by the
Slicer tab's button and each control clicked by its name, through System Events. Its cases with a
second slicer open the copy Excel for Windows saved after adding it
(``windows/slicer_settings/elsewhere.xlsx``), and none chooses an item: AppleScript reaches no
slicer.
"""

from __future__ import annotations

import argparse
import datetime as dt
import io
import json
import re
import shutil
import zipfile
from pathlib import Path
from typing import Any

from capture import archives

ROOT = Path(__file__).resolve().parents[1]
SUITE = "slicer_settings"
BASE = ROOT / "tests/captures/xlio/files/pivot_slicer_filters/dates.xlsx"
ELSEWHERE = ROOT / "tests/captures/windows" / SUITE / "elsewhere.xlsx"
_WAIT = {"wait": 1}
_ENTER = {"key": "enter"}
_SELECT = [{"chord": ["ctrl", "g"]}, _WAIT, {"chord": ["alt", "s"]}, _WAIT, "b", _WAIT, _ENTER,
           _WAIT]  # fmt: skip
_OPEN = [{"key": "shift_f10"}, _WAIT, "e", {"wait": 2}]
Act = tuple[Any, ...]
_ELSEWHERE: list[Act] = [("slicer", "Region", "Data"), ("protect", "Pivot", {})]
CASES: dict[str, list[Act]] = {
    # the marks of the items without data taken off and given again
    "marks_again": [("dialog", "Pivot", "v"), ("dialog", "Pivot", "v")],
    "marks_again_reopened": [("dialog", "Pivot", "v"), ("reopen",), ("dialog", "Pivot", "v")],
    "in_place_again": [
        ("dialog", "Pivot", "i"), ("dialog", "Pivot", "v"), ("dialog", "Pivot", "v"),
    ],
    "in_place_again_reopened": [("dialog", "Pivot", "i"), ("dialog", "Pivot", "v"), ("reopen",),
                                ("dialog", "Pivot", "v")],
    "in_place_one_dialog": [("dialog", "Pivot", "i"), ("dialog", "Pivot", "vv")],
    # hidden beside the marks, and back
    "hidden_again": [("dialog", "Pivot", "i"), ("dialog", "Pivot", "h"), ("dialog", "Pivot", "h")],
    "unmarked_hidden": [("dialog", "Pivot", "v"), ("dialog", "Pivot", "h"), ("reopen",),
                        ("dialog", "Pivot", "h")],
    "hidden_unmarked": [("dialog", "Pivot", "h"), ("dialog", "Pivot", "v")],
    "others": [("dialog", "Pivot", "g"), ("dialog", "Pivot", "m"), ("dialog", "Pivot", "o")],
    # the pivot table's sheet protected, the slicer on another
    "protected_sort": [*_ELSEWHERE, ("dialog", "Data", "g")],
    "protected_marks": [*_ELSEWHERE, ("dialog", "Data", "v")],
    "protected_hide": [*_ELSEWHERE, ("dialog", "Data", "h")],
    "protected_deleted": [*_ELSEWHERE, ("dialog", "Data", "o")],
    "protected_pivots_allowed": [
        ("slicer", "Region", "Data"), ("protect", "Pivot", {"allow_using_pivot_tables": True}),
        ("dialog", "Data", "g"),
    ],
    "protected_choice": [*_ELSEWHERE, ("choose", "Slicer_Region", "North")],
    # the slicer's own sheet protected
    "own_sheet": [("slicer", "Region", "Data"), ("protect", "Data", {}), ("look", "Data")],
    "own_sheet_objects_allowed": [
        ("slicer", "Region", "Data"), ("protect", "Data", {"drawing_objects": False}),
        ("look_dialog", "Data", "g"),
    ],
}  # fmt: skip


def _step(act: Act, case: str, k: int) -> dict[str, Any]:
    kind = act[0]
    if kind == "reopen":
        return {"op": "reopen", "name": f"{case}__{k - 1}.xlsx"}
    if kind == "slicer":
        return {"op": "slicer", "pivot": "PT", "field": act[1], "sheet": act[2]}
    if kind == "protect":
        return {"op": "protect", "sheet": act[1], **act[2]}
    if kind == "choose":
        return {"op": "slicer_select", "cache": act[1], "selected": [act[2]]}
    keys: list[Any]
    reach = [{"chord": ["ctrl", "alt", "5"]}, _WAIT] if kind.startswith("look") else _SELECT
    if kind == "look":
        keys = [*reach, {"picture": f"{case}_{k}"}, {"key": "escape"}, _WAIT]
    else:
        letters = [x for c in act[2] for x in ({"chord": ["alt", c]}, _WAIT)]
        keys = [*reach, *_OPEN, {"picture": f"{case}_{k}_before"}, *letters,
                {"picture": f"{case}_{k}"}, _ENTER, {"wait": 2}]  # fmt: skip
    return {"op": "press_keys", "sheet": act[1], "select": "A1", "alerts": True, "keys": keys}


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-slicer-settings"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for case, acts in CASES.items():
        shutil.copyfile(archives.workbook(BASE), out / "files" / f"{case}.xlsx")
        steps: list[dict[str, Any]] = [{"op": "open"}]
        for k, act in enumerate(acts, start=1):
            steps.append({"id": f"{case}__{k}", **_step(act, case, k)})
            steps.append({"op": "save_as", "name": f"{case}__{k}.xlsx", "format": "xlsx"})
        steps.append({"op": "close", "save": False})
        workbooks.append({"file": f"{case}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft slicers: the Slicer Settings dialog turned over and back, and with "
        "the pivot table's or the slicer's sheet protected",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def settings(data: bytes) -> list[str]:
    """A workbook's slicer caches, slicers and pivot table cells, as the module says."""
    import xlio

    lines = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for name in sorted(z.namelist()):
            text = z.read(name).decode("utf-8") if name.startswith("xl/slicer") else ""
            if re.fullmatch(r"xl/slicerCaches/\w+\.xml", name):
                cache = re.search(r'<slicerCacheDefinition\b[^>]*?\sname="([^"]*)"', text)
                tabular = re.search(r"<tabular\b([^>]*)>", text)
                assert cache is not None
                assert tabular is not None
                said = sorted(re.findall(r'(?:sortOrder|customListSort|crossFilter|showMissing)='
                                         r'"[^"]*"', tabular[1]))  # fmt: skip
                if "slicerCacheHideItemsWithNoData" in text:
                    said.append("hidden")
                items = []
                for item in re.findall(r"<i\b[^>]*>", text):
                    a = dict(re.findall(r'(\w+)="([^"]*)"', item))
                    items.append(a["x"] + "".join(f" {m}" for m in ("s", "nd") if a.get(m) == "1"))
                lines.append(f"cache\t{cache[1]}\t{' '.join(said) or '-'}\t{', '.join(items)}")
            elif re.fullmatch(r"xl/slicers/\w+\.xml", name):
                for view in re.findall(r"<slicer\b[^>]*>", text):
                    lines.append("slicer\t" + " ".join(sorted(
                        f'{k}="{v}"' for k, v in re.findall(r'\s([\w:]+)="([^"]*)"', view)
                        if "uid" not in k)))  # fmt: skip
    with xlio.open(io.BytesIO(data)) as book:
        cells = [f"{c.row},{c.column}={c.value}" for c in book["Pivot"].cells()
                 if c.value is not None]  # fmt: skip
    return [*lines, "cells\t" + "; ".join(cells)]


BOXES = {
    "a": "Ascending (A to Z)", "g": "Descending (Z to A)", "m": "Use Custom Lists when sorting",
    "h": "Hide items with no data", "v": "Visually indicate items with no data",
    "i": "Show items with no data last", "o": "Show items deleted from the data source",
}  # fmt: skip
MAC = [c for c in CASES if c != "protected_choice"]
_PRESSED = """on pressed(e, wanted)
tell application "System Events"
repeat with x in (UI elements of e)
set n to ""
try
set n to name of x as text
end try
if n is wanted then
if not (enabled of x) then return "disabled"
click x
return "clicked"
end if
set r to my pressed(x, wanted)
if r is not "" then return r
end repeat
end tell
return ""
end pressed
"""


def mac() -> None:
    """Run the cases of :data:`MAC` in Excel for Mac; the copies and the log in
    ``capture/build``."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def said(script: str) -> str:
        r = osascript(script)
        out = " ".join(r.stdout.split())[:300]
        return f"ok {out}".strip() if r.returncode == 0 else (
            f"error {' '.join(r.stderr.split())[-200:]}")  # fmt: skip

    def tell(*lines: str) -> str:
        return said('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")

    def person(*lines: str) -> str:
        return said('tell application "System Events" to tell process "Microsoft Excel"\n'
                    + "\n".join(lines) + "\nend tell")  # fmt: skip

    def press(where: str, name: str) -> str:
        return said(f'{_PRESSED}tell application "System Events" to tell process "Microsoft Excel" '
                    f'to set g to {where}\nreturn my pressed(g, "{name}")')  # fmt: skip

    def settings_of(sheet: str, letters: str) -> str:
        out = [
            tell(
                "activate",
                f'activate object worksheet "{sheet}" of active workbook',
                'select range "A1" of active sheet',
                "select shape 1 of active sheet",
                "delay 1",
            ),
        ]
        found = press("tab group 1 of window 1", "Slicer Settings")
        if "clicked" not in found:  # another tab is shown; a click on the one shown folds it
            person('click (first radio button of tab group 1 of window 1 whose name is "Slicer")',
                   "delay 1")  # fmt: skip
            found = press("tab group 1 of window 1", "Slicer Settings")
        out.append(found)
        tell("delay 1")
        for letter in letters:
            out.append(f"{letter} {press('window 1', BOXES[letter])}")
        seen = person('set out to ""', "repeat with b in (checkboxes of window 1)",
                      'set out to out & (name of b) & "=" & (value of b) & "; "', "end repeat",
                      "return out")  # fmt: skip
        out.append(press("window 1", "OK"))
        out.append(person("delay 2", "return name of windows"))
        return " | ".join([*out, seen])

    tell("activate", "set display alerts to true")
    for case in MAC:
        acts = CASES[case]
        src = CONTAINER / f"{SUITE}_{case}.xlsx"
        src.unlink(missing_ok=True)
        second = acts[0][0] == "slicer"
        shutil.copyfile(ELSEWHERE if second else archives.workbook(BASE), src)
        steps = log["steps"][case] = []
        opened = f'open workbook workbook file name "{src}" update links do not update links'
        steps.append({"act": "open", "said": tell(opened)})
        for k, act in enumerate(acts, start=1):
            kind = act[0]
            if kind == "slicer":
                done = "ok in the workbook opened"
            elif kind == "reopen":
                back = CONTAINER / f"{SUITE}_{case}_{k - 1}.mac.xlsx"
                done = tell("close active workbook saving no", opened.replace(str(src), str(back)))
            elif kind == "protect":
                options = {"drawing_objects": " drawing objects false",
                           "allow_using_pivot_tables": " allow using pivot table true"}  # fmt: skip
                done = tell(f'protect worksheet (worksheet "{act[1]}" of active workbook)'
                            + "".join(options[o] for o in act[2]))  # fmt: skip
            elif kind == "look":
                done = tell(f'activate object worksheet "{act[1]}" of active workbook',
                            'select range "A1" of active sheet', "select shape 1 of active sheet",
                            "delay 1")  # fmt: skip
                done += " | " + person('set out to ""', "repeat with b in (radio buttons of tab "
                                       "group 1 of window 1)", 'set out to out & (name of b) & ";"',
                                       "end repeat", "return out")  # fmt: skip
            else:
                done = settings_of(act[1], act[2])
            saved = CONTAINER / f"{SUITE}_{case}_{k}.mac.xlsx"
            saved.unlink(missing_ok=True)
            person("if (count of sheets of window 1) > 0 then key code 53")
            save = tell(f'save workbook as active workbook filename "{saved}" '
                        "file format workbook normal file format")  # fmt: skip
            if saved.exists():
                shutil.copyfile(saved, BUILD / saved.name)
            steps.append({"act": " ".join(str(a) for a in act), "said": done, "save": save})
            print(case, k, done, save, flush=True)
        tell("close active workbook saving no")
    (BUILD / f"{SUITE}_mac.json").write_text(json.dumps(log, indent=1) + "\n")


def mac_record(build: Path) -> Path:
    log = json.loads((build / f"{SUITE}_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}, the Slicer Settings dialog "
        "through System Events, then save workbook as"
    ]
    for case in MAC:
        for k, step in enumerate(log["steps"][case][1:], start=1):
            head = f"{case}\t{k}\t{step['act']}"
            lines.append(f"{head}\tstep\t{step['said']}")
            copy = build / f"{SUITE}_{case}_{k}.mac.xlsx"
            if copy.exists():
                lines += [f"{head}\t{line}" for line in settings(copy.read_bytes())]
    target = ROOT / "tests" / "captures" / f"{SUITE}_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def _said(step: dict[str, Any]) -> str:
    """The step's status, Excel's error, the boxes it showed and what was selected after."""
    found = [str(step.get("status", "absent"))]
    error = step.get("error")
    if isinstance(error, dict):
        found.append(str(error.get("description") or error.get("type")))
    result = step.get("result")
    if isinstance(result, dict) and step.get("op") == "press_keys":
        found += [
            "box " + json.dumps({k: box.get(k) for k in ("title", "texts", "buttons")})
            for box in result.get("boxes") or []
            if box.get("title") not in ("Go To", "Go To Special", "Slicer Settings")
        ]
        found.append(f"selected {result.get('selection')}")
    return "\t".join(found)


def record(results: Path) -> Path:
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for case, acts in CASES.items():
        for k, act in enumerate(acts, start=1):
            at = f"{case}__{k}"
            head = f"{case}\t{k}\t{' '.join(str(a) for a in act)}"
            lines.append(f"{head}\tstep\t{_said(steps.get(at, {}))}")
            copy = results / "artifacts" / f"{at}.xlsx"
            if copy.exists():
                lines += [f"{head}\t{line}" for line in settings(copy.read_bytes())]
    # the second slicer's workbook, for the Mac
    from capture.enter_accept import scrubbed

    ELSEWHERE.parent.mkdir(exist_ok=True)
    scrubbed(results / "artifacts" / "protected_sort__1.xlsx", ELSEWHERE)
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record", "mac", "mac-record"])
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "job":
        print(job(Path(args.path), dt.datetime.now().strftime("%Y%m%d-%H%M%S")))
    elif args.action == "record":
        print(record(Path(args.path)))
    elif args.action == "mac":
        mac()
    else:
        print(mac_record(Path(args.path)))


if __name__ == "__main__":
    main()
