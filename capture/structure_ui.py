"""Structural edits made as a person makes them in Excel for Mac: its menus and dialogs.

    uv run python -m capture.structure_ui mac        # drive Excel for Mac: every
                                                     # case through the menus, one saved copy
                                                     # each into capture/build/
    uv run python -m capture.structure_ui record BUILD_DIR
    uv run python -m capture.structure_ui job DIR    # Windows job: the same cases through the
                                                     # ribbon's key tips (press_keys)
    uv run python -m capture.structure_ui record-windows RESULTS_DIR
    uv run python -m capture.structure_ui probe      # Excel for Mac: the Insert Cells and Delete
                                                     # dialogs' elements, into capture/build/

The twin of ``structure_accept`` and ``structure_more`` (made through the object model), on
the same bases: whole rows and columns by Insert > Rows or Columns and Edit > Delete... with
them selected; cells by Insert > Cells... and Edit > Delete..., choosing the shift in Excel's
dialog; a sheet renamed by Format > Sheet > Rename and typing; a sheet deleted by Edit > Sheet >
Delete Sheet and its confirmation. Alerts are left on, as a person has them; an alert Excel
shows is answered with Return and the case recorded as it saved. On Windows each step goes to its
cells by Go To (Ctrl+G, the sheet and range), then takes the Home tab's commands by their key tips:
Insert (Alt, H, I) and Delete (Alt, H, D) with Sheet Rows, Sheet Columns or Cells... and the
dialog's shift (Alt+D, Alt+I, Alt+U or Alt+L, then Enter), Format > Rename Sheet (Alt, H, O, R,
the name, Enter) and Delete Sheet (Alt, H, D, S, then Enter to confirm); Escape, four times,
after each step dismisses an alert and the key tips it may leave showing. Nothing here drives
Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
from pathlib import Path
from typing import Any

from capture.structure_accept import REFUSALS, SEQUENCES, Step
from capture.structure_more import CASES

STRUCTURAL = ("rows", "columns", "cells", "rename", "delete_sheet")


def cases() -> dict[str, tuple[str, list[Step]]]:
    """Each case: its base (``accept`` or ``more``) and its steps."""
    out: dict[str, tuple[str, list[Step]]] = {
        name: ("accept", SEQUENCES[name]) for name in STRUCTURAL
    }
    out |= {f"refusal_{i}": ("accept", [step]) for i, step in enumerate(REFUSALS)}
    out |= {name: ("more", steps) for name, steps in CASES.items()}
    return out


_MENU = (
    'tell application "System Events" to tell process "Microsoft Excel"\n'
    'set mb to menu bar item "{menu}" of menu bar 1\n'
    'click (first menu item of menu "{menu}" of mb whose name starts with "{item}")\nend tell'
)
_SUBMENU = (
    'tell application "System Events" to tell process "Microsoft Excel" to click menu item '
    '"{item}" of menu 1 of menu item "{sub}" of menu "{menu}" of menu bar item "{menu}" of '
    "menu bar 1"
)
_KEY = 'tell application "System Events" to key code {}'
_TYPE = 'tell application "System Events" to keystroke "{}"'
# Excel's Insert and Delete dialogs (windows "Insert" and "Delete"): the shift's radio button,
# then OK.
_DIALOG = (
    'tell application "System Events" to tell process "Microsoft Excel"\n'
    'click radio button "{choice}" of radio group 1 of window "{window}"\n'
    'delay 0.3\nclick button "OK" of window "{window}"\nend tell'
)
_SHIFT = {"down": "Shift cells down", "right": "Shift cells right", "up": "Shift cells up",
          "left": "Shift cells left"}  # fmt: skip


def _ws(sheet: str) -> str:
    return f'worksheet "{sheet}" of active workbook'


def _lines(step: Step) -> list[list[str]]:
    """The step as separate scripts (each run alone, so one alert stops only its own)."""
    op, target, arg = step
    if op in ("insert", "delete"):
        sheet, ref = target.split("!")
        select = [f"tell application \"Microsoft Excel\"\nactivate object {_ws(sheet)}\n"
                  f'select range "{ref}" of {_ws(sheet)}\nend tell']  # fmt: skip
        whole = arg is None
        if op == "insert":
            first = ref.partition(":")[0]
            item = "Rows" if whole and first.isdigit() else "Columns" if whole else "Cells"
            menu = [_MENU.format(item=item, menu="Insert")]
            window = "Insert"
        else:
            menu = [_MENU.format(item="Delete", menu="Edit")]
            window = "Delete"
        # whole rows or columns selected: Excel asks nothing
        dialog = [] if whole else [_DIALOG.format(choice=_SHIFT[arg], window=window)]
        return [*([s] for s in select), menu, *([d] for d in dialog)]
    if op == "rename":
        return [
            [f'tell application "Microsoft Excel" to activate object {_ws(target)}'],
            [_SUBMENU.format(item="Rename", sub="Sheet", menu="Format")],
            [_KEY.format(0) + " using command down",
             _TYPE.format((arg or "").replace("\\", "\\\\").replace('"', '\\"')),
             _KEY.format(36)],  # Command+A, the name, Return
            [_KEY.format(53)],  # Escape: out of the tab's edit box if Excel refused the name
        ]  # fmt: skip
    if op == "delete_sheet":
        return [
            [f'tell application "Microsoft Excel" to activate object {_ws(target)}'],
            [_SUBMENU.format(item="Delete Sheet", sub="Sheet", menu="Edit")],
            [_KEY.format(36)],  # Return: the confirmation's Delete
        ]
    if op == "hide":
        return [[f'tell application "Microsoft Excel" to set visible of {_ws(target)} '
                 "to sheet hidden"]]  # fmt: skip
    if op == "view":
        return [[f'tell application "Microsoft Excel" to activate object {_ws(target)}']]
    raise ValueError(op)


_PROBE = """tell application "Microsoft Excel"
  activate
  make new workbook
  delay 1
  select range "A2:A3" of active sheet
end tell
set out to ""
tell application "System Events" to tell process "Microsoft Excel"
  repeat with m in (menu items of menu "{menu}" of menu bar item "{menu}" of menu bar 1)
    try
      set out to out & "item: " & (name of m) & linefeed
    end try
  end repeat
  set mb to menu bar item "{menu}" of menu bar 1
  click (first menu item of menu "{menu}" of mb whose name starts with "{start}")
  delay 1
  repeat with w in windows
    set out to out & "window: " & (name of w) & " / " & (subrole of w) & linefeed
    set els to UI elements of w
    repeat with k from 1 to count of els
      set e to item k of els
      set out to out & "  " & my describe(e) & linefeed
      try
        set subs to UI elements of e
        repeat with j from 1 to count of subs
          set out to out & "    " & my describe(item j of subs) & linefeed
        end repeat
      end try
    end repeat
  end repeat
  key code 53
end tell
tell application "Microsoft Excel" to close active workbook saving no
return out

on describe(e)
  set r to ""
  set n to ""
  set d to ""
  tell application "System Events"
    try
      set r to role of e
    end try
    try
      set n to name of e
    end try
    try
      set d to description of e
    end try
  end tell
  return r & " | " & n & " | " & d
end describe
"""


def probe() -> None:
    from capture.excel import BUILD
    from capture.keys_probe import osascript

    BUILD.mkdir(parents=True, exist_ok=True)
    out = []
    for menu, start in (("Insert", "Cells"), ("Edit", "Delete")):
        r = osascript(_PROBE.replace("{menu}", menu).replace("{start}", start))
        out.append(f"== {menu} {start}: {r.returncode} {r.stderr.strip()[:200]}\n{r.stdout}")
    (BUILD / "structure_ui_probe_mac.txt").write_text("\n".join(out), encoding="utf-8")
    print("\n".join(out)[:3000])


def mac() -> None:
    import shutil

    from capture.excel import BUILD, CONTAINER, ROOT
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    bases = {
        "accept": ROOT / "tests" / "captures" / "structure_base_mac.xlsx",
        "more": ROOT / "tests" / "captures" / "structure_more_base_mac.xlsx",
    }
    log: dict[str, list[str]] = {}
    for name, (base, steps) in cases().items():
        path = CONTAINER / f"ui_{name}_mac.xlsx"
        shutil.copy(bases[base], path)
        osascript('tell application "Microsoft Excel"\nactivate\n'
                  f'open workbook workbook file name "{path}" update links do not update links\n'
                  "delay 1\nend tell")  # fmt: skip
        for step in steps:
            for script in _lines(step):
                r = osascript("\n".join(script))
                log.setdefault(name, []).append(f"{r.returncode} {r.stdout.strip()[:200]} "
                                                f"{r.stderr.strip()[:160]}")  # fmt: skip
                osascript("delay 0.7")
            # an alert left open after the step (not its own dialog, which the step answers):
            # dismissed with Return, as a person reads and dismisses it
            osascript('tell application "System Events" to tell process "Microsoft Excel" '
                      "to if (count of windows) > 1 then key code 36")  # fmt: skip
        osascript('tell application "Microsoft Excel"\nsave active workbook\n'
                  "close active workbook saving no\nend tell")  # fmt: skip
        if path.exists():
            shutil.copy(path, BUILD / path.name)
    (BUILD / "structure_ui_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:4000])


def record(build: Path) -> Path:
    from capture.excel import ROOT
    from capture.structure_more import changes, state

    folder = ROOT / "tests" / "captures"
    bases = {
        "accept": folder / "structure_base_mac.xlsx",
        "more": folder / "structure_more_base_mac.xlsx",
    }
    lines = ["# capture/structure_ui.py mac; Excel for Mac 16.115, through its menus and dialogs"]
    for name, (base, _) in cases().items():
        path = build / f"ui_{name}_mac.xlsx"
        if not path.exists():
            continue
        before, after = state(bases[base], selection=False), state(path, selection=False)
        lines.append(f"{name}\t{'unchanged' if after == before else 'changed'}")
        lines += [f"{name}\t\t{line}" for line in changes(before, after)]
    target = folder / "structure_ui_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


_TIPS = {"insert": "i", "delete": "d"}
_WHOLE = {"rows": "r", "columns": "c"}
_SHIFT_KEY = {"down": "d", "right": "i", "up": "u", "left": "l"}


def _go(ref: str) -> list[Any]:
    return [{"chord": ["ctrl", "g"]}, {"wait": 1}, ref, {"key": "enter"}, {"wait": 1}]


def _windows_step(step: Step) -> dict[str, Any]:
    """The step as a person makes it on Windows: Go To, then the Home tab's key tips."""
    op, target, arg = step
    tips: list[Any] = [{"key": "alt"}, {"wait": 1}, "h", {"wait": 0.5}]
    if op in ("insert", "delete"):
        first = target.split("!")[1].partition(":")[0]
        if arg is None:
            item = _WHOLE["rows" if first.isdigit() else "columns"]
            keys = [*_go(target), *tips, _TIPS[op], {"wait": 0.5}, item, {"wait": 1}]
        else:
            keys = [*_go(target), *tips, _TIPS[op], {"wait": 0.5}, _TIPS[op], {"wait": 1.5},
                    {"chord": ["alt", _SHIFT_KEY[arg]]}, {"wait": 0.5}, {"key": "enter"},
                    {"wait": 1}]  # fmt: skip
    elif op == "rename":
        keys = [*_go(f"{_quote(target)}!A1"), *tips, "o", {"wait": 0.5}, "r", {"wait": 1},
                arg, {"key": "enter"}, {"wait": 1}]  # fmt: skip
    elif op == "delete_sheet":
        keys = [*_go(f"{_quote(target)}!A1"), *tips, "d", {"wait": 0.5}, "s", {"wait": 1.5},
                {"key": "enter"}, {"wait": 1}]  # fmt: skip
    elif op == "view":
        keys = _go(f"{_quote(target)}!A1")
    else:
        raise ValueError(op)
    # an alert Excel shows, the sheet tab's name box if a name was refused, and the ribbon's key
    # tips an alert left showing (a step's keys after an alert reopen them)
    keys += [{"key": "escape"}, {"wait": 0.5}] * 4
    return {"op": "press_keys", "keys": keys}


def _quote(sheet: str) -> str:
    return sheet if sheet.isalnum() else "'" + sheet.replace("'", "''") + "'"


def job(stamp: str) -> dict[str, Any]:
    close = {"op": "close", "save": False}
    files = {"accept": "structure_base.xlsx", "more": "structure_more_base.xlsx"}
    books = []
    for name, (base, steps) in cases().items():
        made = []
        for i, step in enumerate(steps):
            if step[0] == "hide":  # setting up the case, not the edit
                made.append({"op": "sheet_visibility", "sheet": step[1], "visibility": "hidden"})
            else:
                made.append({**_windows_step(step), "id": f"{name}_{i}"})
        books.append({"file": files[base], "steps": [
            {"op": "open"}, *made,
            {"op": "save_as", "name": f"ui_{name}.xlsx", "format": "xlsx"}, close,
        ]})  # fmt: skip
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-structure-ui",
        "package": "xlcraft",
        "purpose": "xlcraft structural edits through the ribbon's commands, as a person makes them",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def record_windows(results: Path) -> Path:
    from capture.excel import ROOT
    from capture.structure_more import changes, state

    folder = ROOT / "tests" / "captures" / "windows"
    bases = {"accept": folder / "structure_base.xlsx", "more": folder / "structure_more_base.xlsx"}
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    lines = [f"# capture/structure_ui.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}, "
             "through the ribbon's key tips"]  # fmt: skip
    status = {s["id"]: s["status"] for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for name, (base, _) in cases().items():
        path = results / "artifacts" / f"ui_{name}.xlsx"
        if not path.exists():
            continue
        steps = sorted(v for k, v in status.items() if k.rsplit("_", 1)[0] == name)
        before, after = state(bases[base], selection=False), state(path, selection=False)
        lines.append(f"{name}\t{'unchanged' if after == before else 'changed'}\t{','.join(steps)}")
        lines += [f"{name}\t\t{line}" for line in changes(before, after)]
    target = folder / "structure_ui.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["mac", "record", "probe", "job", "record-windows"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    if args.action == "mac":
        mac()
    elif args.action == "probe":
        probe()
    elif args.action == "job":
        from capture.accept import write_job
        from capture.excel import ROOT

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        folder = ROOT / "tests" / "captures" / "windows"
        bases = [folder / "structure_base.xlsx", folder / "structure_more_base.xlsx"]
        print(write_job(Path(args.paths[0]), job(stamp), bases))
    elif args.action == "record-windows":
        print(record_windows(Path(args.paths[0])))
    else:
        print(record(Path(args.paths[0])))


if __name__ == "__main__":
    main()
