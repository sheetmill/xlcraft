"""Copying and moving ranges, and copying sheets, as Excel does them, by both of its routes.

    uv run python -m capture.copy_accept base PLATFORM     # the base, into tests/captures/
    uv run python -m capture.copy_accept mac ROUTE         # drive Excel for Mac:
                                                           # ROUTE "script" (the object model) or
                                                           # "keys" (Command+C, X, V); one saved
                                                           # copy per case into capture/build/
    uv run python -m capture.copy_accept mac-dialog        # Excel for Mac: Move or Copy with
                                                           # Create a copy, and the tab's menu
    uv run python -m capture.copy_accept record mac ROUTE BUILD_DIR  # ROUTE or "dialog"
    uv run python -m capture.copy_accept job DIR             # Windows job: every case by both
                                                           # routes, and the Move or Copy dialog
    uv run python -m capture.copy_accept job-dialog DIR      # Windows job: the dialog alone
    uv run python -m capture.copy_accept record windows ROUTE RESULTS_DIR   # ROUTE or "dialog"

The committed job, ``windows/copy.job.json``, names its input ``copy_base2.xlsx``: the base's name
when that job was written. To run it again, put ``windows/copy_base.xlsx`` (which ``base windows``
writes) in the job folder's ``files/`` under that name; the ``job`` action writes a new manifest,
which names ``copy_base.xlsx``. The job's own record of its input's SHA-256 was not kept.

The base (``base``, made by xlcraft for each platform): sheet ``Data`` with numbers in A1:A6,
formulas reading them by relative, absolute and mixed references (B1:B6, C1, D1), one reading
another sheet (E1), a wrapped text (F2), a merge (H1:I2), a row and a column sized by hand (row 3,
column C), a legacy array (K1:K3) and a merge to paste into (M5:N6), both merges filled; sheet
``Other`` with formulas reading ``Data`` (A2 a cell that moves, A3 a range); a sheet-level name on
``Data``. Each case (``CASES``) is made on its own copy of the base and saved, so an edit Excel
refuses with an alert, or makes without a change, shows. On Windows the object model's route is the
job format's ``copy_range``, ``cut_range`` and ``copy_sheet``, and the keys' route ``press_keys``
(Ctrl+C or X, Go To, Ctrl+V; Escape after, for an alert); the Move or Copy dialog is opened from the
ribbon's key tips (Alt, H, O, M) after Ctrl+PageDown from ``Data`` makes ``Other``, the second
sheet, active, with only Create a copy ticked. Nothing here drives Excel unless told to."""

from __future__ import annotations

import argparse
import datetime as dt
import json
from pathlib import Path
from typing import Any

# (op, source, destination): "copy" or "cut" a range to a cell or range (sheet-qualified), or
# "copy_sheet" a sheet "before:Name" or "after:Name".
Step = tuple[str, str, str]
CASES: dict[str, list[Step]] = {
    "copy_cell": [("copy", "Data!B1", "Data!B10")],
    "copy_block": [("copy", "Data!A1:D3", "Data!A20")],
    "copy_other_sheet": [("copy", "Data!B1:C2", "Other!D5")],
    "copy_tile": [("copy", "Data!B1", "Data!G1:G4")],
    "copy_off_grid_reference": [("copy", "Data!B1", "Data!A12")],
    "copy_rows": [("copy", "Data!3:3", "Data!12:12")],
    "copy_columns": [("copy", "Data!C:C", "Data!P:P")],
    "copy_merge": [("copy", "Data!H1:I2", "Data!H10")],
    "copy_into_merge": [("copy", "Data!A1:A2", "Data!N5")],
    "copy_into_array": [("copy", "Data!A1", "Data!K2")],
    "copy_shape": [("copy", "Data!A1:B2", "Data!G10:I12")],
    "copy_past_grid": [("copy", "Data!A1:A3", "Data!A1048575")],
    "cut_block": [("cut", "Data!A1:A3", "Data!Q1")],
    "cut_formula": [("cut", "Data!B2", "Data!R5")],
    "cut_overwrite": [("cut", "Data!A5", "Data!A6")],
    "cut_other_sheet": [("cut", "Data!C1", "Other!H1")],
    "cut_rows": [("cut", "Data!3:3", "Data!15:15")],  # row 3 holds part of the array K1:K3
    "cut_rows_clear": [("cut", "Data!4:4", "Data!15:15")],
    "cut_into_merge": [("cut", "Data!A1:A2", "Data!N5")],
    "cut_array_part": [("cut", "Data!K2", "Data!S1")],
    "copy_merge_first": [("copy", "Data!H1", "Data!H15")],  # a merge's first cell alone
    "copy_merge_covered": [("copy", "Data!I2", "Data!H15")],  # a cell the merge covers
    "cut_merge_half": [("cut", "Data!H1:H2", "Data!S10")],  # half of the merge H1:I2
    "copy_sheet_after": [("copy_sheet", "Data", "after:Other")],
    "copy_sheet_before": [("copy_sheet", "Other", "before:Data")],
}
LONG = "a wrapped text in F2"
BASE, BASE_MAC = "copy_base.xlsx", "copy_base_mac.xlsx"  # the bases, in tests/captures/


def base(platform: str, path: Path) -> None:
    import xlcraft

    with xlcraft.new(platform=platform) as book:  # type: ignore[arg-type]
        data = book["Sheet1"]
        book.rename_sheet("Sheet1", "Data")
        for row in range(1, 7):
            data.set(f"A{row}", row)
            data.set_formula(f"B{row}", f"=A{row}*2")
        data.set_formula("C1", "=$A$1+A$2")
        data.set_formula("D1", "=SUM(A1:A6)")
        other = book.create_sheet("Other", activate=False)
        other.set("A1", 5)
        data.set_formula("E1", "=Other!A1+1")
        data.set("F2", LONG)
        data.format("F2", alignment=xlcraft.Alignment(wrap_text=True))
        data.set("H1", "merged")
        data.format("H1", fill="#FFF2CC", font=xlcraft.Font(bold=True))  # real formats, which
        data.merge_cells("H1:I2")  # the merged cells each take a copy of
        data.set_row_height(3, 30)
        data.set_column_width("C", 20)
        data.set_array_formula("K1:K3", "=A1:A3*10")
        data.format("M5", fill="#DDEBF7")
        data.merge_cells("M5:N6")
        other.set_formula("A2", "=Data!B2")
        other.set_formula("A3", "=SUM(Data!A1:A3)")
        book.define_name("Here", "=Data!$A$1", scope="Data")
        book.set_active_sheet("Data")
        book.save(path)


def _cells(ref: str) -> str:
    """Whole rows or columns as the cells they hold (the job format takes cell ranges)."""
    sheet, bang, cells = ref.rpartition("!")
    a, _, b = cells.partition(":")
    if a.isdigit():
        cells = f"A{a}:XFD{b}"
    elif a.isalpha():
        cells = f"{a}1:{b}1048576"
    return f"{sheet}{bang}{cells}"


def _job_step(step: Step, route: str, name: str) -> dict[str, Any]:
    op, source, destination = step
    if op != "copy_sheet":
        source, destination = _cells(source), _cells(destination)
    if op == "copy_sheet":
        where, _, other = destination.partition(":")
        return {"op": "copy_sheet", "id": name, "sheet": source, where: other}
    if route == "script":
        return {"op": f"{op}_range", "id": name, "range": source, "destination": destination}
    sheet, _, cells = source.partition("!")
    keys: list[Any] = [
        {"chord": ["ctrl", "c" if op == "copy" else "x"]}, {"wait": 0.5},
        {"chord": ["ctrl", "g"]}, {"wait": 1}, destination, {"key": "enter"}, {"wait": 1},
        {"chord": ["ctrl", "v"]}, {"wait": 1}, {"key": "escape"}, {"wait": 0.5},
    ]  # fmt: skip
    return {"op": "press_keys", "id": name, "sheet": sheet, "select": cells, "keys": keys}


DIALOG_KEYS: list[Any] = [
    {"chord": ["ctrl", "page_down"]}, {"wait": 1},
    {"key": "alt"}, {"wait": 1}, "h", {"wait": 0.5}, "o", {"wait": 0.5}, "m", {"wait": 1.5},
    {"chord": ["alt", "c"]}, {"wait": 0.5}, {"key": "enter"}, {"wait": 1},
]  # fmt: skip


def job(stamp: str, *, dialog_only: bool = False) -> dict[str, Any]:
    close = {"op": "close", "save": False}
    books: list[dict[str, Any]] = []
    for route in () if dialog_only else ("script", "keys"):
        for name, steps in CASES.items():
            if route == "keys" and any(op == "copy_sheet" for op, _, _ in steps):
                continue
            books.append({"file": BASE, "steps": [
                {"op": "open"}, *(_job_step(s, route, name) for s in steps),
                {"op": "save_as", "name": f"copy_{route}_{name}.xlsx", "format": "xlsx"}, close,
            ]})  # fmt: skip
    books.append({"file": BASE, "steps": [
        {"op": "open"},
        {"op": "press_keys", "id": "dialog_copy", "sheet": "Data", "select": "A1",
         "keys": DIALOG_KEYS},
        {"op": "save_as", "name": "copy_dialog.xlsx", "format": "xlsx"}, close,
    ]})  # fmt: skip
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-copy{'-dialog' if dialog_only else ''}",
        "package": "xlcraft",
        "purpose": "xlcraft copy and move: ranges copied and cut, sheets copied, by both routes",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def _ws(ref: str) -> tuple[str, str]:
    sheet, _, cells = ref.partition("!")
    return f'worksheet "{sheet}" of active workbook', cells


def _script_lines(step: Step) -> list[str]:
    op, source, destination = step
    if op == "copy_sheet":
        where, _, other = destination.partition(":")
        return [f'copy worksheet (worksheet "{source}" of active workbook) '
                f'{where} (worksheet "{other}" of active workbook)']  # fmt: skip
    (s_ws, s_ref), (d_ws, d_ref) = _ws(source), _ws(destination)
    if op == "copy":
        return [f'copy range (range "{s_ref}" of {s_ws}) destination (range "{d_ref}" of {d_ws})']
    # Range.Cut then Worksheet.Paste with a destination: AppleScript's cut takes no destination
    return [f'cut range (range "{s_ref}" of {s_ws})',
            f'paste worksheet ({d_ws}) destination (range "{d_ref}" of {d_ws})']  # fmt: skip


def _key_lines(step: Step) -> list[str]:
    """The step as a person makes it: select, Command+C or X, select, Command+V."""
    op, source, destination = step
    (s_ws, s_ref), (d_ws, d_ref) = _ws(source), _ws(destination)
    letter = "c" if op == "copy" else "x"
    keys = 'tell application "System Events" to keystroke "{}" using command down'
    return [
        f"activate object {s_ws}", f'select range "{s_ref}" of {s_ws}', "delay 0.5",
        keys.format(letter), "delay 0.5",
        f"activate object {d_ws}", f'select range "{d_ref}" of {d_ws}', "delay 0.5",
        keys.format("v"), "delay 1",
        'tell application "System Events" to key code 53', "delay 0.5",  # Escape: an alert
    ]  # fmt: skip


def mac(route: str) -> None:
    import shutil

    from capture.excel import BUILD, CONTAINER, ROOT
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / BASE_MAC
    errors: dict[str, list[str]] = {}
    for name, steps in CASES.items():
        if route == "keys" and any(op == "copy_sheet" for op, _, _ in steps):
            continue  # the Move or Copy dialog: not scripted yet
        path = CONTAINER / f"copy_{route}_{name}_mac.xlsx"
        shutil.copy(source, path)
        osascript('tell application "Microsoft Excel"\nactivate\nset display alerts to false\n'
                  f'open workbook workbook file name "{path}" update links do not update links\n'
                  "delay 1\nend tell")  # fmt: skip
        for step in steps:
            lines = _script_lines(step) if route == "script" else _key_lines(step)
            r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
            if r.returncode != 0:
                errors.setdefault(name, []).append(r.stderr.strip()[:200])
        osascript('tell application "Microsoft Excel"\nsave active workbook\n'
                  "close active workbook saving no\n"
                  "set display alerts to true\nend tell")  # fmt: skip
        shutil.copy(path, BUILD / path.name)
    (BUILD / f"copy_{route}_errors_mac.json").write_text(json.dumps(errors, indent=1) + "\n")
    print(json.dumps(errors, indent=1))


def copy_state(path: Path) -> list[str]:
    """What these cases change, by what Excel shows: each formula as the formula bar shows it
    (however the file shares it), without the selection, which the keystroke route moves."""
    import xlio
    import xlrecalc

    from capture.structure_accept import _format, _ref
    from capture.structure_more import state

    out = [x for x in state(path, selection=False) if "!" not in x.split(" ")[0]]
    engine = xlrecalc.load(path)
    with xlio.open(path) as book:
        formats = book.styles.cell_formats
        for sheet in book.sheets:
            for c in sheet.cells():
                ref = _ref(c.row, c.column)
                quoted = "'" + sheet.name.replace("'", "''") + "'"
                formula = engine.formula(f"{quoted}!{ref}") if c.formula is not None else None
                shown = _format(formats[c.style]) if c.style < len(formats) else c.style
                out.append(f"{sheet.name}!{ref} {c.value!r} {formula} {shown}")
    return out


_DIALOG_PROBE = """tell application "Microsoft Excel"
  activate
  open workbook workbook file name "{path}" update links do not update links
  delay 1
  activate object worksheet "Other" of active workbook
end tell
set out to ""
tell application "System Events" to tell process "Microsoft Excel"
  set sheetMenu to menu 1 of menu item "Sheet" of menu "Edit" of menu bar item "Edit" of menu bar 1
  click (first menu item of sheetMenu whose name starts with "Move or Copy")
  delay 1
  set w to window 1
  repeat with k from 1 to count of UI elements of w
    set e to UI element k of w
    try
      set out to out & (role of e) & " | " & (name of e) & " | " & (value of e as text) & linefeed
    end try
  end repeat
  try
    click checkbox "Create a copy" of w
  end try
  delay 0.3
  click button "OK" of w
  delay 1
end tell
return out
---
set out to ""
tell application "Microsoft Excel"
  set AppleScript's text item delimiters to ", "
  set out to out & "sheets: " & ((name of every worksheet of active workbook) as text)
  save active workbook
end tell
set out to out & linefeed
tell application "System Events" to tell process "Microsoft Excel"
  try
    set found to (first UI element of (entire contents of window 1) whose name is "Data")
    perform action "AXShowMenu" of found
    delay 1
    repeat with i in menu items of menu 1 of found
      set out to out & "tab menu: " & (name of i) & linefeed
    end repeat
    key code 53
  on error m
    set out to out & "tab menu error: " & m & linefeed
  end try
end tell
tell application "Microsoft Excel" to close active workbook saving no
return out
"""


def mac_dialog() -> None:
    """Move or Copy with only Create a copy ticked, and the sheet tab's menu."""
    import shutil

    from capture.excel import BUILD, CONTAINER, ROOT
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "copy_dialog_mac.xlsx"
    shutil.copy(ROOT / "tests" / "captures" / BASE_MAC, path)
    out = []
    for part in _DIALOG_PROBE.replace("{path}", str(path)).split("---\n"):
        r = osascript(part)
        out.append(r.stdout + "\n# " + r.stderr)
        if r.returncode:  # a dialog left open: close it, so the next part can run
            osascript('tell application "System Events" to key code 53')
    (BUILD / "copy_dialog_mac.txt").write_text("\n".join(out), encoding="utf-8")
    shutil.copy(path, BUILD / path.name)
    print("\n".join(out)[:3000])


def record(platform: str, route: str, build: Path) -> Path:
    """Each case's outcome and what it changed, as ``tests/captures/[windows/]copy_<route>...``."""
    from capture.excel import ROOT
    from capture.structure_more import changes

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        base_path = folder / "windows" / BASE
        result = json.loads((build / "result.json").read_text(encoding="utf-8"))
        ops = ("press_keys",) if route == "keys" else ("copy_range", "cut_range", "copy_sheet")
        steps = [
            s for w in result["workbooks"] for s in w["steps"]
            if s.get("id") and s["op"] in ops and s["id"] != "dialog_copy"
        ]  # fmt: skip
        errors = {s["id"]: s["status"] for s in steps if s["status"] != "ok"}
        if route == "keys":  # an alert the keys met, as the step's windows show it
            for s in steps:
                titles = [w.get("title") for w in (s.get("result") or {}).get("windows", [])]
                if s["op"] == "press_keys" and any(t and t != "Go To" for t in titles):
                    errors.setdefault(s["id"], "alert " + ", ".join(map(str, titles)))
        files = build / "artifacts"
        name_of = "copy_{route}_{name}.xlsx"
        build_no = result["environment"]["excel"]["build"]
        header = (f"# capture/copy_accept.py job {result['job_id']} (manifest_sha256 "
                  f"{result['manifest_sha256']}); Excel {build_no}, {route}")  # fmt: skip
        target = folder / "windows" / f"copy_{route}.tsv"
    else:
        base_path = folder / BASE_MAC
        errors = json.loads((build / f"copy_{route}_errors_mac.json").read_text())
        files, name_of = build, "copy_{route}_{name}_mac.xlsx"
        header = f"# capture/copy_accept.py mac {route}; Excel for Mac 16.115"
        target = folder / f"copy_{route}_{platform}.tsv"
    before = copy_state(base_path)
    lines = [header]
    for name in CASES:
        path = files / name_of.format(route=route, name=name)
        if not path.exists():
            continue
        after = copy_state(path)
        outcome = "error" if name in errors else "made"
        lines.append(f"{name}\t{outcome}\t{'unchanged' if after == before else 'changed'}")
        lines += [f"{name}\t\t\t{line}" for line in changes(before, after)]
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def record_dialog_mac(build: Path) -> Path:
    """``copy_dialog_mac.txt`` from ``mac-dialog``'s output: the dialog's controls and the sheets
    after it, without the blank lines and script errors between the probe's parts."""
    from capture.excel import ROOT

    probe = (build / "copy_dialog_mac.txt").read_text(encoding="utf-8").splitlines()
    lines = [
        f"# capture/copy_accept.py mac-dialog; Excel for Mac 16.115, base {BASE_MAC}, the active "
        "sheet Other",
        *(line for line in probe if line.startswith(("AX", "sheets:", "tab menu: "))),
    ]
    target = ROOT / "tests" / "captures" / "copy_dialog_mac.txt"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def record_dialog(results: Path) -> Path:
    """Where Excel for Windows' Move or Copy puts the copy: the sheets in order after it."""
    import xlio

    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    step = next(s for w in result["workbooks"] for s in w["steps"] if s.get("id") == "dialog_copy")
    with xlio.open(results / "artifacts" / "copy_dialog.xlsx") as book:
        names = [sheet.name for sheet in book.sheets]
    titles = [w.get("title") for w in (step.get("result") or {}).get("windows", [])]
    build_no = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/copy_accept.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build_no}; base {BASE}, the active sheet "
        "Other (Ctrl+PageDown from Data); Alt, H, O, M, then Alt+C (Create a copy), Enter",
        f"status: {step['status']}",
        f"windows: {', '.join(map(str, titles))}",
        f"active after: {(step.get('result') or {}).get('active_sheet')}",
        f"sheets: {', '.join(names)}",
    ]
    target = ROOT / "tests" / "captures" / "windows" / "copy_dialog.txt"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "action", choices=["base", "job", "job-dialog", "mac", "mac-dialog", "record"]
    )
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    if args.action == "base":
        platform = args.paths[0]
        folder = ROOT / "tests" / "captures" / ("windows" if platform == "windows" else "")
        name = BASE if platform == "windows" else BASE_MAC
        base(platform, folder / name)
        print(folder / name)
    elif args.action in ("job", "job-dialog"):
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        base_path = ROOT / "tests" / "captures" / "windows" / BASE
        made = job(stamp, dialog_only=args.action == "job-dialog")
        print(write_job(Path(args.paths[0]), made, [base_path]))
    elif args.action == "mac-dialog":
        mac_dialog()
    elif args.action == "mac":
        if args.paths[0] not in ("script", "keys"):
            parser.error("ROUTE is script or keys")
        mac(args.paths[0])
    elif args.paths[1] != "dialog":
        platform, route, results = args.paths[0], args.paths[1], Path(args.paths[2])
        print(record(platform, route, results))
    if args.action == "record" and args.paths[1] == "dialog":
        dialog = record_dialog if args.paths[0] == "windows" else record_dialog_mac
        print(dialog(Path(args.paths[2])))


if __name__ == "__main__":
    main()
