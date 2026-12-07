"""Excel for Mac's New Formatting Rule and Data Validation dialogs: their controls, then defaults.

    uv run python -m capture.cf_dv_mac probe     # capture/build/cf_dv_mac_probe.txt
    uv run python -m capture.cf_dv_mac mac       # capture/build/cf_*.xlsx, dv_*.xlsx and a log
    uv run python -m capture.cf_dv_mac record BUILD...  # tests/captures/cf_dv_dialogs_mac.tsv,
                                                 # from the builds of ``mac`` and ``mac-nested`` (a
                                                 # case saved in a later folder wins)
    uv run python -m capture.cf_dv_mac overlap-record BUILD  # tests/captures/dv_overlap_mac.tsv
    uv run python -m capture.cf_dv_mac overlap   # capture/build/ov_*.xlsx
    uv run python -m capture.cf_dv_mac mac-nested  # the cases whose fields are nested, below
    uv run python -m capture.cf_dv_mac links     # capture/build/links_mac.xlsx

Non-interactive; Excel is driven only by the action given. ``probe`` makes a new workbook, selects
A1:A6, opens Format > Conditional Formatting... and the Manage Rules dialog's +, and lists every
control of the New Formatting Rule dialog (role, name, description, value) and of the menus of
its pop-up buttons, then cancels; then lists the Data menu's items, opens its validation dialog
and lists that the same way, and cancels. Nothing is saved: it finds the controls the defaults'
capture (the Mac twin of ``capture/cf_dv_dialogs.py``) is to press.
"""

from __future__ import annotations

import argparse
import subprocess
from pathlib import Path

_DUMP = """
on fields(e)
    set found to {}
    tell application "System Events"
        repeat with k in (UI elements of e)
            if (role of k) is "AXTextField" then
                set end of found to k
            else
                set found to found & my fields(k)
            end if
        end repeat
    end tell
    return found
end fields

on pickPrefix(b, prefix)
    tell application "System Events"
        click b
        delay 1
        repeat with m in (menu items of menu 1 of b)
            try
                if (name of m) starts with prefix then
                    click m
                    return
                end if
            end try
        end repeat
        key code 53
    end tell
    error "no item starting " & prefix
end pickPrefix

on dump(w)
    return my walk(w, "", 0)
end dump

on walk(e, indent, depth)
    set out to ""
    tell application "System Events"
        set kids to {}
        try
            set kids to UI elements of e
        end try
        repeat with k in kids
            set line_ to indent
            try
                set line_ to line_ & (role of k as text)
            end try
            try
                set line_ to line_ & " | " & (name of k as text)
            end try
            try
                set line_ to line_ & " | " & (description of k as text)
            end try
            try
                set line_ to line_ & " | " & (value of k as text)
            end try
            set out to out & line_ & linefeed
            if depth < 3 then set out to out & my walk(k, indent & "  ", depth + 1)
        end repeat
    end tell
    return out
end walk

on popups(w)
    set out to ""
    tell application "System Events"
        set n to count of (pop up buttons of w)
        repeat with k from 1 to n
            try
                click pop up button k of w
                delay 1
                set names to name of menu items of menu 1 of pop up button k of w
                set out to out & "popup " & k & ": " & (names as text) & linefeed
                key code 53
                delay 0.5
            end try
        end repeat
    end tell
    return out
end popups

on run
  with timeout of 900 seconds
    set AppleScript's text item delimiters to " ; "
    set out to ""
    tell application "Microsoft Excel"
        activate
        make new workbook
        select range "A1:A6" of active sheet
    end tell
    delay 1
    tell application "System Events" to tell process "Microsoft Excel"
        set frontmost to true
        click menu item "Conditional Formatting..." of menu "Format" of menu bar 1
        delay 2
        click button "+" of window "Manage Rules"
        delay 2
        set w to front window
        set out to out & "== " & (name of w) & linefeed & my dump(w) & my popups(w)
        click pop up button "Style:" of w
        delay 1
        click menu item "Classic" of menu 1 of pop up button "Style:" of w
        delay 1
        set out to out & "== Classic" & linefeed & my dump(w) & my popups(w)
        key code 53
        delay 1
        key code 53
        delay 1
        set names to name of menu items of menu "Data" of menu bar 1
        set out to out & "== Data menu: " & (names as text) & linefeed
    end tell
    return out
  end timeout
end run
"""

_VALIDATION = (
    _DUMP.split("on run", 1)[0]
    + """
on run argv
  with timeout of 900 seconds
    set AppleScript's text item delimiters to " ; "
    tell application "System Events" to tell process "Microsoft Excel"
        set frontmost to true
        click menu item (item 1 of argv) of menu "Data" of menu bar 1
        delay 2
        set w to front window
        set out to "== " & (name of w) & linefeed & my walk(w, "", 0)
        set g to tab group 1 of w
        click pop up button "Allow:" of g
        delay 1
        set names to name of menu items of menu 1 of pop up button "Allow:" of g
        set out to out & "allow: " & (names as text) & linefeed
        click menu item "Whole number" of menu 1 of pop up button "Allow:" of g
        delay 1
        set out to out & "== Whole number" & linefeed & my walk(w, "", 0)
        key code 53
    end tell
    tell application "Microsoft Excel" to close active workbook saving no
    return out
  end timeout
end run
"""
)


def probe() -> None:
    from capture.excel import BUILD

    BUILD.mkdir(parents=True, exist_ok=True)
    first = subprocess.run(["osascript", "-e", _DUMP], capture_output=True, text=True,
                           timeout=1000, check=False)  # fmt: skip
    text = first.stdout + first.stderr
    menus = [
        line.split(":", 1)[1] for line in text.splitlines() if line.startswith("== Data menu:")
    ]
    item = next((p.strip() for m in menus for p in m.split(" ; ") if "alidation" in p), None)
    if item is not None:
        second = subprocess.run(["osascript", "-e", _VALIDATION, item], capture_output=True,
                                text=True, timeout=1000, check=False)  # fmt: skip
        text += second.stdout + second.stderr
    (BUILD / "cf_dv_mac_probe.txt").write_text(text, encoding="utf-8")
    print(text[-1500:])


# Each case: the pop-up choices (a pop-up by its number in the dialog, counting from 1, or by
# its name, then the item) and texts typed into its text fields (by number), then OK.
Step = tuple[str, object, str]
_CF: dict[str, list[Step]] = {
    "color_scale_2": [],
    "color_scale_3": [("popup", "Style:", "3-Color Scale")],
    "data_bar": [("popup", "Style:", "Data Bar")],
    "icon_set": [("popup", "Style:", "Icon Sets")],
    "top10": [("popup", "Style:", "Classic")],
    "above_average": [("popup", "Style:", "Classic"),
                      ("popup", 1, "Format only values that are above or below average")],
    "duplicate": [("popup", "Style:", "Classic"),
                  ("popup", 1, "Format only unique or duplicate values")],
    "formula": [("popup", "Style:", "Classic"),
                ("popup", 1, "Use a formula to determine which cells to format"),
                ("field", 1, "=A1>3")],
    "cell_between": [("popup", "Style:", "Classic"), ("popup", 1, "Format only cells that contain"),
                     ("field", 1, "2"), ("field", 2, "4")],
}  # fmt: skip
_DV: dict[str, list[Step]] = {
    "whole": [("allow", "", "Whole number"), ("field", 1, "1"), ("field", 2, "5")],
    "decimal": [("allow", "", "Decimal"), ("field", 1, "1.5"), ("field", 2, "5.5")],
    "list": [("allow", "", "List"), ("field", 1, "a,b,c")],
    "date": [("allow", "", "Date"), ("field", 1, "1/1/2026"), ("field", 2, "12/31/2026")],
    "time": [("allow", "", "Time"), ("field", 1, "9:00"), ("field", 2, "17:00")],
    "text_length": [("allow", "", "Text length"), ("field", 1, "1"), ("field", 2, "10")],
    "custom": [("allow", "", "Custom"), ("field", 1, "=A1>0")],
}


# Validation over validated cells (the Mac twin of cf_dv_dialogs' OVERLAP), on the Windows job's
# base: whole numbers on A1:A6, a list on C1:C6. A question Excel asks first is answered by the
# button named.
_DECIMAL: list[Step] = [("allow", "", "Decimal"), ("field", 1, "1.5"), ("field", 2, "5.5")]
_OVERLAP: dict[str, tuple[str, list[Step]]] = {
    "same_range": ("A1:A6", _DECIMAL),
    "inside": ("A2:A3", _DECIMAL),
    # the Mac asks nothing where Windows asks: its dialog opens on the selection at once
    "partly": ("A5:A8", _DECIMAL),
    "partly_ok": ("A5:A8", []),
    "two_rules": ("A6:C6", _DECIMAL),
    "two_rules_ok": ("A6:C6", []),
}


# Cases whose dialog fields are reached through their nesting (a whole-number validation), and the
# Classic rules of cells that contain, their second box's item chosen by how it starts.
_CONTAIN: list[Step] = [
    ("popup", "Style:", "Classic"),
    ("popup", 1, "Format only cells that contain"),
]
# its type box is the dialog's fourth pop-up (opening on Specific Text, containing), its operator
# the fifth (capture/cf_dv_mac.py probe2)
_NESTED_CF: dict[str, list[Step]] = {
    "cell_between": [*_CONTAIN, ("popup", 4, "Cell Value"), ("field", 1, "2"), ("field", 2, "4")],
    "text": [*_CONTAIN, ("field", 1, "abc")],
    "dates": [*_CONTAIN, ("popup", 4, "Dates Occurring")],
    "blanks": [*_CONTAIN, ("popup", 4, "Blanks")],
    "no_blanks": [*_CONTAIN, ("popup", 4, "No Blanks")],
    "errors": [*_CONTAIN, ("popup", 4, "Errors")],
    "no_errors": [*_CONTAIN, ("popup", 4, "No Errors")],
}
_NESTED_DV: dict[str, list[Step]] = {
    "whole": [("allow", "", "Whole number"), ("field", 1, "1"), ("field", 2, "5")],
}


def _quoted(text: str) -> str:
    return '"' + text.replace("\\", "\\\\").replace('"', '\\"') + '"'


def _step_lines(step: Step, holder: str) -> list[str]:
    kind, which, item = step
    if kind == "prefix":
        return [f"my pickPrefix(pop up button {which} of w, {_quoted(item)})", "delay 1"]
    if kind in ("popup", "allow"):
        button = (f'pop up button "Allow:" of {holder}' if kind == "allow"
                  else f"pop up button {_quoted(which)} of w" if isinstance(which, str)
                  else f"pop up button {which} of w")  # fmt: skip
        return [f"click {button}", "delay 1",
                f"click menu item {_quoted(item)} of menu 1 of {button}", "delay 1"]  # fmt: skip
    return [f"set f to item {which} of my fields({holder})", f"set value of f to {_quoted(item)}",
            "set focused of f to true", "delay 0.5"]  # fmt: skip


def _case_script(
    kind: str, steps: list[Step], path: Path, saved: Path, cells: str = "A1:A6"
) -> str:
    if kind == "cf":
        opening = ['click menu item "Conditional Formatting..." of menu "Format" of menu bar 1',
                   "delay 2", 'click button "+" of window "Manage Rules"', "delay 2",
                   "set w to front window", "set holder to w"]  # fmt: skip
        holder = "w"
        closing = ['set out to my walk(w, "", 0)', 'click button "OK" of w', "delay 2",
                   'click button "OK" of window "Manage Rules"', "delay 1"]  # fmt: skip
    else:
        answers = [line for k, _, item in steps if k == "answer" for line in (
            "set fw to front window", "try", f"  click button {_quoted(item)} of fw",
            "on error", "  try", f"    click button {_quoted(item)} of sheet 1 of fw",
            "  on error", f'    error "no button {item}: " & (name of fw) & linefeed & '
            'my walk(fw, "", 0)', "  end try", "end try", "delay 2")]  # fmt: skip
        opening = ['click menu item "Validation..." of menu "Data" of menu bar 1', "delay 2",
                   *answers, "delay 2" if answers else "delay 0",
                   "set w to front window", "set g to tab group 1 of w"]  # fmt: skip
        steps = [step for step in steps if step[0] != "answer"]
        opening.append('set out to "opened: " & my walk(w, "", 0) & linefeed')
        holder = "g"
        closing = ['set out to out & "before OK: " & my walk(w, "", 0)', 'click button "OK" of w',
                   "delay 2"]  # fmt: skip
    body = [line for step in steps for line in _step_lines(step, holder)]
    lines = [
        _DUMP.split("on run", 1)[0],
        "on run",
        "  with timeout of 600 seconds",
        '    set out to ""',
        '    tell application "Microsoft Excel"',
        "      activate",
        "      set display alerts to false",
        f"      open workbook workbook file name {_quoted(str(path))}",
        f"      select range {_quoted(cells)} of active sheet",
        "    end tell",
        "    delay 1",
        '    tell application "System Events" to tell process "Microsoft Excel"',
        "      set frontmost to true",
        *(f"      {line}" for line in [*opening, *body, *closing]),
        "    end tell",
        '    tell application "Microsoft Excel"',
        f"      save workbook as active workbook filename {_quoted(str(saved))}"
        " file format workbook normal file format",
        "      close active workbook saving no",
        "    end tell",
        "    return out",
        "  end timeout",
        "end run",
    ]
    return "\n".join(lines)


def mac(nested: bool = False) -> None:
    import json
    import shutil

    from capture.excel import BUILD, CONTAINER, ROOT

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    base = ROOT / "tests" / "captures" / "new_workbook_mac.xlsx"
    log: dict[str, str] = {}
    cases = [("cf", f"cf_{n}", s) for n, s in (_NESTED_CF if nested else _CF).items()]
    cases += [("dv", f"dv_{n}", s) for n, s in (_NESTED_DV if nested else _DV).items()]
    for kind, name, steps in cases:
        path = CONTAINER / f"{name}_base.xlsx"
        saved = CONTAINER / f"{name}.xlsx"
        shutil.copy(base, path)
        saved.unlink(missing_ok=True)
        # the numbers 1 to 6 in A1:A6 first, by the object model
        fill = ('tell application "Microsoft Excel"\nopen workbook workbook file name '
                f'{_quoted(str(path))}\nrepeat with k from 1 to 6\nset value of cell k of '
                'column 1 of active sheet to k\nend repeat\nsave active workbook\n'
                "close active workbook saving no\nend tell")  # fmt: skip
        subprocess.run(["osascript", "-e", fill], capture_output=True, text=True, timeout=120,
                       check=False)  # fmt: skip
        run = subprocess.run(["osascript", "-e", _case_script(kind, steps, path, saved)],
                             capture_output=True, text=True, timeout=700, check=False)  # fmt: skip
        log[name] = f"{run.returncode} {run.stderr.strip()[:300]}\n{run.stdout[-3000:]}"
        if run.returncode != 0:  # every dialog closed: a left one fails the next case's save
            for _ in range(3):
                escape = 'tell application "System Events" to key code 53'
                subprocess.run(["osascript", "-e", escape], capture_output=True, timeout=30,
                               check=False)  # fmt: skip
            subprocess.run(["osascript", "-e", 'tell application "Microsoft Excel" to close '
                            "every workbook saving no"], capture_output=True, timeout=60,
                           check=False)  # fmt: skip
        if saved.exists():
            shutil.copy(saved, BUILD / saved.name)
    name = "cf_dv_mac_nested_log.json" if nested else "cf_dv_mac_log.json"
    (BUILD / name).write_text(json.dumps(log, indent=1) + "\n", encoding="utf-8")
    print({k: v.split(" ", 1)[0] for k, v in log.items()})


def overlap() -> None:
    import json
    import shutil

    from capture.excel import BUILD, CONTAINER, ROOT

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    base = ROOT / "tests" / "captures" / "windows" / "dv_overlap_base.xlsx"
    log: dict[str, str] = {}
    for name, (cells, steps) in _OVERLAP.items():
        path = CONTAINER / f"ov_{name}_base.xlsx"
        saved = CONTAINER / f"ov_{name}.xlsx"
        shutil.copy(base, path)
        saved.unlink(missing_ok=True)
        run = subprocess.run(["osascript", "-e", _case_script("dv", steps, path, saved, cells)],
                             capture_output=True, text=True, timeout=700, check=False)  # fmt: skip
        log[name] = f"{run.returncode} {run.stderr.strip()[:300]}\n{run.stdout[-3000:]}"
        if run.returncode != 0:  # every dialog closed: a left one fails the next case's save
            for _ in range(3):
                escape = 'tell application "System Events" to key code 53'
                subprocess.run(["osascript", "-e", escape], capture_output=True, timeout=30,
                               check=False)  # fmt: skip
            subprocess.run(["osascript", "-e", 'tell application "Microsoft Excel" to close '
                            "every workbook saving no"], capture_output=True, timeout=60,
                           check=False)  # fmt: skip
        if saved.exists():
            shutil.copy(saved, BUILD / saved.name)
    (BUILD / "dv_overlap_mac_log.json").write_text(json.dumps(log, indent=1) + "\n", "utf-8")
    print({k: v.split(" ", 1)[0] for k, v in log.items()})


def overlap_record(build: Path) -> Path:
    """Each overlap case's validation as Excel for Mac saved it, and what its dialog opened on."""
    import json
    import re
    import zipfile

    from capture.excel import ROOT

    log = json.loads((build / "dv_overlap_mac_log.json").read_text(encoding="utf-8"))
    lines = ["# capture/cf_dv_mac.py overlap; Excel for Mac 16.115, on"
             " tests/captures/windows/dv_overlap_base.xlsx"]  # fmt: skip
    for name in _OVERLAP:
        opened = re.search(r"opened: .*?Allow: \| pop up button \| ([^\n]*)", log[name], re.S)
        lines.append(f"{name}\topened\t{opened.group(1) if opened else '-'}")
        path = build / f"ov_{name}.xlsx"
        if not path.exists():
            lines.append(f"{name}\tsaved\tmissing")
            continue
        with zipfile.ZipFile(path) as z:
            sheet = z.read("xl/worksheets/sheet1.xml").decode()
        found = re.search(r"<dataValidations\b.*?</dataValidations>", sheet, re.S)
        text = re.sub(r' xr:uid="[^"]*"', "", found.group(0)) if found else "-"
        text = re.sub(r"\s+", " ", text)
        lines.append(f"{name}\tsaved\t{text}")
    target = ROOT / "tests" / "captures" / "dv_overlap_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


_PROBE2 = """
on run
  with timeout of 900 seconds
    set AppleScript's text item delimiters to " ; "
    set out to ""
    tell application "Microsoft Excel"
        activate
        make new workbook
        select range "A1:A6" of active sheet
    end tell
    delay 1
    tell application "System Events" to tell process "Microsoft Excel"
        set frontmost to true
        click menu item "Conditional Formatting..." of menu "Format" of menu bar 1
        delay 2
        click button "+" of window "Manage Rules"
        delay 2
        set w to front window
        click pop up button "Style:" of w
        delay 1
        click menu item "Classic" of menu 1 of pop up button "Style:" of w
        delay 1
        click pop up button 1 of w
        delay 1
        click menu item "Format only cells that contain" of menu 1 of pop up button 1 of w
        delay 1
        set out to out & "== contain" & linefeed & my dump(w) & my popups(w)
        set out to out & "fields: " & (count of my fields(w)) & linefeed
        key code 53
        delay 1
        key code 53
        delay 1
        click menu item "Validation..." of menu "Data" of menu bar 1
        delay 2
        set w to front window
        set g to tab group 1 of w
        click pop up button "Allow:" of g
        delay 1
        click menu item "Whole number" of menu 1 of pop up button "Allow:" of g
        delay 1
        set fs to my fields(g)
        set out to out & "== whole fields: " & (count of fs) & linefeed
        repeat with f in fs
            set out to out & (description of f as text) & linefeed
        end repeat
        set value of item 1 of fs to "1"
        set value of item 2 of fs to "5"
        delay 0.5
        click button "OK" of w
        delay 2
        set out to out & "== after OK: " & (name of front window) & linefeed & my dump(front window)
        key code 53
    end tell
    tell application "Microsoft Excel" to close active workbook saving no
    return out
  end timeout
end run
"""


def probe2() -> None:
    from capture.excel import BUILD

    BUILD.mkdir(parents=True, exist_ok=True)
    script = _DUMP.split("on run", 1)[0] + _PROBE2
    run = subprocess.run(["osascript", "-e", script], capture_output=True, text=True,
                         timeout=1000, check=False)  # fmt: skip
    text = run.stdout + run.stderr
    (BUILD / "cf_dv_mac_probe2.txt").write_text(text, encoding="utf-8")
    print(text[-1500:])


def links() -> None:
    """``capture/link_accept.py``'s cases by Excel for Mac's object model, then saved."""
    import json

    from capture.excel import BUILD, CONTAINER, ROOT
    from capture.link_accept import CASES, VALUES

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "links_mac_base.xlsx"
    saved = CONTAINER / "links_mac.xlsx"
    import shutil

    shutil.copy(ROOT / "tests" / "captures" / "new_workbook_mac.xlsx", path)
    saved.unlink(missing_ok=True)
    lines = [
        'tell application "Microsoft Excel"',
        "set display alerts to false",
        f"open workbook workbook file name {_quoted(str(path))}",
        "set s1 to worksheet 1 of active workbook",
        'set name of s1 to "Sheet1"',
        "make new worksheet at after s1",
        'set name of active sheet to "Sheet2"',
        "activate object s1",
    ]
    for cell, value in VALUES.items():
        literal = value if value.isdigit() else _quoted(value)
        lines.append(f"set value of range {_quoted(cell)} of s1 to {literal}")
    log: dict[str, str] = {}
    for name, (cell, fields) in CASES.items():
        props = []
        if "address" in fields or "keys" in fields:
            props.append(f"address:{_quoted(fields.get('address') or fields['keys'])}")
        if "sub_address" in fields:
            props.append(f"sub address:{_quoted(fields['sub_address'])}")
        if "screen_tip" in fields:
            props.append(f"screen tip:{_quoted(fields['screen_tip'])}")
        if "text_to_display" in fields:
            props.append(f"text to display:{_quoted(fields['text_to_display'])}")
        lines += ["try", f"make new hyperlink of range {_quoted(cell)} of s1 with properties "
                  f"{{{', '.join(props)}}}", "on error m", f'set end of errs to "{name}: " & m',
                  "end try"]  # fmt: skip
        log[name] = ", ".join(props)
    lines += [
        f"save workbook as active workbook filename {_quoted(str(saved))}"
        " file format workbook normal file format",
        "close active workbook saving no",
        "end tell",
    ]
    script = "set errs to {}\n" + "\n".join(lines) + "\nreturn errs"
    run = subprocess.run(["osascript", "-e", script], capture_output=True, text=True,
                         timeout=600, check=False)  # fmt: skip
    log["result"] = f"{run.returncode} {run.stdout.strip()} {run.stderr.strip()[:400]}"
    if saved.exists():
        shutil.copy(saved, BUILD / saved.name)
    (BUILD / "links_mac_log.json").write_text(json.dumps(log, indent=1) + "\n", "utf-8")
    print(log["result"])


def record(*builds: Path) -> Path:
    """``capture/cf_dv_dialogs.py``'s records of each case Excel for Mac saved, from the last of
    ``builds`` that holds it."""
    from capture.cf_dv_dialogs import rules
    from capture.excel import ROOT

    lines = ["# capture/cf_dv_mac.py mac; Excel for Mac 16.115, the New Formatting Rule and Data"
             " Validation dialogs"]  # fmt: skip
    for name in [*(f"cf_{n}" for n in {**_CF, **_NESTED_CF}), *(f"dv_{n}" for n in _DV)]:
        found = [b / f"{name}.xlsx" for b in builds if (b / f"{name}.xlsx").exists()]
        path = found[-1] if found else builds[-1] / f"{name}.xlsx"
        lines += [f"{name}\t{line}" for line in rules(path)] if path.exists() else [
            f"{name}\tmissing"]  # fmt: skip
    target = ROOT / "tests" / "captures" / "cf_dv_dialogs_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "action",
        choices=[
            "probe",
            "probe2",
            "mac",
            "mac-nested",
            "links",
            "overlap",
            "record",
            "overlap-record",
        ],
    )
    parser.add_argument("build", nargs="*", help="record: the fetched capture/build folders")
    args = parser.parse_args()
    if args.action == "probe":
        probe()
    elif args.action == "mac":
        mac()
    elif args.action == "probe2":
        probe2()
    elif args.action == "mac-nested":
        mac(nested=True)
    elif args.action == "links":
        links()
    elif args.action == "overlap":
        overlap()
    elif args.action == "overlap-record":
        print(overlap_record(Path(args.build[0])))
    else:
        print(record(*map(Path, args.build)))


if __name__ == "__main__":
    main()
