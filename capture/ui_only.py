"""What protection for the user interface only lets a script do: ``ui_only``.

    uv run python -m capture.ui_only job OUT_DIR       # the Windows job's folder
    uv run python -m capture.ui_only record RESULTS    # tests/captures/windows/ui_only.tsv
    uv run python -m capture.ui_only mac               # Excel for Mac (AppleScript): drives it
    uv run python -m capture.ui_only mac-record BUILD  # tests/captures/ui_only_mac.tsv

Excel is driven only by the job and the ``mac`` action. Excel's object model protects a sheet "for
the user interface only" (``Protect UserInterfaceOnly:=True``; AppleScript's ``protect worksheet
... user interface only true``): a person can't change its locked cells, a script can. A new
workbook with two sheets: ``Open`` protected that way without a password, ``Locked`` protected with
the password ``pw`` and then again for the user interface only without it, with a wrong one and
with it. After each protection the script tries edits a protected sheet refuses (a locked cell's
value and font, a row inserted, a column deleted), each read back after it (AppleScript reports no
error when a protected sheet refuses an edit); the workbook is saved, closed, opened again and the
value edit tried again. Recorded per step: whether Excel made it (and its error), the value read
back, and each sheet's ``<sheetProtection>`` as saved.

The Windows job makes the same through the job format's ``protect`` (``Worksheet.Protect``),
``try_edit`` (each edit tried through the object model, made or refused) and ``reopen``, in
three workbooks so a step Excel stops on leaves the others alone: the sheet protected for the
user interface only; the password-protected sheet with a wrong and the right password; and the
same sheet protected for the user interface only without its password.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import subprocess
import zipfile
from pathlib import Path
from typing import Any

WB = "active workbook"


def _ws(name: str) -> str:
    return f'worksheet "{name}" of {WB}'


def _edits(sheet: str, tag: str) -> list[tuple[str, str]]:
    """The edits tried on ``sheet``, each (step name, AppleScript statement)."""
    ws = _ws(sheet)
    return [
        (f"{tag}.value", f'set value of range "A1" of {ws} to "{tag}"'),
        (f"{tag}.value_read", f'get value of range "A1" of {ws}'),
        (f"{tag}.bold", f'set bold of font object of range "A1" of {ws} to true'),
        (f"{tag}.bold_read", f'get bold of font object of range "A1" of {ws}'),
        (f"{tag}.insert_row", f'insert into range (range "3:3" of {ws}) shift shift down'),
        (f"{tag}.insert_row_read", f'get value of range "A6" of {ws}'),  # "row 5" moved: made
        (f"{tag}.delete_column", f'delete range (range "D:D" of {ws}) shift shift to left'),
        (f"{tag}.delete_column_read", f'get value of range "D1" of {ws}'),  # "" when made
        (f"{tag}.protected", f"get protect contents of {ws}"),
    ]


def mac() -> None:
    """Run every step in Excel for Mac and save the workbook into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "ui_only_mac.xlsx"
    path.unlink(missing_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": []}

    def tell(name: str, *lines: str) -> None:
        script = 'tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell"
        try:
            r = osascript(script)
        except subprocess.TimeoutExpired:  # Excel asked something: name its windows, cancel
            seen = osascript('tell application "System Events" to get name of every window of '
                             'process "Microsoft Excel"').stdout.strip()  # fmt: skip
            osascript('tell application "System Events" to tell process "Microsoft Excel" to '
                      "key code 53")  # fmt: skip
            osascript("delay 1")
            log["steps"].append([name, -1, "", f"dialog: {seen}"])
            return
        log["steps"].append([name, r.returncode, r.stdout.strip()[:80], r.stderr.strip()[:200]])

    tell("setup", "activate", "set display alerts to false", "make new workbook", "delay 1")
    tell("setup", f'set name of worksheet 1 of {WB} to "Open"')
    tell("setup", f'make new worksheet at after {_ws("Open")} with properties {{name:"Locked"}}')
    for sheet in ("Open", "Locked"):
        tell("setup", f'set value of range "A1" of {_ws(sheet)} to "start"')
        tell("setup", f'set value of range "D1" of {_ws(sheet)} to "column D"')
        tell("setup", f'set value of range "A5" of {_ws(sheet)} to "row 5"')
    tell("open.protect", f"protect worksheet {_ws('Open')} user interface only true")
    for step in _edits("Open", "open"):
        tell(*step)
    tell("locked.protect_pw", f'protect worksheet {_ws("Locked")} password "pw"')
    tell("locked.plain_value", f'set value of range "A1" of {_ws("Locked")} to "plain"')
    tell("locked.plain_value_read", f'get value of range "A1" of {_ws("Locked")}')
    tell("locked.ui_no_pw", f"protect worksheet {_ws('Locked')} user interface only true")
    tell("locked.after_no_pw", f'set value of range "A1" of {_ws("Locked")} to "no_pw"')
    tell("locked.after_no_pw_read", f'get value of range "A1" of {_ws("Locked")}')
    tell("locked.ui_wrong_pw",
         f'protect worksheet {_ws("Locked")} password "xx" user interface only true')  # fmt: skip
    tell("locked.after_wrong_pw", f'set value of range "A1" of {_ws("Locked")} to "wrong_pw"')
    tell("locked.after_wrong_pw_read", f'get value of range "A1" of {_ws("Locked")}')
    tell(
        "locked.ui_pw", f'protect worksheet {_ws("Locked")} password "pw" user interface only true'
    )
    for step in _edits("Locked", "locked"):
        tell(*step)
    tell("save", f'save workbook as {WB} filename "{path}" file format workbook normal file format')
    tell("close", f"close {WB} saving no")
    tell("reopen", f'open workbook workbook file name "{path}"', "delay 1")
    for sheet in ("Open", "Locked"):
        tag = f"reopen_{sheet.lower()}"
        tell(f"{tag}.value", f'set value of range "A1" of {_ws(sheet)} to "{tag}"')
        tell(f"{tag}.value_read", f'get value of range "A1" of {_ws(sheet)}')
        tell(f"{tag}.protected", f"get protect contents of {_ws(sheet)}")
    tell("close", f"close {WB} saving no", "set display alerts to true")
    shutil.copy(path, BUILD / path.name)
    (BUILD / "ui_only_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    for name, code, out, err in log["steps"]:
        print(name, code, out, err[:100], sep="\t")


_TRIES = ("value", "bold", "number_format", "insert_row", "delete_column")


def _tries(sheet: str, tag: str) -> list[dict[str, Any]]:
    steps: list[dict[str, Any]] = []
    for what in _TRIES:
        step: dict[str, Any] = {"op": "try_edit", "id": f"{tag}__{what}",
                                "range": f"{sheet}!A1", "what": what}  # fmt: skip
        if what == "value":
            step["value"] = tag
        steps.append(step)
    return steps


def _book(sheet: str, name: str, body: list[dict[str, Any]]) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    steps.append({"op": "rename_sheet", "sheet": "Sheet1", "name": sheet})
    for ref, text in (("A1", "start"), ("D1", "column D"), ("A5", "row 5")):
        steps.append({"op": "set_text", "range": f"{sheet}!{ref}", "text": [[text]]})
    steps += body
    steps.append({"op": "save_as", "name": f"{name}.xlsx", "format": "xlsx"})
    steps.append({"op": "reopen", "name": f"{name}.xlsx"})
    steps.append({"op": "try_edit", "id": f"{name}_reopened__value", "range": f"{sheet}!A1",
                  "what": "value", "value": "reopened"})  # fmt: skip
    return {"steps": steps}


def job(stamp: str) -> dict[str, Any]:
    protect = {"op": "protect", "sheet": "Locked"}
    books = [
        _book("Open", "open", [
            {**protect, "sheet": "Open", "id": "open__protect", "user_interface_only": True},
            *_tries("Open", "open"),
        ]),
        _book("Locked", "locked", [
            {**protect, "id": "locked__protect_pw", "password": "pw"},
            {"op": "try_edit", "id": "locked__plain_value", "range": "Locked!A1",
             "what": "value", "value": "plain"},
            {**protect, "id": "locked__ui_wrong_pw", "password": "xx",
             "user_interface_only": True},
            {"op": "try_edit", "id": "locked__after_wrong_pw", "range": "Locked!A1",
             "what": "value", "value": "wrong_pw"},
            {**protect, "id": "locked__ui_pw", "password": "pw", "user_interface_only": True},
            *_tries("Locked", "locked"),
        ]),
        _book("Locked", "no_password", [
            {**protect, "id": "no_password__protect_pw", "password": "pw"},
            {**protect, "id": "no_password__ui", "user_interface_only": True},
            {"op": "try_edit", "id": "no_password__value", "range": "Locked!A1",
             "what": "value", "value": "no_pw"},
        ]),
    ]  # fmt: skip
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-ui-only",
        "package": "xlcraft",
        "purpose": "xlcraft protection for the user interface only: what scripts may edit, and "
        "after a reopen",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/ui_only.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    lines.append("step\tstatus\tresult\terror")
    for book in result["workbooks"]:
        for step in book["steps"]:
            if not step.get("id"):
                continue
            error = step.get("error") or {}
            text = error.get("description", "") if isinstance(error, dict) else str(error)
            outcome = json.dumps(step.get("result"), sort_keys=True) if step.get("result") else ""
            lines.append(f"{step['id']}\t{step.get('status')}\t{outcome}\t{text}")
    stopped = result.get("stopped") or {}
    if stopped:  # the step Excel held with a dialog: the runner stops the job there
        titles = ",".join(w.get("title", "") for w in stopped.get("detail", []))
        lines.append(f"stopped at {stopped.get('step')}\t{result.get('status')}\t\t{titles}")
    target = ROOT / "tests" / "captures" / "windows" / "ui_only.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def protections(path: Path) -> dict[str, str]:
    """Each sheet's ``<sheetProtection>`` as saved, its hash and salt shown as their lengths."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n).decode("utf-8", "replace") for n in z.namelist()
                 if n.endswith((".xml", ".rels"))}  # fmt: skip
    rels = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"',
                           parts["xl/_rels/workbook.xml.rels"]))  # fmt: skip
    out = {}
    for name, rid in re.findall(
        r'<sheet name="([^"]+)" sheetId="\d+"[^>]*?r:id="([^"]+)"', parts["xl/workbook.xml"]
    ):
        xml = parts["xl/" + rels[rid].removeprefix("/xl/")]
        m = re.search(r"<sheetProtection\b[^>]*/>", xml)
        text = m.group(0) if m else "-"
        out[name] = re.sub(r'(hashValue|saltValue)="([^"]*)"',
                           lambda g: f'{g[1]}="({len(g[2])} chars)"', text)  # fmt: skip
    return out


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "ui_only_mac.json").read_text(encoding="utf-8"))
    lines = [f"# capture/ui_only.py mac; Excel for Mac {log['excel']}, AppleScript's protect "
             "worksheet"]  # fmt: skip
    lines.append("step\tmade\tresult\terror")
    for name, code, out, err in log["steps"]:
        if name == "setup":
            continue
        error = re.sub(r"^.*?execution error: ", "", err)
        made = "yes" if code == 0 else ("asked" if code == -1 else "no")
        lines.append(f"{name}\t{made}\t{out}\t{error}")
    for sheet, element in protections(build / "ui_only_mac.xlsx").items():
        lines.append(f"saved.{sheet}\t-\t{element}\t")
    target = ROOT / "tests" / "captures" / "ui_only_mac.tsv"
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
