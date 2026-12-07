"""Tables made, given a total row and converted to a range, as Excel does them, on both platforms.

    uv run python -m capture.table_accept base PLATFORM    # the base, into tests/captures/
    uv run python -m capture.table_accept job DIR          # Windows job: every case
    uv run python -m capture.table_accept mac              # drive Excel for Mac
    uv run python -m capture.table_accept record PLATFORM RESULTS

The base (made by xlcraft for each platform), sheet ``Data``: A1:C5 a block with text headers
and numbers; E1:H4 headers that are empty (E1), a number (F1) and a name twice (G1, H1); J2:K5
numbers alone, a value below them in J8; M2:N5 numbers alone, a value right below in M6. Each
case runs on its own copy of the base, which is
saved. A table is made by the job format's ``add_table`` (``has_headers`` as the case says) on
Windows, and by Command+T with Create Table's "My table has headers" set as the case says on the
Mac. The total row: Ctrl+Shift+T with a cell of the table
selected on Windows (on the Mac that key is AutoSum), and the Mac's AppleScript ``total``. Convert
to Range: Windows' Table Design tab by its key tips (Alt, J, T, G) and its confirmation; the
Mac's AppleScript ``convert to range``.
Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

# (op, range, argument): "table" (argument "headers" or "none"), "totals_keys" (a cell),
# "totals_script", "convert_keys", "convert_script"
Step = tuple[str, str, str]
CASES: dict[str, list[Step]] = {
    "plain": [("table", "A1:C5", "headers")],
    "odd_headers": [("table", "E1:H4", "headers")],
    "no_header": [("table", "J2:K5", "none")],
    "no_header_full": [("table", "M2:N5", "none")],  # a value right below, in M6
    "totals_keys": [("table", "A1:C5", "headers"), ("totals_keys", "B3", "")],
    "totals_script": [("table", "A1:C5", "headers"), ("totals_script", "", "")],
    "convert_keys": [("table", "A1:C5", "headers"), ("convert_keys", "B3", "")],
    "convert_script": [("table", "A1:C5", "headers"), ("convert_script", "", "")],
}
# The Mac's Command+Shift+T is AutoSum, not the total row: the Mac's total row is by script
WINDOWS_ONLY = {"convert_keys", "totals_keys"}
MAC_ONLY = {"totals_script", "convert_script"}


def base(platform: str, path: Path) -> None:
    import xlcraft

    with xlcraft.new(platform=platform) as book:  # type: ignore[arg-type]
        data = book["Sheet1"]
        book.rename_sheet("Sheet1", "Data")
        data.set_values("A1", [["Item", "Qty", "Price"], ["a", 1, 2.5], ["b", 2, 3.5],
                               ["c", 3, 4.5], ["d", 4, 5.5]])  # fmt: skip
        data.set_values("F1", [[2024, "Name", "Name"]])
        data.set_values("E2", [[1, 2, 3, 4], [5, 6, 7, 8], [9, 10, 11, 12]])
        data.set_values("J2", [[1, 2], [3, 4], [5, 6], [7, 8]])
        data.set("J8", "below")
        data.set_values("M2", [[1, 2], [3, 4], [5, 6], [7, 8]])
        data.set("M6", "next")
        book.save(path)


def _keys_step(op: str, cell: str) -> dict[str, Any]:
    go: list[Any] = [{"chord": ["ctrl", "g"]}, {"wait": 1}, f"Data!{cell}", {"key": "enter"},
                     {"wait": 1}]  # fmt: skip
    if op == "totals_keys":
        keys = [*go, {"chord": ["ctrl", "shift", "t"]}, {"wait": 1.5}]
    else:
        keys = [*go, {"key": "alt"}, {"wait": 1}, "j", {"wait": 0.5}, "t", {"wait": 0.7}, "g",
                {"wait": 1.5}, {"key": "enter"}, {"wait": 1.5}]  # fmt: skip
    return {"op": "press_keys", "keys": [*keys, *[{"key": "escape"}, {"wait": 0.5}] * 3]}


def job(stamp: str) -> dict[str, Any]:
    close = {"op": "close", "save": False}
    books = []
    for name, steps in CASES.items():
        if name in MAC_ONLY:
            continue
        made: list[dict[str, Any]] = []
        for i, (op, where, arg) in enumerate(steps):
            if op == "table":
                step: dict[str, Any] = {"op": "add_table", "range": f"Data!{where}",
                                        "has_headers": arg == "headers"}  # fmt: skip
            else:
                step = _keys_step(op, where)
            made.append({**step, "id": f"{name}_{i}"})
        books.append({"file": "table_base.xlsx", "steps": [
            {"op": "open"}, *made, {"op": "save_as", "name": f"{name}.xlsx", "format": "xlsx"},
            close,
        ]})  # fmt: skip
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-tables",
        "package": "xlcraft",
        "purpose": "xlcraft tables: made, headers, a total row, converted to a range",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


_DIALOG = """tell application "System Events" to tell process "Microsoft Excel"
  keystroke "t" using command down
  delay 1.5
  set w to window 1
  set box to checkbox 1 of w
  if (value of box as integer) is not {wanted} then click box
  delay 0.3
  click button "OK" of w
  delay 1
end tell"""


def mac() -> None:
    import shutil

    from capture.excel import BUILD, CONTAINER, ROOT
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / "table_base_mac.xlsx"
    ws = 'worksheet "Data" of active workbook'
    log: dict[str, list[str]] = {}
    for name, steps in CASES.items():
        if name in WINDOWS_ONLY:
            continue
        path = CONTAINER / f"table_{name}_mac.xlsx"
        shutil.copy(source, path)
        osascript('tell application "Microsoft Excel"\nactivate\n'
                  f'open workbook workbook file name "{path}" update links do not update links\n'
                  "delay 1\nend tell")  # fmt: skip
        select = 'tell application "Microsoft Excel" to select range "{}" of ' + ws
        for op, where, arg in steps:
            scripts: list[str] = []
            if op == "table":
                wanted = "1" if arg == "headers" else "0"
                scripts = [select.format(where), _DIALOG.replace("{wanted}", wanted)]
            elif op == "totals_keys":
                scripts = [select.format(where),
                           'tell application "System Events" to keystroke "t" using '
                           "{command down, shift down}"]  # fmt: skip
            elif op == "totals_script":
                scripts = [f'tell application "Microsoft Excel" to set total of list object 1'
                           f" of {ws} to true"]  # fmt: skip
            elif op == "convert_script":
                scripts = [
                    f'tell application "Microsoft Excel" to convert to range list object 1 of {ws}'
                ]
            for script in scripts:
                r = osascript(script)
                log.setdefault(name, []).append(f"{r.returncode} {r.stderr.strip()[:160]}")
                osascript("delay 0.5")
            osascript('tell application "System Events" to tell process "Microsoft Excel" '
                      "to if (count of windows) > 1 then key code 53")  # fmt: skip
        osascript('tell application "Microsoft Excel"\nsave active workbook\n'
                  "close active workbook saving no\nend tell")  # fmt: skip
        shutil.copy(path, BUILD / path.name)
    (BUILD / "table_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:2500])


def tables(path: Path) -> list[str]:
    """Each table's name, range, header and totals rows, style, columns (names, totals labels
    and functions), and the sheet's cells, values and formulas, with their formats' fonts."""
    import xlio

    from capture.structure_more import state

    out = [x for x in state(path, selection=False) if "!" in x.split(" ")[0]]
    with zipfile.ZipFile(path) as z:
        for name in sorted(n for n in z.namelist() if re.fullmatch(r"xl/tables/table\d+\.xml", n)):
            xml = z.read(name).decode("utf-8")
            head = re.search(r"<table\b([^>]*)>", xml)
            attrs = dict(re.findall(r'(\w+)="([^"]*)"', head.group(1) if head else ""))
            style = re.search(r"<tableStyleInfo\b([^>]*)/>", xml)
            columns = re.findall(r"<tableColumn\b([^>]*?)/?>", xml)
            out.append(
                "table "
                + " ".join(
                    f"{k}={attrs.get(k, '-')}"
                    for k in (
                        "displayName",
                        "ref",
                        "headerRowCount",
                        "totalsRowCount",
                        "totalsRowShown",
                    )
                )
                + f" style {style.group(1).strip() if style else '-'}"
            )
            for c in columns:
                a = dict(re.findall(r'(\w+)="([^"]*)"', c))
                out.append(
                    f"column {a.get('name')} label={a.get('totalsRowLabel', '-')} "
                    f"function={a.get('totalsRowFunction', '-')}"
                )
    with xlio.open(path) as book:
        sheet = book.sheet("Data")
        out += [f"formula {f.row},{f.column} {f.formula.text}" for f in sheet.formulas()]
    return sorted(out)


def record(platform: str, results: Path) -> Path:
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {n: results / "artifacts" / f"{n}.xlsx" for n in CASES if n not in MAC_ONLY}
        build = result["environment"]["excel"]["build"]
        status = {s["id"]: s["status"] for w in result["workbooks"] for s in w["steps"]
                  if s.get("id")}  # fmt: skip
        lines = [f"# capture/table_accept.py job {result['job_id']} (manifest_sha256 "
                 f"{result['manifest_sha256']}); Excel {build}; steps not ok: "
                 + ", ".join(f"{k} {v}" for k, v in status.items() if v != "ok")]  # fmt: skip
        target = folder / "windows" / "table_accept.tsv"
    else:
        files = {n: results / f"table_{n}_mac.xlsx" for n in CASES if n not in WINDOWS_ONLY}
        log = json.loads((results / "table_mac_log.json").read_text())
        failed = [n for n, rs in log.items() if any(not r.startswith("0 ") for r in rs)]
        lines = [f"# capture/table_accept.py mac; Excel for Mac 16.115; script errors: {failed}"]
        target = folder / "table_accept_mac.tsv"
    for name, path in files.items():
        if not path.exists():
            lines.append(f"{name}\tnot saved")
            continue
        lines += [f"{name}\t{line}" for line in tables(path)]
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "job", "mac", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if args.action == "base":
        platform = args.paths[0]
        path = folder / (
            "windows/table_base.xlsx" if platform == "windows" else "table_base_mac.xlsx"
        )
        base(platform, path)
        print(path)
    elif args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.paths[0]), job(stamp), [folder / "windows" / "table_base.xlsx"]))
    elif args.action == "mac":
        mac()
    else:
        print(record(args.paths[0], Path(args.paths[1])))


if __name__ == "__main__":
    main()
