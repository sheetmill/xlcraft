"""What Excel's Replace All does to cells: ``replace_all``.

    uv run python -m capture.replace_all job OUT_DIR     # the Windows job's folder
    uv run python -m capture.replace_all record RESULTS  # windows/replace_all.tsv
    uv run python -m capture.replace_all mac             # Excel for Mac: drives it
    uv run python -m capture.replace_all mac-record BUILD  # replace_all_mac.tsv

Excel is driven only by the job and the ``mac`` action. A new workbook, one sheet per case, each
with the same cells: texts in several cases, a text with a quote prefix, a number, formulas, a text
that becomes a number or a formula when a part of it is replaced. Then Find and Replace's Replace
All: by a person's keys (Ctrl+H, the texts typed, Alt+A, Enter on Excel's count, Escape), with the
dialog's options as they open, or through the object model (the job format's ``replace``,
``Range.Replace`` on the sheet's cells) with the case's options. Recorded per sheet and cell, as
saved: the cell's type, its formula and its value, and the quote prefix of its format.

The Mac twin makes the object model's cases through AppleScript's ``replace`` (``look at`` part or
whole, ``match case``); the keys' case is Windows' only.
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

CELLS = [
    ("A1", "Low"), ("A2", "low"), ("A3", "Lower"), ("A4", "x Low y"), ("A5", '="Low"&"!"'),
    ("A6", "12"), ("A7", "=A6*2"), ("A8", "5x"), ("A9", "zz=1"), ("A10", "'Low"),
]  # fmt: skip
# case -> ("keys", find, replacement) or the replace step's fields
CASES: dict[str, dict[str, Any]] = {
    "keys_low": {"keys": ("Low", "Lo")},
    "om_low": {"what": "Low", "replacement": "Lo", "look_at": "part", "match_case": False},
    "om_match_case": {"what": "Low", "replacement": "Lo", "look_at": "part", "match_case": True},
    "om_whole": {"what": "Low", "replacement": "Lo", "look_at": "whole", "match_case": False},
    "om_to_number": {"what": "x", "replacement": "", "look_at": "part", "match_case": False},
    "om_to_formula": {"what": "zz", "replacement": "", "look_at": "part", "match_case": False},
    "om_reference": {"what": "A6", "replacement": "A1", "look_at": "part", "match_case": False},
    "om_wildcard": {"what": "L*w", "replacement": "X", "look_at": "part", "match_case": False},
    "om_digit": {"what": "2", "replacement": "3", "look_at": "part", "match_case": False},
}


def job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    names = list(CASES)
    steps.append({"op": "rename_sheet", "sheet": "Sheet1", "name": names[0]})
    for before, name in itertools.pairwise(names):
        steps.append({"op": "add_sheet", "name": name, "after": before})
    for name, case in CASES.items():
        for ref, text in CELLS:
            steps.append({"op": "set_text", "range": f"{name}!{ref}", "text": [[text]]})
        if "keys" in case:
            find, replacement = case["keys"]
            keys: list[Any] = [{"chord": ["ctrl", "h"]}, {"wait": 2}, find, {"key": "tab"},
                               {"wait": 1}, replacement, {"chord": ["alt", "a"]}, {"wait": 3},
                               {"key": "enter"}, {"wait": 2}, {"key": "escape"},
                               {"wait": 1}]  # fmt: skip
            steps.append({"op": "press_keys", "id": name, "sheet": name,
                          "select": f"{name}!A1", "keys": keys})  # fmt: skip
        else:
            steps.append({"op": "replace", "id": name, "range": f"{name}!A1:A10", **case})
    steps.append({"op": "save_as", "name": "replace_all.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-replace-all",
        "package": "xlcraft",
        "purpose": "xlcraft replace all: what Excel's Replace All makes of each cell",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def cells(path: Path) -> dict[str, list[str]]:
    """Each sheet's cells A1:A10: type, formula, value and quote prefix."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n).decode("utf-8", "replace") for n in z.namelist()
                 if n.endswith((".xml", ".rels"))}  # fmt: skip
    rels = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"',
                           parts["xl/_rels/workbook.xml.rels"]))  # fmt: skip
    strings = [re.sub(r"<[^>]+>", "", si) for si in re.findall(
        r"<si>(.*?)</si>", parts.get("xl/sharedStrings.xml", ""), re.S)]  # fmt: skip
    xfs = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)",
                     re.search(r"<cellXfs\b.*?</cellXfs>", parts["xl/styles.xml"], re.S)[0],  # type: ignore[index]
                     re.S)  # fmt: skip
    out: dict[str, list[str]] = {}
    for name, rid in re.findall(
        r'<sheet name="([^"]+)" sheetId="\d+"[^>]*?r:id="([^"]+)"', parts["xl/workbook.xml"]
    ):
        xml = parts["xl/" + rels[rid].removeprefix("/xl/")]
        found = []
        for ref, _ in CELLS:
            c = re.search(rf'<c r="{ref}"([^>]*?)(?:/>|>(.*?)</c>)', xml, re.S)
            if c is None:
                found.append(f"{ref}\t-\t-\t-\t-")
                continue
            kind = re.search(r'\bt="(\w+)"', c[1])
            style = re.search(r'\bs="(\d+)"', c[1])
            formula = re.search(r"<f\b[^>]*>(.*?)</f>", c[2] or "", re.S)
            value = re.search(r"<v>(.*?)</v>", c[2] or "", re.S)
            text = value[1] if value else ""
            if kind and kind[1] == "s" and value:
                text = strings[int(value[1])]
            prefix = 'quotePrefix="1"' in xfs[int(style[1])] if style else False
            found.append(
                "\t".join(
                    [
                        ref,
                        kind[1] if kind else "n",
                        formula[1] if formula else "-",
                        text,
                        str(int(prefix)),
                    ]
                )
            )
        out[name] = found
    return out


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/replace_all.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    lines.append("case\tcell\ttype\tformula\tvalue\tquote_prefix")
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, found in cells(results / "artifacts" / "replace_all.xlsx").items():
        status = steps.get(name, {}).get("status", "absent")
        count = (steps.get(name, {}).get("result") or {}).get("count", "-")
        lines.append(f"{name}\tstatus\t{status}\t-\t{count}\t-")
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / "replace_all.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Run the object model's cases in Excel for Mac and save into ``capture/build``."""
    import shutil
    import subprocess

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "replace_all_mac.xlsx"
    path.unlink(missing_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": []}

    def tell(*lines: str) -> None:
        script = 'tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell"
        try:
            r = osascript(script)
        except subprocess.TimeoutExpired:  # Excel's count message: Return answers it
            osascript('tell application "System Events" to tell process "Microsoft Excel" to '
                      "key code 36")  # fmt: skip
            log["steps"].append(f"{lines[0][:90]!r}: 0 (Excel's message answered)")
            return
        log["steps"].append(f"{lines[0][:90]!r}: {r.returncode} {r.stderr.strip()[:160]}")

    def ws(name: str) -> str:
        return f'worksheet "{name}" of active workbook'

    names = [n for n, case in CASES.items() if "keys" not in case]
    tell("activate", "set display alerts to false", "make new workbook", "delay 1")
    tell(f'set name of worksheet 1 of active workbook to "{names[0]}"')
    for before, name in itertools.pairwise(names):
        tell(f'make new worksheet at after {ws(before)} with properties {{name:"{name}"}}')
    for name in names:
        case = CASES[name]
        for ref, text in CELLS:
            quoted = text.replace("\\", "\\\\").replace('"', '\\"')
            tell(f'set formula of range "{ref}" of {ws(name)} to "{quoted}"')
        look = "whole" if case["look_at"] == "whole" else "part"
        tell(f'replace range "A1:A10" of {ws(name)} what "{case["what"]}" replacement '
             f'"{case["replacement"]}" look at {look} match case '
             f"{str(case['match_case']).lower()}")  # fmt: skip
    tell(f"activate object {ws(names[0])}")
    tell("set display alerts to false",
         f'save workbook as active workbook filename "{path}" file format workbook normal '
         "file format", "set display alerts to true")  # fmt: skip
    tell("close active workbook saving no")
    shutil.copy(path, BUILD / path.name)
    (BUILD / "replace_all_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print("\n".join(s for s in log["steps"] if ": 0 " not in s) or "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "replace_all_mac.json").read_text(encoding="utf-8"))
    failed = [s for s in log["steps"] if ": 0 " not in s]
    lines = [f"# capture/replace_all.py mac; Excel for Mac {log['excel']}, AppleScript's replace; "
             f"{len(failed)} steps failed"]  # fmt: skip
    lines.append("case\tcell\ttype\tformula\tvalue\tquote_prefix")
    for name, found in cells(build / "replace_all_mac.xlsx").items():
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "replace_all_mac.tsv"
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
