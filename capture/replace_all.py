"""What Excel's Replace All does to cells: ``replace_all``.

    uv run python -m capture.replace_all job OUT_DIR     # the Windows job's folder
    uv run python -m capture.replace_all record RESULTS  # windows/replace_all.tsv

Excel is driven only by the job. A new workbook, one sheet per case, each with the same cells:
texts in several cases, a text with a quote prefix, a number, formulas, a text that becomes a
number or a formula when a part of it is replaced. Then Find and Replace's Replace All: by a
person's keys (Ctrl+H, the texts typed, Alt+A, Enter on Excel's count, Escape), with the dialog's
options as they open, or through the object model (the job format's ``replace``,
``Range.Replace`` on the sheet's cells) with the case's options. Recorded per sheet and cell, as
saved: the cell's type, its formula and its value, and the quote prefix of its format.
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


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record"])
    parser.add_argument("path")
    args = parser.parse_args()
    if args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.path), job(stamp), []))
    else:
        print(record(Path(args.path)))


if __name__ == "__main__":
    main()
