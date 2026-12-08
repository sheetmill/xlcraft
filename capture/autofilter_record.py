"""What Excel writes for an AutoFilter and its criteria: ``autofilter_record``.

    uv run python -m capture.autofilter_record job OUT_DIR     # the Windows job's folder
    uv run python -m capture.autofilter_record record RESULTS  # windows/autofilter_record.tsv

Excel is driven only by the job. A new workbook, one sheet per case, each holding the list A1:C7
(Name, Qty, Grade). Data > Filter by a person's keys (Ctrl+Shift+L with A1 selected) turns the
filter on or off; a criterion is set through the object model (the job format's ``autofilter``:
``Range.AutoFilter`` with a field, an operator and criteria), and so is a filter turned on or
removed for the route's twin. Recorded per sheet: its ``<autoFilter>`` as saved, the workbook's
``_xlnm._FilterDatabase`` name for it, and which rows are hidden. Which rows a criterion matches is
a question of its own; this capture records what Excel writes.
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

LIST = [["Name", "Qty", "Grade"], ["b", 5, "Low"], ["a", 12, "High"], ["c", 1, "Medium"],
        ["d", 8, "Low"], ["e", 3, "High"], ["f", 20, "Medium"]]  # fmt: skip
KEYS: list[Any] = [{"chord": ["ctrl", "shift", "l"]}, {"wait": 2}]
# case -> steps after the list: ("keys",) for Ctrl+Shift+L, or the autofilter step's fields
CASES: dict[str, list[dict[str, Any]]] = {
    "keys_on": [{"keys": True}],
    "om_on": [{}],
    "om_gt": [{"field": 2, "operator": "and", "criteria1": ">5"}],
    "om_between": [{"field": 2, "operator": "and", "criteria1": ">2", "criteria2": "<10"}],
    "om_or": [{"field": 2, "operator": "or", "criteria1": "=1", "criteria2": "=20"}],
    "om_values": [{"field": 3, "operator": "values", "values": ["Low", "High"]}],
    "om_top2": [{"field": 2, "operator": "top10_items", "criteria1": 2}],
    "om_top_percent": [{"field": 2, "operator": "top10_percent", "criteria1": 50}],
    "om_above_average": [{"field": 2, "operator": "dynamic", "dynamic": "above_average"}],
    "om_begins": [{"field": 1, "operator": "and", "criteria1": "=a*"}],
    "om_two_fields": [
        {"field": 2, "operator": "and", "criteria1": ">2"},
        {"field": 3, "operator": "values", "values": ["Low"]},
    ],
    "om_remove": [{"field": 2, "operator": "and", "criteria1": ">5"}, {"remove": True}],
    "keys_off": [{"field": 2, "operator": "and", "criteria1": ">5"}, {"keys": True}],
}


def job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    names = list(CASES)
    steps.append({"op": "rename_sheet", "sheet": "Sheet1", "name": names[0]})
    for before, name in itertools.pairwise(names):
        steps.append({"op": "add_sheet", "name": name, "after": before})
    for name, commands in CASES.items():
        steps.append({"op": "write", "range": f"{name}!A1:C7", "values": LIST})
        for n, command in enumerate(commands):
            if command.get("keys"):
                steps.append({"op": "press_keys", "id": f"{name}__{n}", "sheet": name,
                              "select": f"{name}!A1", "keys": KEYS})  # fmt: skip
            else:
                steps.append({"op": "autofilter", "id": f"{name}__{n}",
                              "range": f"{name}!A1:C7", **command})  # fmt: skip
    steps.append({"op": "save_as", "name": "autofilter_record.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-autofilter-record",
        "package": "xlcraft",
        "purpose": "xlcraft autofilter: what Excel writes for a filter and its criteria",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def filters(path: Path) -> dict[str, list[str]]:
    """Each sheet's ``<autoFilter>``, its ``_FilterDatabase`` name and its hidden rows."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n).decode("utf-8", "replace") for n in z.namelist()
                 if n.endswith((".xml", ".rels"))}  # fmt: skip
    book = parts["xl/workbook.xml"]
    rels = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"',
                           parts["xl/_rels/workbook.xml.rels"]))  # fmt: skip
    names = re.findall(r"<definedName\b[^>]*>[^<]*</definedName>", book)
    out: dict[str, list[str]] = {}
    sheets = re.findall(r'<sheet name="([^"]+)" sheetId="\d+"[^>]*?r:id="([^"]+)"', book)
    for index, (name, rid) in enumerate(sheets):
        xml = parts["xl/" + rels[rid].removeprefix("/xl/")]
        found = re.search(r"<autoFilter\b[^>]*/>|<autoFilter\b.*?</autoFilter>", xml, re.S)
        element = re.sub(r">\s+<", "><", found.group(0)) if found else "-"
        lines = [f"autoFilter\t{element}"]
        own = [n for n in names if f'localSheetId="{index}"' in n]
        lines += [f"name\t{n}" for n in own] or ["name\t-"]
        hidden = re.findall(r'<row r="(\d+)"[^>]*\bhidden="1"', xml)
        lines.append(f"hidden\t{','.join(hidden) or '-'}")
        out[name] = lines
    return out


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/autofilter_record.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, found in filters(results / "artifacts" / "autofilter_record.xlsx").items():
        status = sorted(
            {str(s.get("status")) for k, s in steps.items() if k.startswith(name + "__")}
        )
        lines.append(f"{name}\tstatus\t{','.join(status) or 'absent'}")
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / "autofilter_record.tsv"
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
