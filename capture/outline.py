"""What Excel writes when it groups rows and columns: ``outline``.

    uv run python -m capture.outline job OUT_DIR      # the Windows job's folder
    uv run python -m capture.outline record RESULTS   # windows/outline.tsv

Excel is driven only by the job. A new workbook, one sheet per case, with texts in A1:A10 and
A1:F1. Each case's commands are a person's keys on whole rows or columns, selected from their
cells (Shift+Space, Ctrl+Space): Data > Group (Shift+Alt+Right), Ungroup (Shift+Alt+Left), Hide
Detail and Show Detail (Alt A H, Alt A J). Recorded per sheet: its ``<sheetPr>``, its
``<sheetFormatPr>``, its ``<col>`` elements and its rows' elements, as saved.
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
