"""What Excel writes for a sheet's page setup: ``page_setup``.

    uv run python -m capture.page_setup job OUT_DIR     # the Windows job's folder
    uv run python -m capture.page_setup record RESULTS  # windows/page_setup.tsv

Excel is driven only by the job. A new workbook, one sheet per case, each with texts in A1:C7.
Each case sets page setup through the object model (the job format's ``page_setup``, the
``PageSetup`` properties, the print area and titles) or by a person's keys on the Page Layout tab
(Orientation > Landscape: Alt P O, Down, Enter; Print Area > Set Print Area: Alt P R S with A1:C7
selected). Recorded per sheet: ``<sheetPr>``, ``<printOptions>``, ``<pageMargins>``,
``<pageSetup>``, ``<headerFooter>`` as saved, the sheet's print names and its relationships'
kinds (a printer settings part).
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

# case -> the page_setup step's fields, or {"keys": [...], "select": cells}
CASES: dict[str, dict[str, Any]] = {
    "om_landscape": {"orientation": "landscape"},
    "keys_landscape": {
        "keys": [
            {"key": "alt"},
            {"wait": 1},
            "p",
            {"wait": 1},
            "o",
            {"wait": 1},
            {"key": "down"},
            {"key": "enter"},
            {"wait": 2},
        ],
        "select": "A1",
    },
    "om_a4": {"paper_size": 9},
    "om_zoom": {"zoom": 75},
    "om_fit_wide": {"fit_to_pages_wide": 1, "fit_to_pages_tall": False},
    "om_margins": {
        "left_margin": 36,
        "right_margin": 36,
        "top_margin": 72,
        "bottom_margin": 72,
        "header_margin": 18,
        "footer_margin": 18,
    },
    "om_center_grid": {
        "center_horizontally": True,
        "center_vertically": True,
        "print_gridlines": True,
        "print_headings": True,
    },
    "om_headers": {"center_header": "&P of &N", "left_footer": "&D", "right_footer": "&A"},
    "om_print_area": {"print_area": "$A$1:$C$7"},
    "keys_print_area": {
        "keys": [{"key": "alt"}, {"wait": 1}, "p", {"wait": 1}, "r", {"wait": 1}, "s", {"wait": 2}],
        "select": "A1:C7",
    },
    "om_titles": {"print_title_rows": "$1:$1", "print_title_columns": "$A:$A"},
    "om_first_page": {"first_page_number": 3},
    "om_bw_draft_order": {"black_and_white": True, "draft": True, "order": "over_then_down"},
}


def job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    names = list(CASES)
    steps.append({"op": "rename_sheet", "sheet": "Sheet1", "name": names[0]})
    for before, name in itertools.pairwise(names):
        steps.append({"op": "add_sheet", "name": name, "after": before})
    for name, case in CASES.items():
        steps.append({"op": "write", "range": f"{name}!A1:C7",
                      "values": [[f"{c}{r}" for c in "ABC"] for r in range(1, 8)]})  # fmt: skip
        if "keys" in case:
            steps.append({"op": "press_keys", "id": name, "sheet": name,
                          "select": f"{name}!{case['select']}", "keys": case["keys"]})  # fmt: skip
        else:
            steps.append({"op": "page_setup", "id": name, "sheet": name, **case})
    steps.append({"op": "save_as", "name": "page_setup.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-page-setup",
        "package": "xlcraft",
        "purpose": "xlcraft page setup: what Excel writes for page setup, print area and titles",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def setups(path: Path) -> dict[str, list[str]]:
    """Each sheet's page setup elements, print names and relationship kinds."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n).decode("utf-8", "replace") for n in z.namelist()
                 if n.endswith((".xml", ".rels"))}  # fmt: skip
    book = parts["xl/workbook.xml"]
    rels = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"',
                           parts["xl/_rels/workbook.xml.rels"]))  # fmt: skip
    names = re.findall(r"<definedName\b[^>]*>[^<]*</definedName>", book)
    sheets = re.findall(r'<sheet name="([^"]+)" sheetId="\d+"[^>]*?r:id="([^"]+)"', book)
    out: dict[str, list[str]] = {}
    for index, (name, rid) in enumerate(sheets):
        part = "xl/" + rels[rid].removeprefix("/xl/")
        xml = parts[part]
        found = []
        for tag in ("sheetPr", "printOptions", "pageMargins", "pageSetup", "headerFooter"):
            m = re.search(rf"<{tag}\b.*?(?:/>|</{tag}>)", xml, re.S)
            element = re.sub(r"\s+", " ", m.group(0)) if m else "-"
            found.append(f"{tag}\t{element}")
        own = [n for n in names if f'localSheetId="{index}"' in n]
        found += [f"name\t{n}" for n in own] or ["name\t-"]
        sheet_rels = parts.get(part.replace("worksheets/", "worksheets/_rels/") + ".rels", "")
        kinds = sorted(k.rsplit("/", 1)[-1] for k in re.findall(r'Type="([^"]+)"', sheet_rels))
        found.append(f"relationships\t{','.join(kinds) or '-'}")
        out[name] = found
    return out


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    printer = json.dumps(result["environment"].get("printer", {}), sort_keys=True)
    lines = [f"# capture/page_setup.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}; printer {printer}"]  # fmt: skip
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, found in setups(results / "artifacts" / "page_setup.xlsx").items():
        lines.append(f"{name}\tstatus\t{steps.get(name, {}).get('status', 'absent')}")
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / "page_setup.tsv"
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
