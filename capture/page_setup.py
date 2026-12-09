"""What Excel writes for a sheet's page setup: ``page_setup``.

    uv run python -m capture.page_setup job OUT_DIR     # the Windows job's folder
    uv run python -m capture.page_setup record RESULTS  # windows/page_setup.tsv
    uv run python -m capture.page_setup mac             # Excel for Mac: drives it
    uv run python -m capture.page_setup mac-record BUILD  # page_setup_mac.tsv

Excel is driven only by the job and the ``mac`` action. A new workbook, one sheet per case, each
with texts in A1:C7. Each case sets page setup through the object model (the job format's
``page_setup``, the ``PageSetup`` properties, the print area and titles) or by a person's keys on
the Page Layout tab (Orientation > Landscape: Alt P O, Down, Enter; Print Area > Set Print Area:
Alt P R S with A1:C7 selected). Recorded per sheet: ``<sheetPr>``, ``<printOptions>``,
``<pageMargins>``, ``<pageSetup>``, ``<headerFooter>`` as saved, the sheet's print names and its
relationships' kinds (a printer settings part).

The Mac twin sets the object model's cases through AppleScript's ``page setup object`` of the
sheet, each property by its name in Excel's scripting dictionary (margins in points; orientation
is ``page orientation``; fitting is ``zoom`` set to ``false``, then ``fit to pages wide`` and
``tall`` as integers). The dictionary has no paper size and no form for "automatic" pages tall:
those are set by macros, the capture helper's ``SetPaperSize`` and ``FitAutomatic`` (one page
wide, automatic tall; ``capture/mac_helper.py``), the workbook under test staying ``.xlsx``.
One case is the Mac's own (``MAC_CASES``: two pages wide by three tall); the keys' cases are
Windows' only.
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

from capture import mac_helper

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
    found = result["environment"].get("printer", {})  # its name identifies a machine: left out
    printer = json.dumps({k: v for k, v in found.items() if k != "name"}, sort_keys=True)
    lines = [f"# capture/page_setup.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}; printer {printer}"]  # fmt: skip
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, found in setups(results / "artifacts" / "page_setup.xlsx").items():
        lines.append(f"{name}\tstatus\t{steps.get(name, {}).get('status', 'absent')}")
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / "page_setup.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


# The Mac's own cases, beside the object model's (no Windows twin: a fit set on both axes).
MAC_CASES: dict[str, dict[str, Any]] = {
    "mac_fit_2x3": {"fit_to_pages_wide": 2, "fit_to_pages_tall": 3},
}

# The job's names as AppleScript's page setup properties (Excel's dictionary, Excel.sdef), and
# their values' spelling there.
_MAC_PROPS = {
    "orientation": "page orientation", "paper_size": "paper size", "zoom": "zoom",
    "fit_to_pages_wide": "fit to pages wide", "fit_to_pages_tall": "fit to pages tall",
    "left_margin": "left margin", "right_margin": "right margin", "top_margin": "top margin",
    "bottom_margin": "bottom margin", "header_margin": "header margin",
    "footer_margin": "footer margin", "center_horizontally": "center horizontally",
    "center_vertically": "center vertically", "print_gridlines": "print gridlines",
    "print_headings": "print headings", "black_and_white": "black and white", "draft": "draft",
    "first_page_number": "first page number", "order": "order",
    "center_header": "center header", "left_footer": "left footer", "right_footer": "right footer",
    "print_area": "print area", "print_title_rows": "print title rows",
    "print_title_columns": "print title columns",
}  # fmt: skip
_MAC_VALUES = {"landscape": "landscape", "over_then_down": "over then down", 9: "paper a4"}


def _mac_value(value: Any) -> str:
    if isinstance(value, bool):
        return str(value).lower()
    if value in _MAC_VALUES:
        return _MAC_VALUES[value]
    if isinstance(value, str):
        return '"' + value.replace('"', '\\"') + '"'
    return str(value)


def mac() -> None:
    """Run the object model's cases in Excel for Mac and save into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "page_setup_mac.xlsx"
    path.unlink(missing_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": [], "macros": []}

    def tell(*lines: str) -> None:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log["steps"].append(f"{lines[0][:90]!r}: {r.returncode} {r.stderr.strip()[:160]}")

    def ws(name: str) -> str:
        return f'worksheet "{name}" of active workbook'

    cases = {n: case for n, case in CASES.items() if "keys" not in case} | MAC_CASES
    names = list(cases)
    tell("activate", "make new workbook", "delay 1")
    book = osascript('tell application "Microsoft Excel" to get name of active workbook').stdout
    book = book.strip()
    # the capture helper's macros, for what AppleScript cannot set (paper, automatic tall); it is
    # opened before alerts are turned off, so that its macro prompt shows and is answered
    if not mac_helper.open_helper(log):
        raise SystemExit(f"the capture helper did not open: {json.dumps(log)}")
    tell(f'activate object workbook "{book}"', "set display alerts to false")
    tell(f'set name of worksheet 1 of active workbook to "{names[0]}"')
    for before, name in itertools.pairwise(names):
        tell(f'make new worksheet at after {ws(before)} with properties {{name:"{name}"}}')
    for name in names:
        for r in range(1, 8):
            for c in "ABC":
                tell(f'set value of range "{c}{r}" of {ws(name)} to "{c}{r}"')
        if any(key.startswith("fit_to_pages") for key in cases[name]):
            tell(f"set zoom of page setup object of {ws(name)} to false")  # fit to pages
        for key, value in cases[name].items():
            if key == "paper_size":
                out = mac_helper.run_macro("SetPaperSize", name, value)
                log["macros"].append(f"{name}: SetPaperSize {value} -> {out}")
                continue
            if value is False and key == "fit_to_pages_tall":
                assert cases[name].get("fit_to_pages_wide") == 1  # the macro sets one wide
                out = mac_helper.run_macro("FitAutomatic", name)
                log["macros"].append(f"{name}: FitAutomatic -> {out}")
                continue
            tell(f"set {_MAC_PROPS[key]} of page setup object of {ws(name)} to "
                 f"{_mac_value(value)}")  # fmt: skip
    log["macros"].append(f"close helper -> {mac_helper.close_helper()}")
    tell(f'activate object workbook "{book}"')
    tell(f"activate object {ws(names[0])}")
    tell(f'save workbook as active workbook filename "{path}" file format workbook normal '
         "file format")  # fmt: skip
    tell("close active workbook saving no", "set display alerts to true")
    shutil.copy(path, BUILD / path.name)
    (BUILD / "page_setup_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print("\n".join(s for s in log["steps"] if ": 0 " not in s) or "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "page_setup_mac.json").read_text(encoding="utf-8"))
    failed = [s for s in log["steps"] if ": 0 " not in s]
    skipped = log.get("skipped", [])
    macros = log.get("macros", [])
    helper = ", and the capture helper's macros" if macros else ""
    lines = [f"# capture/page_setup.py mac; Excel for Mac {log['excel']}, AppleScript's page "
             f"setup object{helper}; {len(failed)} steps failed, "
             f"{len(skipped)} skipped"]  # fmt: skip
    lines += [f"failed\t{s}" for s in failed]
    lines += [f"skipped\t{s}" for s in skipped]
    lines += [f"macro\t{s}" for s in macros]
    for name, found in setups(build / "page_setup_mac.xlsx").items():
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "page_setup_mac.tsv"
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
