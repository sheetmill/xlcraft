"""What Excel writes sorting by a cell's color, its font's color or its icon: ``sort_color``.

    uv run python -m capture.sort_color job OUT_DIR       # the Windows job's folder
    uv run python -m capture.sort_color record RESULTS    # windows/sort_color.tsv
    uv run python -m capture.sort_color mac               # Excel for Mac: drives it
    uv run python -m capture.sort_color mac-record BUILD  # sort_color_mac.tsv

Excel is driven only by the job and the ``mac`` action. A workbook built with openpyxl, one sheet
per case, each with the list A1:C7 (``Name``, ``Score``, ``Note``): two of the scores filled red
and one yellow, two notes in a red font, and a ``3Arrows`` icon set on the scores. Each case sorts
the list, its header row in the range, through the object model: on Windows the job format's
``sort`` (``SortFields.Add`` with ``SortOn``, then ``SortOnValue.Color`` or ``SetIcon``); on the
Mac the capture helper's macros ``SortByColor`` and ``SortByIcon`` (``capture/mac_helper.py``:
**macros from the capture helper were run**), and for the case with a value key after the color
key, AppleScript's ``add sortfield`` on the sheet's sort object after the macro, then ``apply
sort``. Recorded per case: the sheet's ``sortState`` whole and the rows after the sort; per
workbook, its ``dxfs`` (the formats a color key refers to).
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import mac_helper
from capture.sort_state import states

RED = 0x0000FF  # r + 256 g + 65536 b, as the object model's colors: pure red
ROWS = [
    ["Name", "Score", "Note"],
    ["a", 10, "x"],
    ["b", 60, "y"],
    ["c", 30, "z"],
    ["d", 50, "x"],
    ["e", 20, "y"],
    ["f", 40, "z"],
]
FILLS = {"B3": "FFFF0000", "B4": "FFFFFF00", "B5": "FFFF0000"}  # b, d red; c yellow
RED_NOTES = ("C5", "C6")  # d, e
# case -> the sort's keys, each (cell, sort_on, color or (icon set, index) or None, descending)
CASES: dict[str, list[tuple[str, str, Any, bool]]] = {
    "cell_top": [("B1", "cell_color", RED, False)],
    "cell_bottom": [("B1", "cell_color", RED, True)],
    "font_top": [("C1", "font_color", RED, False)],
    "icon_top": [("B1", "icon", ("3Arrows", 1), False)],
    "color_then_value": [("B1", "cell_color", RED, False), ("A1", "values", None, True)],
}
_XL_ICON_SETS = {"3Arrows": 1}


def base(path: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.formatting.rule import IconSetRule
    from openpyxl.styles import Font, PatternFill

    wb = Workbook()
    wb.remove(wb.active)
    for name in CASES:
        ws = wb.create_sheet(name)
        for r, row in enumerate(ROWS, start=1):
            for c, value in enumerate(row, start=1):
                ws.cell(r, c, value)
        for ref, rgb in FILLS.items():
            ws[ref].fill = PatternFill("solid", start_color=rgb, end_color=rgb)
        for ref in RED_NOTES:
            ws[ref].font = Font(color="FFFF0000")
        ws.conditional_formatting.add(
            "B2:B7", IconSetRule("3Arrows", "percent", [0, 33, 67], showValue=None)
        )
    wb.save(path)


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-sort-color"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    base(out / "files" / "sort_color.xlsx")
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for name, keys in CASES.items():
        sort_keys = []
        for cell, on, what, descending in keys:
            key: dict[str, Any] = {
                "key": cell,
                "order": "descending" if descending else "ascending",
            }
            if on != "values":
                key["sort_on"] = on
            if on in ("cell_color", "font_color"):
                key["color"] = what
            elif on == "icon":
                key["icon"] = {"set": what[0], "index": what[1]}
            sort_keys.append(key)
        steps.append({"op": "sort", "id": name, "range": f"{name}!A1:C7", "keys": sort_keys,
                      "header": "yes"})  # fmt: skip
    steps += [
        {"op": "save_as", "name": "sort_color.win.xlsx", "format": "xlsx"},
        {"op": "close", "save": False},
    ]
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft sort by color and icon: what Excel writes sorting by a cell's color, "
        "its font's color or its icon",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"file": "sort_color.xlsx", "steps": steps}],
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def dxfs(path: Path) -> str:
    with zipfile.ZipFile(path) as z:
        styles = z.read("xl/styles.xml").decode()
    found = re.search(r"<dxfs\b.*?</dxfs>|<dxfs\b[^>]*/>", styles, re.S)
    return found[0] if found else "absent"


def _lines(path: Path) -> list[str]:
    lines = [f"book\tdxfs\t{dxfs(path)}"]
    for name, found in states(path).items():
        lines += [f"{name}\t{line}" for line in found]
    return lines


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/sort_color.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    statuses = {s["id"]: str(s.get("status")) for s in result["workbooks"][0]["steps"]
                if s.get("id")}  # fmt: skip
    lines += [f"{name}\tstatus\t{status}" for name, status in statuses.items()]
    lines += _lines(results / "artifacts" / "sort_color.win.xlsx")
    target = ROOT / "tests" / "captures" / "windows" / "sort_color.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Sort each sheet in Excel for Mac by the capture helper's macros; into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    src, dst = CONTAINER / "sort_color.xlsx", CONTAINER / "sort_color.mac.xlsx"
    src.unlink(missing_ok=True)
    dst.unlink(missing_ok=True)
    base(src)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}
    book = f'workbook "{src.name}"'

    def tell(label: str, *lines: str) -> None:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log["steps"][label] = f"{r.returncode} {(r.stdout + r.stderr).strip()[:300]}".strip()

    tell("open", "activate",
         f'open workbook workbook file name "{src}" update links do not update links')  # fmt: skip
    if not mac_helper.open_helper(log):
        raise SystemExit(f"the capture helper did not open: {json.dumps(log)}")
    tell("alerts", f"activate object {book}", "set display alerts to false")
    for name, keys in CASES.items():
        cell, on, what, descending = keys[0]
        order = 2 if descending else 1  # the macros' 1 on top, 2 on the bottom
        tell(f"{name} activate", f"activate object {book}")
        if on == "icon":
            out = mac_helper.run_macro("SortByIcon", name, "A1:C7", cell, _XL_ICON_SETS[what[0]],
                                       what[1], order)  # fmt: skip
        else:
            out = mac_helper.run_macro("SortByColor", name, "A1:C7", cell,
                                       1 if on == "cell_color" else 2, what, order)  # fmt: skip
        log["steps"][f"{name} macro"] = f"0 {out}"
        ws = f'worksheet "{name}" of {book}'
        for k, (cell, _, _, descending) in enumerate(keys[1:], start=2):
            way = "sort descending" if descending else "sort ascending"
            tell(f"{name} key{k}", f"add sortfield (sortfieldset of sort object of {ws}) key "
                 f'(range "{cell}" of {ws}) sorton sort on cell value order {way}')  # fmt: skip
        if len(keys) > 1:
            tell(f"{name} apply", f"apply sort (sort object of {ws})")
    log["steps"]["close helper"] = f"0 {mac_helper.close_helper()}"
    tell("save", f"activate object {book}",
         f'save workbook as {book} filename "{dst}" file format workbook normal file format',
         f'close workbook "{dst.name}" saving no', "set display alerts to true")  # fmt: skip
    if dst.exists():
        shutil.copy(dst, BUILD / dst.name)
    (BUILD / "sort_color_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "sort_color_mac.json").read_text(encoding="utf-8"))
    failed = [k for k, v in log["steps"].items() if not v.startswith("0")]
    lines = [
        f"# capture/sort_color.py mac; Excel for Mac {log['excel']}, the capture helper's "
        f"macros and AppleScript's sort fields; steps failed: {', '.join(failed) or 'none'}"
    ]
    lines += [f"macro\t{k}\t{v[2:]}" for k, v in log["steps"].items() if k.endswith(" macro")]
    saved = build / "sort_color.mac.xlsx"
    lines += _lines(saved) if saved.exists() else ["absent"]
    target = ROOT / "tests" / "captures" / "sort_color_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record", "mac", "mac-record"])
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "job":
        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(job(Path(args.path), stamp))
    elif args.action == "mac":
        mac()
    elif args.action == "mac-record":
        print(mac_record(Path(args.path)))
    else:
        print(record(Path(args.path)))


if __name__ == "__main__":
    main()
