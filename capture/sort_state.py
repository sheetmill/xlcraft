"""The sort state Excel writes after sorting a range: ``sort_state``.

    uv run python -m capture.sort_state job OUT_DIR       # the Windows job's folder
    uv run python -m capture.sort_state record RESULTS    # windows/sort_state.tsv
    uv run python -m capture.sort_state mac               # Excel for Mac: drives it
    uv run python -m capture.sort_state mac-record BUILD  # sort_state_mac.tsv

Excel is driven only by the job and the ``mac`` action. A workbook built with openpyxl, one sheet
per case, each with the list A1:C7 (``Name``, ``Qty``, ``Grade``). Each case sorts the list
through the object model with keys given as one cell of their column (Windows: the job format's
``sort``, ``Worksheet.Sort``; the Mac: AppleScript's ``sort``), or on Windows by a person's keys
from a cell of the list (Data > Sort A to Z or Z to A: Alt A S A, Alt A S D). Recorded per case:
the sheet's ``sortState`` whole and the list's rows after the sort.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

ROWS = [
    ["Name", "Qty", "Grade"],
    ["a", 30, "x"],
    ["b", 10, "Y"],
    ["c", 50, "x"],
    ["d", 20, "y"],
    ["e", 40, "Jan"],
    ["f", 10, "Feb"],
]
MONTHS = "Jan,Feb,Mar,Apr,May,Jun,Jul,Aug,Sep,Oct,Nov,Dec"
# case -> (range, keys: (cell, descending), header, match case, custom list on the first key);
# or ("keys", cell selected, "a" | "d") for a person's Sort A to Z / Z to A
CASES: dict[str, tuple[Any, ...]] = {
    "key_header": ("A1:C7", [("B1", False)], True, False, False),
    "key_middle": ("A1:C7", [("B4", True)], True, False, False),
    "two_keys": ("A1:C7", [("B1", False), ("C1", True)], True, False, False),
    "no_header": ("A2:C7", [("B2", False)], False, False, False),
    "match_case": ("A1:C7", [("C1", False)], True, True, False),
    "custom": ("A1:C7", [("C1", False)], True, False, True),
    "keys_az": ("keys", "B3", "a"),
    "keys_za": ("keys", "C5", "d"),
}
WINDOWS_ONLY = {"keys_az", "keys_za"}


def base(path: Path) -> None:
    from openpyxl import Workbook

    wb = Workbook()
    wb.remove(wb.active)
    for name in CASES:
        ws = wb.create_sheet(name)
        for r, row in enumerate(ROWS, start=1):
            for c, value in enumerate(row, start=1):
                ws.cell(r, c, value)
    wb.save(path)


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-sort-state"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    base(out / "files" / "sort_state.xlsx")
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for name, case in CASES.items():
        if case[0] == "keys":
            _, cell, way = case
            keys: list[Any] = [{"key": "alt"}, {"wait": 1}, "a", {"wait": 1}, "s", {"wait": 1},
                               way, {"wait": 2}]  # fmt: skip
            steps.append({"op": "press_keys", "id": name, "sheet": name,
                          "select": f"{name}!{cell}", "keys": keys})  # fmt: skip
            continue
        ref, given, header, match_case, custom = case
        sort_keys = []
        for k, (cell, descending) in enumerate(given):
            key: dict[str, Any] = {
                "key": cell,
                "order": "descending" if descending else "ascending",
            }
            if custom and k == 0:
                key["custom_order"] = MONTHS
            sort_keys.append(key)
        steps.append({"op": "sort", "id": name, "range": f"{name}!{ref}", "keys": sort_keys,
                      "header": "yes" if header else "no", "match_case": match_case})  # fmt: skip
    steps += [
        {"op": "save_as", "name": "sort_state.win.xlsx", "format": "xlsx"},
        {"op": "close", "save": False},
    ]
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft sort: the sort state Excel writes after sorting a range",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"file": "sort_state.xlsx", "steps": steps}],
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def states(path: Path) -> dict[str, list[str]]:
    """Each sheet's ``sortState`` whole and the list's rows."""
    import xlio

    out: dict[str, list[str]] = {}
    with zipfile.ZipFile(path) as z:
        book = z.read("xl/workbook.xml").decode()
        rels = z.read("xl/_rels/workbook.xml.rels").decode()
        targets = {}
        for element in re.findall(r"<Relationship\b[^>]*>", rels):  # attributes in any order
            rid = re.search(r'\bId="([^"]+)"', element)
            target = re.search(r'\bTarget="([^"]+)"', element)
            if rid and target:
                targets[rid[1]] = target[1]
        xml = {
            name: z.read("xl/" + targets[rid].removeprefix("/xl/")).decode()
            for name, rid in re.findall(r'<sheet name="([^"]+)"[^>]*?r:id="([^"]+)"', book)
        }
    with xlio.open(path) as wb:
        for name, text in xml.items():
            m = re.search(r"<sortState\b.*?</sortState>|<sortState\b[^>]*/>", text, re.S)
            lines = [f"sortState\t{m[0] if m else 'absent'}"]
            cells = {(c.row, c.column): c.value for c in wb.sheet(name).cells()}
            for r in range(1, 8):
                lines.append(f"row{r}\t" + "\t".join(str(cells.get((r, c), "")) for c in (1, 2, 3)))
            out[name] = lines
    return out


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/sort_state.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    statuses = {
        s["id"]: str(s.get("status")) for s in result["workbooks"][0]["steps"] if s.get("id")
    }
    for name, found in states(results / "artifacts" / "sort_state.win.xlsx").items():
        lines.append(f"{name}\tstatus\t{statuses.get(name, 'absent')}")
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / "sort_state.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Sort each sheet in Excel for Mac through AppleScript; the copy into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    src, dst = CONTAINER / "sort_state.xlsx", CONTAINER / "sort_state.mac.xlsx"
    src.unlink(missing_ok=True)
    dst.unlink(missing_ok=True)
    base(src)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}
    book = f'workbook "{src.name}"'
    script = [
        "activate",
        "set display alerts to false",
        f'open workbook workbook file name "{src}" update links do not update links',
    ]
    for name, case in CASES.items():
        if name in WINDOWS_ONLY:
            continue
        ref, given, header, match_case, custom = case
        ws = f'worksheet "{name}" of {book}'
        parts = [f'sort (range "{ref}" of {ws})']
        for k, (cell, descending) in enumerate(given, start=1):
            order = "sort descending" if descending else "sort ascending"
            parts.append(f'key{k} (range "{cell}" of {ws}) order{k} {order}')
        parts.append(f"header {'header yes' if header else 'header no'}")
        # Excel's built-in lists counted from 2 (1: none); 4 is the months' short names
        parts.append(f"order custom {4 if custom else 1}")
        parts.append(f"match case {'true' if match_case else 'false'}")
        parts.append("orientation sort columns")  # AppleScript's name for a top-to-bottom sort
        script.append(" ".join(parts))
    script += [
        f'save workbook as {book} filename "{dst}" file format workbook normal file format',
        f'close workbook "{dst.name}" saving no',
        "set display alerts to true",
    ]
    r = osascript('tell application "Microsoft Excel"\n' + "\n".join(script) + "\nend tell")
    log["steps"]["run"] = f"{r.returncode} {r.stderr.strip()[:300]}".strip()
    if dst.exists():
        shutil.copy(dst, BUILD / dst.name)
    (BUILD / "sort_state_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "sort_state_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/sort_state.py mac; Excel for Mac {log['excel']}, AppleScript's sort; run "
        f"{log['steps'].get('run', 'absent')}"
    ]
    saved = build / "sort_state.mac.xlsx"
    for name, found in (states(saved) if saved.exists() else {}).items():
        if name in WINDOWS_ONLY:
            continue
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "sort_state_mac.tsv"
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
