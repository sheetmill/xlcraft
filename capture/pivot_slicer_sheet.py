"""A sheet deleted whose slicer, with items chosen, also filters a pivot table on another sheet.

    uv run python -m capture.pivot_slicer_sheet base          # the base, into tests/captures/
    uv run python -m capture.pivot_slicer_sheet job DIR       # Windows job: every case
    uv run python -m capture.pivot_slicer_sheet mac           # drive Excel for Mac
    uv run python -m capture.pivot_slicer_sheet record PLATFORM RESULTS

The base (built with xlcraft) holds the data alone: sheet ``Data``, twelve rows of regions,
kinds and amounts, and an empty sheet ``P1``. On Windows Excel builds the rest itself, by the job
format's operations: the pivot table ``PT1`` on ``P1`` (regions as rows, the sum of amounts),
``P1`` copied as ``P2`` (its table shares the cache), a slicer on ``P1`` connected to ``P2``'s
table too (``connect_slicer``), and items chosen in it. Two fields: ``region``, a slicer on the
rows' field with North and South chosen; ``kind``, a slicer on a field on no axis with A chosen.
Each field gives two cases: ``built_<field>``, saved so (the Mac's input and xlcraft's base,
committed as ``windows/pivot_slicer_sheet_built_<field>.xlsx``), and ``menu_<field>``, then
``P1`` deleted through the ribbon (Home > Delete > Delete Sheet by key tips, Enter on the
confirmation), as a person deletes it: the object model's ``Worksheet.Delete`` stopped Excel on
both platforms for such a workbook (capture ``pivot_whole``'s ``sheet_p1``). On the Mac, each
Windows-built workbook has ``P1`` deleted by Edit > Sheet > Delete Sheet and Return. The record
lists ``pivot_whole``'s rows, each pivot table's hidden items by field, and ``P2``'s cells.
Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import zipfile
from pathlib import Path
from typing import Any

BASE = "pivot_slicer_sheet_base.xlsx"
FIELDS = {"region": ("Region", ["North", "South"]), "kind": ("Kind", ["A"])}
_MENU = {
    "op": "press_keys",
    "keys": [
        {"key": "alt"}, {"wait": 1}, "h", {"wait": 1}, "d", {"wait": 1}, "s", {"wait": 2},
        {"picture": "confirmation"}, {"key": "enter"}, {"wait": 3}, {"picture": "after"},
    ],
}  # fmt: skip


def _build(field: str, chosen: list[str]) -> list[dict[str, Any]]:
    return [
        {"op": "pivot_table", "source": "Data!A1:C13", "destination": "P1!A3", "name": "PT1",
         "rows": ["Region"], "values": [{"field": "Amount", "function": "sum"}]},
        {"op": "copy_sheet", "sheet": "P1", "after": "P1"},
        {"op": "rename_sheet", "sheet": "P1 (2)", "name": "P2"},
        {"op": "slicer", "pivot": "PT1", "field": field, "sheet": "P1"},
        {"op": "connect_slicer", "slicer": field, "sheet": "P2", "pivot": "PT1"},
        {"op": "slicer_select", "cache": f"Slicer_{field}", "selected": chosen},
    ]  # fmt: skip


def cases() -> dict[str, list[dict[str, Any]]]:
    out = {}
    for key, (field, chosen) in FIELDS.items():
        out[f"built_{key}"] = _build(field, chosen)
        out[f"menu_{key}"] = [
            *_build(field, chosen),
            {"op": "select_sheets", "sheets": ["P1"]},
            _MENU,
        ]
    return out


def base(path: Path) -> None:
    import xlcraft

    with xlcraft.new(now=dt.datetime(2026, 12, 17, 9, 0)) as book:
        book.rename_sheet("Sheet1", "Data")
        regions = ["North", "South", "East", "West"]
        book["Data"].set_values(
            "A1",
            [["Region", "Kind", "Amount"]]
            + [[regions[k % 4], "AB"[k % 3 % 2], 10 * (k + 1)] for k in range(12)],
        )
        book.create_sheet("P1")
        book.save(path)


def job(stamp: str) -> dict[str, Any]:
    from capture.chart_caches import _job

    made = _job(stamp, "pivot-slicer-sheet", BASE, cases())
    made["purpose"] = (
        "xlcraft pivot tables: a sheet deleted through the ribbon whose slicer, with items "
        "chosen, also filters a table on another sheet"
    )
    for book in made["workbooks"]:
        book["steps"][0]["repair"] = "refuse"
    return made


def mac() -> None:
    from capture.excel import BUILD, CONTAINER, ROOT, note_run
    from capture.keys_probe import osascript

    note_run("pivot_slicer_sheet")
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, list[str]] = {}
    menu = (
        'tell application "System Events" to tell process "Microsoft Excel" to click menu item '
        '"Delete Sheet" of menu 1 of menu item "Sheet" of menu "Edit" of menu bar item "Edit" '
        "of menu bar 1"
    )
    osascript('tell application "Microsoft Excel"\nset display alerts to false\nend tell')
    for key in FIELDS:
        source = ROOT / "tests" / "captures" / "windows" / f"pivot_slicer_sheet_built_{key}.xlsx"
        path = CONTAINER / f"pivot_slicer_sheet_{key}_mac.xlsx"
        shutil.copy(source, path)
        steps = [
            'tell application "Microsoft Excel"\nactivate\n'
            f'open workbook workbook file name "{path}" update links do not update links\n'
            "delay 2\nend tell",
            'tell application "Microsoft Excel" to activate object worksheet "P1" of '
            "active workbook",
            menu,
            "delay 2",
            'tell application "System Events" to key code 36',  # Return: the confirmation's Delete
            "delay 3",
            'tell application "Microsoft Excel" to get name of every worksheet of active workbook',
        ]
        for script in steps:
            r = osascript(script)
            log.setdefault(key, []).append(f"{r.returncode} {(r.stdout + r.stderr).strip()[:200]}")
        osascript(
            'tell application "Microsoft Excel"\nsave active workbook\n'
            "close active workbook saving no\nend tell"
        )
        shutil.copy(path, BUILD / path.name)
    osascript('tell application "Microsoft Excel"\nset display alerts to true\nend tell')
    (BUILD / "pivot_slicer_sheet_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:3000])


def rows(path: Path) -> list[str]:
    """``pivot_whole``'s rows, each pivot table's hidden items by field, and ``P2``'s cells."""
    import xlio

    from capture.pivot_whole import pivot_rows

    out = pivot_rows(path)
    with zipfile.ZipFile(path) as z:
        for part in sorted(n for n in z.namelist() if re.fullmatch(r"xl/pivotTables/\w+\.xml", n)):
            xml = z.read(part).decode()
            name = re.search(r'<pivotTableDefinition [^>]*name="([^"]*)"', xml)
            fields = re.findall(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", xml, re.S)
            hidden = [str(f.count('h="1"')) for f in fields]
            out.append(f"{part}\t{name[1] if name else ''}\thidden={','.join(hidden)}")
    with xlio.open(path) as book:
        names = [s.name for s in book]
        if "P2" in names:
            for c in book.sheet("P2").cells("A1:C12"):
                if c.value is not None:
                    out.append(f"P2\t{c.row},{c.column}\t{c.value!r}")
    return out


def record(platform: str, results: Path) -> Path:
    from capture.excel import ROOT, headed, mac_head

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {c: results / "artifacts" / f"{c}.xlsx" for c in cases()}
        head = (
            f"# capture/pivot_slicer_sheet.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        )
        target = folder / "windows" / "pivot_slicer_sheet.tsv"
    else:
        files = {f"menu_{k}": results / f"pivot_slicer_sheet_{k}_mac.xlsx" for k in FIELDS}
        head = mac_head(
            "pivot_slicer_sheet.py mac",
            results,
            "pivot_slicer_sheet",
            ", on the Windows-built inputs",
        )
        target = folder / "pivot_slicer_sheet_mac.tsv"
    lines = [head] + [
        f"{c}\t{line}" if path.exists() else f"{c}\tnot saved"
        for c, path in files.items() for line in (rows(path) if path.exists() else [""])
    ]  # fmt: skip
    target.write_text(headed("case\tpart\twhere\tvalues", lines), encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "job", "mac", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if args.action == "base":
        base(folder / BASE)
        print(folder / BASE)
    elif args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.paths[0]), job(stamp), [folder / BASE]))
    elif args.action == "mac":
        mac()
    else:
        print(record(args.paths[0], Path(args.paths[1])))


if __name__ == "__main__":
    main()
