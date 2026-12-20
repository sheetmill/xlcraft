"""Chart sheets renamed and deleted, and the worksheets they read, on both platforms.

    uv run python -m capture.chart_sheets base           # the two bases, into tests/captures/
    uv run python -m capture.chart_sheets job DIR        # Windows job: every case
    uv run python -m capture.chart_sheets mac            # drive Excel for Mac
    uv run python -m capture.chart_sheets record PLATFORM RESULTS

The base (built with xlcraft): the sheets ``Data``, ``CS`` (a chart sheet reading ``Data``),
``Other`` (with a chart reading ``Data``, a name of its own, a print area and a formula reading
``Data``) and ``CS2`` (a chart sheet reading ``Other``, the last). The second base holds ``Data``
and ``CS`` alone. A chart sheet is renamed and deleted as a person does it: on Windows, Ctrl+Page
Down goes to its tab, then Home > Format > Rename Sheet and Home > Delete > Delete Sheet by their
key tips; on the Mac, Format > Sheet > Rename and Edit > Sheet > Delete Sheet, and the object model
too (the ``om_`` cases), which can delete a sheet that is not the active one. The worksheets are
renamed and deleted by the object model, as in ``capture/chart_structure.py``. The record lists the
workbook's sheets, its active one, its names, each sheet's part, selection, drawings and
formulas, and the chart parts as ``capture.chart_read`` reads them. Nothing here drives Excel
unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

BASE = "chart_sheets_base.xlsx"
ONLY = "chart_sheets_only_base.xlsx"
NEW = "Sales chart"
# case: (base, (edit, sheet, new name), by a person's route)
CASES: dict[str, tuple[str, tuple[str, str, str], bool]] = {
    "none": (BASE, ("none", "", ""), False),
    "rename_chart": (BASE, ("rename", "CS", NEW), True),
    "rename_chart_case": (BASE, ("rename", "CS", "cs"), True),
    "delete_chart": (BASE, ("delete", "CS", ""), True),
    "delete_chart_last": (BASE, ("delete", "CS2", ""), True),
    "rename_data": (BASE, ("rename", "Data", "Data S"), False),
    "delete_data": (BASE, ("delete", "Data", ""), False),
    "delete_other": (BASE, ("delete", "Other", ""), False),
    "delete_only_worksheet": (ONLY, ("delete", "Data", ""), False),
    "delete_only_chart": (ONLY, ("delete", "CS", ""), True),
}
MAC: dict[str, tuple[str, tuple[str, str, str], bool]] = {
    **CASES,
    **{f"om_{c}": (b, e, False) for c, (b, e, ui) in CASES.items() if ui},
}
_PLACES = {"Data": 0, "CS": 1, "Other": 2, "CS2": 3}


def base(path: Path, *, only: bool) -> None:
    import xlcraft

    with xlcraft.new(now=dt.datetime(2026, 12, 20, 9, 0)) as book:
        book.rename_sheet("Sheet1", "Data")
        rows = [["Region", "Q1", "Q2"], ["North", 1, 5], ["South", 2, 6], ["East", 3, 7]]
        book["Data"].set_values("A1", rows)
        book.add_chart_sheet("CS", "column", "Data!A1:C4", after="Data")
        if not only:
            other = book.create_sheet("Other", after="CS")
            other.set_values("A1", [["Item", "Count"], ["a", 8], ["b", 9]])
            other.set_formula("D1", "=SUM(Data!B2:B4)")
            other.set_print_area("A1:B3")
            other.add_chart("F2", "line", "Data!A1:B4")
            book.define_name("Counts", "=Other!$B$2:$B$3", scope="Other")
            book.add_chart_sheet("CS2", "column", "Other!A1:B3", after="Other")
        book.set_active_sheet("Data")
        book.save(path)


def job(stamp: str) -> dict[str, Any]:
    from capture.chart_caches import _job

    wait = {"wait": 1}
    made: dict[str, Any] | None = None
    for source in (BASE, ONLY):
        steps: dict[str, list[dict[str, Any]]] = {}
        for case, (held, (edit, sheet, new), person) in CASES.items():
            if held != source:
                continue
            if edit == "none":
                steps[case] = []
            elif person:
                go = [{"chord": ["ctrl", "page_down"]}, wait] * _PLACES[sheet]
                keys = (
                    [{"key": "alt"}, wait, "h", wait, "o", wait, "r", wait, new, wait,
                     {"key": "enter"}, wait]
                    if edit == "rename"
                    else [{"key": "alt"}, wait, "h", wait, "d", wait, "s", {"wait": 2},
                          {"picture": "asked"}]
                )  # fmt: skip
                steps[case] = [
                    {
                        "op": "press_keys",
                        "sheet": "Data",
                        "select": "A6",
                        "keys": [*go, {"picture": "at"}, *keys, {"picture": "after"}],
                    }
                ]
            else:
                given = {"op": f"{edit}_sheet", "sheet": sheet}
                steps[case] = [{**given, "name": new} if edit == "rename" else given]
        one = _job(stamp, "chart-sheets", source, steps)
        if made is None:
            made = one
        else:
            made["workbooks"] += one["workbooks"]
    assert made is not None
    made["purpose"] = "xlcraft charts: chart sheets renamed and deleted, and the sheets they read"
    return made


def mac() -> None:
    from capture.excel import BUILD, CONTAINER, ROOT, note_run
    from capture.keys_probe import osascript

    note_run("chart_sheets")
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    excel = 'tell application "Microsoft Excel"'
    log: dict[str, list[str]] = {}

    def run(case: str, script: str) -> None:
        r = osascript(script)
        log.setdefault(case, []).append(f"{r.returncode} {(r.stdout + r.stderr).strip()[:200]}")

    for case, (source, (edit, sheet, new), person) in MAC.items():
        path = CONTAINER / f"chart_sheets_{case}_mac.xlsx"
        shutil.copy(ROOT / "tests" / "captures" / source, path)
        run(case, f"{excel}\nset display alerts to false\nactivate\n"
                  f'open workbook workbook file name "{path}" update links do not update links\n'
                  "delay 1\nend tell")  # fmt: skip
        of = f'sheet "{sheet}" of active workbook'
        if edit != "none" and person:
            menu, item = ("Format", "Rename") if edit == "rename" else ("Edit", "Delete Sheet")
            run(case, f"{excel} to activate object {of}\ndelay 1")
            run(case, 'tell application "System Events" to tell process "Microsoft Excel" to click '
                      f'menu item "{item}" of menu 1 of menu item "Sheet" of menu "{menu}" of menu '
                      f'bar item "{menu}" of menu bar 1\ndelay 1')  # fmt: skip
            if edit == "rename":
                run(case, f'tell application "System Events"\nkeystroke "{new}"\nkey code 36\n'
                          "end tell\ndelay 1")  # fmt: skip
        elif edit == "rename":
            run(case, f'{excel} to set name of {of} to "{new}"')
        elif edit == "delete":
            run(case, f"{excel} to delete {of}")
        run(case, f"{excel} to get name of every sheet of active workbook")
        osascript(
            f"{excel}\nsave active workbook\nclose active workbook saving no\n"
            "set display alerts to true\nend tell"
        )
        shutil.copy(path, BUILD / path.name)
    (BUILD / "chart_sheets_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:6000])


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def book_rows(path: Path) -> list[str]:
    """The workbook's sheets, active sheet, names, and each sheet's parts and formulas."""
    out = []
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())

        def related(part: str) -> dict[str, tuple[str, str]]:
            folder, _, file = part.rpartition("/")
            rels = f"{folder}/_rels/{file}.rels"
            if rels not in names:
                return {}
            found = {}
            for r in ET.fromstring(z.read(rels)):
                target = r.get("Target", "")
                at = target.lstrip("/") if target.startswith("/") else _joined(folder, target)
                found[r.get("Id", "")] = (r.get("Type", "").rsplit("/", 1)[-1], at)
            return found

        book, held = ET.fromstring(z.read("xl/workbook.xml")), related("xl/workbook.xml")
        for e in book.iter():
            tag = _local(e.tag)
            if tag == "workbookView":
                out.append(f"book\tview\tactiveTab={e.get('activeTab')}\t{e.get('firstSheet')}")
            elif tag == "definedName":
                out.append(f"book\tname\t{e.get('name')}\t{e.get('localSheetId')}\t{e.text}")
            elif tag == "sheet":
                rid = next(v for k, v in e.attrib.items() if _local(k) == "id")
                kind, part = held[rid]
                state = e.get("state")
                out.append(f"book\tsheet\t{e.get('name')}\t{e.get('sheetId')}\t{state}\t{kind}")
                text = z.read(part).decode()
                selected = 'tabSelected="1"' in text
                drawn = sorted(k for k, _ in related(part).values())
                out.append(f"sheet\t{e.get('name')}\tselected={selected}\t{' '.join(drawn)}")
                for at, formula in re.findall(r'<c r="(\w+)"[^>]*><f[^>]*>([^<]*)</f>', text):
                    out.append(f"sheet\t{e.get('name')}\t{at}\t{formula}")
        kinds = ("xl/charts/", "xl/drawings/", "xl/chartsheets/", "xl/worksheets/")
        for kind in kinds:
            count = sum(n.startswith(kind) and "/_rels/" not in n for n in names)
            out.append(f"parts\t{kind}\t{count}")
        if "docProps/app.xml" in names:
            titles = [t.text or "" for t in ET.fromstring(z.read("docProps/app.xml")).iter()
                      if _local(t.tag) in ("lpstr", "i4")]  # fmt: skip
            out.append("app\ttitles\t" + "|".join(titles))
    return out


def _joined(folder: str, target: str) -> str:
    parts = folder.split("/")
    for piece in target.split("/"):
        if piece == "..":
            parts.pop()
        else:
            parts.append(piece)
    return "/".join(parts)


def rows(path: Path) -> list[str]:
    from capture.chart_read import rows as chart_rows

    return book_rows(path) + [f"chart\t{line}" for line in chart_rows(path)]


def record(platform: str, results: Path) -> Path:
    from capture.excel import ROOT, headed, mac_head

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {c: results / "artifacts" / f"{c}.xlsx" for c in CASES}
        head = (
            f"# capture/chart_sheets.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        )
        target = folder / "windows" / "chart_sheets.tsv"
    else:
        files = {c: results / f"chart_sheets_{c}_mac.xlsx" for c in MAC}
        head = mac_head("chart_sheets.py mac", results, "chart_sheets")
        target = folder / "chart_sheets_mac.tsv"
    lines = [head] + [
        f"{c}\t{line}" for c, path in files.items()
        for line in (rows(path) if path.exists() else ["not saved"])
    ]  # fmt: skip
    target.write_text(headed("case\tof\tvalues", lines), encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "job", "mac", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if args.action == "base":
        for name in (BASE, ONLY):
            base(folder / name, only=name == ONLY)
            print(folder / name)
    elif args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.paths[0]), job(stamp), [folder / BASE, folder / ONLY]))
    elif args.action == "mac":
        mac()
    else:
        print(record(args.paths[0], Path(args.paths[1])))


if __name__ == "__main__":
    main()
