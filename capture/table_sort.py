"""What Excel writes when it sorts inside a table: ``table_sort``.

    uv run python -m capture.table_sort job OUT_DIR       # the Windows job's folder
    uv run python -m capture.table_sort record RESULTS    # windows/table_sort.tsv
    uv run python -m capture.table_sort mac               # Excel for Mac: drives it
    uv run python -m capture.table_sort mac-record BUILD  # table_sort_mac.tsv
    uv run python -m capture.table_sort mac-person        # Excel for Mac, its Data menu: drives it
    uv run python -m capture.table_sort mac-person-record BUILD  # table_sort_person_mac.tsv
    uv run python -m capture.table_sort mac-dialog        # Excel for Mac, Data > Sort...: drives it
    uv run python -m capture.table_sort mac-dialog-record BUILD  # table_sort_dialog_mac.tsv
    uv run python -m capture.table_sort mac-listsort      # Excel for Mac, a table's sort: drives it
    uv run python -m capture.table_sort mac-listsort-record BUILD  # table_sort_list_mac.tsv

Excel is driven only by the job and the ``mac`` action. A workbook built with openpyxl, one sheet
per case, each with the table ``T_<case>`` over A1:C7 (``Name``, ``Qty``, ``Grade``). Each case
sorts inside the table: through the object model (Windows: the job format's ``sort``,
``Worksheet.Sort``; the Mac: AppleScript's ``sort``) over the whole table with its header, over its
data rows, over some of its columns, or by two keys; on Windows also by a person's keys from a cell
of the table, Data > Sort A to Z (Alt A S A), or the table's own filter button on the header
(Alt+Down, then Sort Smallest to Largest); on the Mac, ``mac-person``, a person's sort from the Data
menu (System Events) with B3 of ``keys_az``'s table selected; ``mac-dialog``, Data > Sort... from
the same cell, the dialog's texts read and its defaults accepted with Return; ``mac-listsort``,
the table's own sort object through AppleScript (a sort field keyed on the ``Qty`` column from
its header down, ascending, applied), as the object model sorts a table. Recorded per
case: the table's part whole (its ``autoFilter`` and ``sortState``), the sheet's own
``sortState``, and the rows after the sort.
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
    ["e", 40, "z"],
    ["f", 15, "w"],
]
# case -> ("om", range, keys: (cell, descending), header) or ("keys", cell selected, keys)
CASES: dict[str, tuple[Any, ...]] = {
    "whole": ("om", "A1:C7", [("B1", False)], True),
    "data": ("om", "A2:C7", [("B2", True)], False),
    "columns": ("om", "A2:B7", [("B2", False)], False),
    "two_keys": ("om", "A1:C7", [("C1", False), ("B1", True)], True),
    "keys_az": ("keys", "B3", ["alt", "a", "s", "a"]),
    "button": ("keys", "B1", ["alt_down", "s"]),
}
WINDOWS_ONLY = {"keys_az", "button"}


def base(path: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.worksheet.table import Table

    wb = Workbook()
    wb.remove(wb.active)
    for name in CASES:
        ws = wb.create_sheet(name)
        for r, row in enumerate(ROWS, start=1):
            for c, value in enumerate(row, start=1):
                ws.cell(r, c, value)
        ws.add_table(Table(displayName=f"T_{name}", ref="A1:C7"))
    wb.save(path)


def _press(keys: list[str]) -> list[Any]:
    out: list[Any] = []
    for key in keys:
        if key == "alt":
            out.append({"key": "alt"})
        elif key == "alt_down":
            out.append({"chord": ["alt", "down"]})
        else:
            out.append(key)
        out.append({"wait": 1})
    return [*out, {"wait": 1}]


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-table-sort"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    base(out / "files" / "table_sort.xlsx")
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for name, case in CASES.items():
        if case[0] == "keys":
            _, cell, keys = case
            steps.append({"op": "press_keys", "id": name, "sheet": name,
                          "select": f"{name}!{cell}", "keys": _press(keys)})  # fmt: skip
            continue
        _, ref, given, header = case
        sort_keys = [
            {"key": cell, "order": "descending" if d else "ascending"} for cell, d in given
        ]
        steps.append({"op": "sort", "id": name, "range": f"{name}!{ref}", "keys": sort_keys,
                      "header": "yes" if header else "no"})  # fmt: skip
    steps += [
        {"op": "save_as", "name": "table_sort.win.xlsx", "format": "xlsx"},
        {"op": "close", "save": False},
    ]
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft sort: what Excel writes sorting inside a table",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"file": "table_sort.xlsx", "steps": steps}],
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def _targets(rels: str) -> dict[str, str]:
    out = {}
    for element in re.findall(r"<Relationship\b[^>]*>", rels):  # attributes in any order
        rid = re.search(r'\bId="([^"]+)"', element)
        target = re.search(r'\bTarget="([^"]+)"', element)
        if rid and target:
            out[rid[1]] = target[1]
    return out


def states(path: Path) -> dict[str, list[str]]:
    """Each sheet's table part, its own ``sortState`` and the rows."""
    import posixpath

    import xlio

    out: dict[str, list[str]] = {}
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        book = z.read("xl/workbook.xml").decode()
        targets = _targets(z.read("xl/_rels/workbook.xml.rels").decode())
        parts = {}
        for name, rid in re.findall(r'<sheet name="([^"]+)"[^>]*?r:id="([^"]+)"', book):
            part = posixpath.normpath(posixpath.join("xl", targets[rid].removeprefix("/xl/")))
            folder, file = posixpath.split(part)
            rels = f"{folder}/_rels/{file}.rels"
            sheet_rels = _targets(z.read(rels).decode()) if rels in names else {}
            found = [  # a target absolute (from the package's root) or relative
                t.lstrip("/")
                if t.startswith("/")
                else posixpath.normpath(posixpath.join(folder, t))
                for t in sheet_rels.values()
            ]
            tables = [z.read(t).decode() for t in found if "/tables/" in t]
            parts[name] = (z.read(part).decode(), tables)
    with xlio.open(path) as wb:
        for name, (xml, tables) in parts.items():
            lines = []
            for t in tables:
                text = re.sub(r"<\?xml[^>]*\?>\s*", "", t)
                lines.append("table\t" + re.sub(r"\s*\n\s*", "", text))
            m = re.search(r"<sortState\b.*?</sortState>|<sortState\b[^>]*/>", xml, re.S)
            lines.append(f"sheet sortState\t{m[0] if m else 'absent'}")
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
        f"# capture/table_sort.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    statuses = {
        s["id"]: str(s.get("status")) for s in result["workbooks"][0]["steps"] if s.get("id")
    }
    for name, found in states(results / "artifacts" / "table_sort.win.xlsx").items():
        lines.append(f"{name}\tstatus\t{statuses.get(name, 'absent')}")
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / "table_sort.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Sort each sheet in Excel for Mac through AppleScript; the copy into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    src, dst = CONTAINER / "table_sort.xlsx", CONTAINER / "table_sort.mac.xlsx"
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
        _, ref, given, header = case
        ws = f'worksheet "{name}" of {book}'
        parts = [f'sort (range "{ref}" of {ws})']
        for k, (cell, descending) in enumerate(given, start=1):
            order = "sort descending" if descending else "sort ascending"
            parts.append(f'key{k} (range "{cell}" of {ws}) order{k} {order}')
        parts.append(f"header {'header yes' if header else 'header no'}")
        parts.append("order custom 1 match case false orientation sort columns")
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
    (BUILD / "table_sort_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "table_sort_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/table_sort.py mac; Excel for Mac {log['excel']}, AppleScript's sort; run "
        f"{log['steps'].get('run', 'absent')}"
    ]
    saved = build / "table_sort.mac.xlsx"
    for name, found in (states(saved) if saved.exists() else {}).items():
        if name in WINDOWS_ONLY:
            continue
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "table_sort_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac_person() -> None:
    """A person's Sort A to Z from the Data menu in Excel for Mac, B3 of a table selected."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    src, dst = CONTAINER / "table_sort.xlsx", CONTAINER / "table_sort.person.mac.xlsx"
    src.unlink(missing_ok=True)
    dst.unlink(missing_ok=True)
    base(src)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}
    book = f'workbook "{src.name}"'

    def run(label: str, script: str) -> None:
        r = osascript(script)
        log["steps"][label] = f"{r.returncode} {(r.stdout + r.stderr).strip()[:600]}".strip()

    run("open", 'tell application "Microsoft Excel"\nactivate\nset display alerts to false\n'
        f'open workbook workbook file name "{src}" update links do not update links\n'
        f'activate object worksheet "keys_az" of {book}\n'
        f'select range "B3" of worksheet "keys_az" of {book}\nend tell\ndelay 1')  # fmt: skip
    excel = 'tell application "System Events" to tell process "Microsoft Excel" to '
    run("menu items", excel + 'get name of every menu item of menu "Data" of menu bar 1')
    for item in ("Sort A to Z", "Sort Ascending", "Sort Smallest to Largest"):
        run(f"click {item}",
            excel + f'click menu item "{item}" of menu "Data" of menu bar 1\ndelay 1')  # fmt: skip
        if log["steps"][f"click {item}"].startswith("0"):
            break
    run("save", 'tell application "Microsoft Excel"\n'
        f'save workbook as {book} filename "{dst}" file format workbook normal file format\n'
        f'close workbook "{dst.name}" saving no\nset display alerts to true\nend tell')  # fmt: skip
    if dst.exists():
        shutil.copy(dst, BUILD / dst.name)
    (BUILD / "table_sort_person_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_dialog() -> None:
    """A person's Data > Sort... in Excel for Mac, B3 of a table selected, the defaults taken."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    src, dst = CONTAINER / "table_sort.xlsx", CONTAINER / "table_sort.dialog.mac.xlsx"
    src.unlink(missing_ok=True)
    dst.unlink(missing_ok=True)
    base(src)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}
    book = f'workbook "{src.name}"'

    def run(label: str, script: str) -> None:
        r = osascript(script)
        log["steps"][label] = f"{r.returncode} {(r.stdout + r.stderr).strip()[:900]}".strip()

    run("open", 'tell application "Microsoft Excel"\nactivate\nset display alerts to false\n'
        f'open workbook workbook file name "{src}" update links do not update links\n'
        f'activate object worksheet "keys_az" of {book}\n'
        f'select range "B3" of worksheet "keys_az" of {book}\nend tell\ndelay 1')  # fmt: skip
    excel = 'tell application "System Events" to tell process "Microsoft Excel" to '
    run("click Sort...", excel + 'click menu item "Sort..." of menu "Data" of menu bar 1\n'
        "delay 2")  # fmt: skip
    run("dialog", excel + "get {name, value} of every UI element of every UI element of "
        "front window")  # fmt: skip
    run("return", excel + "keystroke return\ndelay 2")
    run("save", 'tell application "Microsoft Excel"\n'
        f'save workbook as {book} filename "{dst}" file format workbook normal file format\n'
        f'close workbook "{dst.name}" saving no\nset display alerts to true\nend tell')  # fmt: skip
    if dst.exists():
        shutil.copy(dst, BUILD / dst.name)
    (BUILD / "table_sort_dialog_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_listsort() -> None:
    """The table's own sort object in Excel for Mac: a key on its Qty column, applied."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    src, dst = CONTAINER / "table_sort.xlsx", CONTAINER / "table_sort.list.mac.xlsx"
    src.unlink(missing_ok=True)
    dst.unlink(missing_ok=True)
    base(src)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}
    book = f'workbook "{src.name}"'
    sheet = f'worksheet "keys_az" of {book}'
    table = f'list object "T_keys_az" of {sheet}'

    def run(label: str, *lines: str) -> None:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log["steps"][label] = f"{r.returncode} {(r.stdout + r.stderr).strip()[:600]}".strip()

    run("open", "activate", "set display alerts to false",
        f'open workbook workbook file name "{src}" update links do not update links')  # fmt: skip
    run("clear", f"clear sortfieldset (sortfieldset of sort object of {table})")
    run("add", f"add sortfield (sortfieldset of sort object of {table}) key "
        f'(range "B1:B7" of {sheet}) sorton sort on cell value order sort ascending')  # fmt: skip
    run("header", f"set sort header of sort object of {table} to header yes")
    run("apply", f"apply sort (sort object of {table})")
    run("save", f'save workbook as {book} filename "{dst}" file format workbook normal file '
        "format", f'close workbook "{dst.name}" saving no',
        "set display alerts to true")  # fmt: skip
    if dst.exists():
        shutil.copy(dst, BUILD / dst.name)
    (BUILD / "table_sort_list_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_listsort_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "table_sort_list_mac.json").read_text(encoding="utf-8"))
    failed = [k for k, v in log["steps"].items() if not v.startswith("0")]
    lines = [f"# capture/table_sort.py mac-listsort; Excel for Mac {log['excel']}, the table's "
             "sort object through AppleScript (key B1:B7 ascending, header yes, applied); steps "
             f"failed: {', '.join(failed) or 'none'}"]  # fmt: skip
    saved = build / "table_sort.list.mac.xlsx"
    found = states(saved)["keys_az"] if saved.exists() else ["absent"]
    lines += [f"keys_az\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "table_sort_list_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac_dialog_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "table_sort_dialog_mac.json").read_text(encoding="utf-8"))
    failed = [k for k, v in log["steps"].items() if not v.startswith("0")]
    lines = [f"# capture/table_sort.py mac-dialog; Excel for Mac {log['excel']}, Data > Sort... "
             "through System Events, B3 of the table selected, the dialog's defaults taken with "
             f"Return; steps failed: {', '.join(failed) or 'none'}"]  # fmt: skip
    saved = build / "table_sort.dialog.mac.xlsx"
    found = states(saved)["keys_az"] if saved.exists() else ["absent"]
    lines += [f"keys_az\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "table_sort_dialog_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac_person_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "table_sort_person_mac.json").read_text(encoding="utf-8"))
    clicked = next((k for k, v in log["steps"].items() if k.startswith("click") and
                    v.startswith("0")), "no menu item")  # fmt: skip
    lines = [f"# capture/table_sort.py mac-person; Excel for Mac {log['excel']}, the Data menu "
             f"through System Events ({clicked}), B3 of the table selected"]  # fmt: skip
    saved = build / "table_sort.person.mac.xlsx"
    found = states(saved)["keys_az"] if saved.exists() else ["absent"]
    lines += [f"keys_az\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "table_sort_person_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "action",
        choices=["job", "record", "mac", "mac-record", "mac-person", "mac-person-record",
                 "mac-dialog", "mac-dialog-record", "mac-listsort", "mac-listsort-record"],
    )  # fmt: skip
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "job":
        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(job(Path(args.path), stamp))
    elif args.action == "mac":
        mac()
    elif args.action == "mac-record":
        print(mac_record(Path(args.path)))
    elif args.action == "mac-person":
        mac_person()
    elif args.action == "mac-listsort":
        mac_listsort()
    elif args.action == "mac-listsort-record":
        print(mac_listsort_record(Path(args.path)))
    elif args.action == "mac-dialog":
        mac_dialog()
    elif args.action == "mac-dialog-record":
        print(mac_dialog_record(Path(args.path)))
    elif args.action == "mac-person-record":
        print(mac_person_record(Path(args.path)))
    else:
        print(record(Path(args.path)))


if __name__ == "__main__":
    main()
