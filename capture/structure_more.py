"""Structural edits Excel refuses or makes in its own way, on both platforms.

    uv run python -m capture.structure_more base PLATFORM   # the base, into tests/captures/
    uv run python -m capture.structure_more job DIR         # Windows job: every case
    uv run python -m capture.structure_more mac             # drive Excel for Mac:
                                                            # one saved copy per case, into
                                                            # capture/build/
    uv run python -m capture.structure_more record PLATFORM RESULTS

The base: sheets ``Data`` (values in A1:H6, a merge F1:G2), ``Other``, ``Gone``, ``Edge`` and
``Tab`` (a table ``Stock`` over A1:B5, header ``Name``/``Qty``). Each case (``CASES``) is made on
its own copy of the base, which is saved, so a case Excel makes without an error but without a
change shows in the file: shifts of cells that cut a merge or a table, deletions through a
table's header and of a whole table, sheet names, and the sheet Excel activates when the active
one is deleted (with hidden sheets around it). ``PIVOT`` (Windows only: the Mac has no cheap way
to make a pivot table here) adds a pivot table and tries rows through it and past it. Nothing
here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import tempfile
import zipfile
from pathlib import Path
from typing import Any

# (op, target, argument), as structure_accept's steps, plus ("hide", sheet) and ("view", sheet).
Step = tuple[str, str, str | None]
CASES: dict[str, list[Step]] = {
    "merge_cut_down": [("insert", "Data!G1:G1", "down")],
    "merge_cut_left": [("delete", "Data!F1:F1", "left")],
    "merge_whole_down": [("insert", "Data!F1:G2", "down")],
    "table_cut_down": [("insert", "Tab!A3:A3", "down")],
    "table_cut_right": [("insert", "Tab!A3:A3", "right")],
    "table_below_down": [("insert", "Tab!A7:B7", "down")],
    "table_delete_up": [("delete", "Tab!A3:A3", "up")],
    "table_delete_left": [("delete", "Tab!A3:A3", "left")],
    "table_rows_down": [("insert", "Tab!A3:B3", "down")],
    "table_partly_down": [("insert", "Tab!B3:C3", "down")],
    "table_partly_right": [("insert", "Tab!B3:C3", "right")],
    "table_header_rows": [("delete", "Tab!1:2", None)],
    "table_whole_rows": [("delete", "Tab!1:5", None)],
    "name_case_taken": [("rename", "Other", "DATA")],
    "name_own_case": [("rename", "Other", "OTHER")],
    "name_history_lower": [("rename", "Other", "history")],
    "name_backslash": [("rename", "Other", "a\\b")],
    "name_slash": [("rename", "Other", "a/b")],
    "name_question": [("rename", "Other", "a?b")],
    "name_star": [("rename", "Other", "a*b")],
    "name_open_bracket": [("rename", "Other", "a[b")],
    "name_close_bracket": [("rename", "Other", "a]b")],
    "name_ends_quote": [("rename", "Other", "x'")],
    "name_inner_quote": [("rename", "Other", "x'y")],
    "name_31": [("rename", "Other", "y" * 31)],
    "active_middle": [("view", "Other", None), ("delete_sheet", "Other", None)],
    "active_last": [("view", "Tab", None), ("delete_sheet", "Tab", None)],
    "active_hidden_next": [
        ("hide", "Gone", None),
        ("view", "Other", None),
        ("delete_sheet", "Other", None),
    ],
    "active_hidden_before_end": [
        ("hide", "Edge", None),
        ("view", "Tab", None),
        ("delete_sheet", "Tab", None),
    ],
}
PIVOT = {"source": "Data!A1:B6", "destination": "Other!C3", "name": "P1"}
PIVOT_STEPS: dict[str, Step] = {
    "pivot_rows_through": ("insert", "Other!5:5", None),
    "pivot_rows_past": ("insert", "Other!20:20", None),
    "pivot_columns_through": ("insert", "Other!D:D", None),
}
TABLE = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Stock" '
    'displayName="Stock" ref="A1:B5" totalsRowShown="0"><autoFilter ref="A1:B5"/>'
    '<tableColumns count="2"><tableColumn id="1" name="Name"/><tableColumn id="2" name="Qty"/>'
    '</tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" '
    'showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>'
)
_TABLE_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"
_TABLE_CONTENT = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"


def base(platform: str, path: Path) -> None:
    """The base: made by xlcraft for ``platform``, its table added through xlio's part layer."""
    import xlio.edit

    import xlcraft

    with tempfile.TemporaryDirectory() as folder:
        first = Path(folder) / "first.xlsx"
        with xlcraft.new(platform=platform) as book:  # type: ignore[arg-type]
            data = book["Sheet1"]
            book.rename_sheet("Sheet1", "Data")
            data.set("A1", "Item")
            data.set("B1", "Amount")
            for row in range(2, 7):
                data.set(f"A{row}", f"item {row - 1}")
                data.set(f"B{row}", row * 10)
                data.set(f"H{row}", row)
            data.set("F1", "merged")
            data.merge_cells("F1:G2")
            for name in ("Other", "Gone", "Edge"):
                book.create_sheet(name).set("A1", name)
            tab = book.create_sheet("Tab")
            tab.set("A1", "Name")
            tab.set("B1", "Qty")
            for row in range(2, 6):
                tab.set(f"A{row}", f"n{row}")
                tab.set(f"B{row}", row)
            tab.set("A8", "below")
            book.set_active_sheet("Data")
            book.save(first)
        with xlio.edit.open(first) as package:
            part = package.sheet("Tab").part
            table = package.free_name("xl/tables/table{}.xml")
            package.add(table, TABLE.encode(), _TABLE_CONTENT)
            rid = package.relate(part, table, _TABLE_TYPE)
            xml = package.read(part)
            xml = xml.replace(
                b"</worksheet>",
                f'<tableParts count="1"><tablePart r:id="{rid}"/></tableParts>'.encode()
                + b"</worksheet>",
            )
            package.set(part, xml)
            package.save(path)


def _job_step(step: Step) -> dict[str, Any]:
    op, target, _ = step
    if op == "hide":
        return {"op": "sheet_visibility", "sheet": target, "visibility": "hidden"}
    if op == "view":
        return {"op": "view", "sheet": target}
    from capture.structure_accept import _job_step as accept_step

    return accept_step(step)


def job(stamp: str) -> dict[str, Any]:
    close = {"op": "close", "save": False}
    books: list[dict[str, Any]] = [
        {"file": "structure_more_base.xlsx", "steps": [{"op": "open"},
         *[{**_job_step(s), "id": f"{name}_{i}"} for i, s in enumerate(steps)],
         {"op": "save_as", "name": f"{name}.xlsx", "format": "xlsx"}, close]}
        for name, steps in CASES.items()
    ]  # fmt: skip
    pivot = {"op": "pivot_table", **PIVOT, "rows": ["Item"],
             "values": [{"field": "Amount", "function": "sum"}]}  # fmt: skip
    saved = {"op": "save_as", "name": "pivot_base.xlsx", "format": "xlsx"}
    books.append(
        {"file": "structure_more_base.xlsx", "steps": [{"op": "open"}, pivot, saved, close]}
    )
    for name, step in PIVOT_STEPS.items():
        books.append({"file": "structure_more_base.xlsx", "steps": [{"op": "open"}, pivot,
                      {**_job_step(step), "id": name},
                      {"op": "save_as", "name": f"{name}.xlsx", "format": "xlsx"},
                      close]})  # fmt: skip
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-structure-more",
        "package": "xlcraft",
        "purpose": "xlcraft structural edits: merges, tables, pivots, sheet names, active sheet",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def _mac_lines(step: Step) -> list[str]:
    from capture.structure_accept import _mac_lines as accept_lines
    from capture.structure_accept import _ws

    op, target, _ = step
    if op == "hide":
        return [f"set visible of {_ws(target)} to sheet hidden"]
    if op == "view":
        return [f"activate object {_ws(target)}"]
    return accept_lines(step)


def mac() -> None:
    import shutil

    from capture.excel import BUILD, CONTAINER, ROOT
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / "structure_more_base_mac.xlsx"
    log: list[str] = []
    errors: dict[str, list[str]] = {}
    for name, steps in CASES.items():
        path = CONTAINER / f"more_{name}_mac.xlsx"
        shutil.copy(source, path)
        osascript('tell application "Microsoft Excel"\nactivate\nset display alerts to false\n'
                  f'open workbook workbook file name "{path}" update links do not update links\n'
                  "end tell")  # fmt: skip
        for step in steps:
            r = osascript('tell application "Microsoft Excel"\n' + "\n".join(_mac_lines(step))
                          + "\nend tell")  # fmt: skip
            log.append(f"{name} {step}: {r.returncode} {r.stderr.strip()[:200]}")
            if r.returncode != 0:
                errors.setdefault(name, []).append(r.stderr.strip()[:200])
        osascript('tell application "Microsoft Excel"\nsave active workbook\n'
                  "close active workbook saving no\n"
                  "set display alerts to true\nend tell")  # fmt: skip
        shutil.copy(path, BUILD / path.name)
    (BUILD / "structure_more_errors_mac.json").write_text(json.dumps(errors, indent=1) + "\n")
    (BUILD / "structure_more_mac_log.txt").write_text("\n".join(log) + "\n", encoding="utf-8")
    print("\n".join(log))


def state(path: Path, *, selection: bool = True) -> list[str]:
    """What these cases change: sheets, active tab, merges, tables, the cells of every sheet."""
    from capture.structure_accept import records

    with zipfile.ZipFile(path) as z:
        workbook = z.read("xl/workbook.xml").decode()
        tables = sorted(
            re.search(r'\bref="([^"]*)"', z.read(n).decode())[1]  # type: ignore[index]
            for n in z.namelist()
            if re.fullmatch(r"xl/tables/table\d+\.xml", n)
        )
        pivots = sorted(
            re.search(r'<location\b[^>]*?\bref="([^"]*)"', z.read(n).decode())[1]  # type: ignore[index]
            for n in z.namelist()
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)
        )
    names = re.findall(r'<sheet name="([^"]*)"[^>]*?(?:state="([^"]*)")?[^>]*/>', workbook)
    active = int(m[1]) if (m := re.search(r'activeTab="(\d+)"', workbook)) else 0
    out = [f"sheets {[n for n, _ in names]}", f"hidden {[n for n, s in names if s]}",
           f"active {names[active][0]}", f"tables {tables}", f"pivots {pivots}"]  # fmt: skip
    out += [
        line
        for line in records(path, selection=selection)
        if not line.startswith(("titles", "name "))
    ]
    return out


def edit_with_xlcraft(base_path: Path, platform: str, steps: list[Step], out: Path) -> str:
    """The case made by xlcraft: ``"made"`` (saved to ``out``) or the refusal's code."""
    import xlcraft
    from capture.structure_accept import _xlcraft_step

    with xlcraft.open(base_path, platform=platform) as book:  # type: ignore[arg-type]
        try:
            for op, target, arg in steps:
                if op == "hide":
                    book.set_sheet_visibility(target, "hidden")
                elif op == "view":
                    book.set_active_sheet(target)
                else:
                    _xlcraft_step(book, op, target, arg)
        except xlcraft.EditError as exc:
            return exc.code
        book.save(out)
    return "made"


def changes(before: list[str], after: list[str]) -> list[str]:
    """Lines a case added (``+``) and removed (``-``)."""
    return [f"+ {x}" for x in after if x not in before] + [
        f"- {x}" for x in before if x not in after
    ]


def record(platform: str, results: Path) -> Path:
    """Each case as Excel left it: refused (an error) or made, and whether the file changed."""
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        base_path = folder / "windows" / "structure_more_base.xlsx"
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        status = {
            s["id"].rsplit("_", 1)[0] if s["id"] not in PIVOT_STEPS else s["id"]: s["status"]
            for w in result["workbooks"] for s in w["steps"] if s.get("id")
        }  # fmt: skip
        refused = {k for k, v in status.items() if v == "refused"}
        files = results / "artifacts"
        build = result["environment"]["excel"]["build"]
        comment = (f"# capture/structure_more.py job {result['job_id']} (manifest_sha256 "
                   f"{result['manifest_sha256']}); Excel {build}")  # fmt: skip
        target = folder / "windows" / "structure_more.tsv"
        # the cases the job ran: cases added for the Mac later have no Windows workbook
        names = [n for n in CASES if n in status] + list(PIVOT_STEPS)
    else:
        base_path = folder / "structure_more_base_mac.xlsx"
        refused = set(json.loads((results / "structure_more_errors_mac.json").read_text()))
        files = results
        comment = "# capture/structure_more.py mac; Excel for Mac 16.115"
        target = folder / "structure_more_mac.tsv"
        names = list(CASES)
    before = state(base_path)
    lines = [comment]
    for name in names:
        path = files / (f"{name}.xlsx" if platform == "windows" else f"more_{name}_mac.xlsx")
        after = state(path)
        if name in PIVOT_STEPS:
            before = state(files / "pivot_base.xlsx")
        changed = "unchanged" if after == before else "changed"
        lines.append(f"{name}\t{'refused' if name in refused else 'made'}\t{changed}")
        lines += [f"{name}\t\t\t+ {line}" for line in after if line not in before]
        lines += [f"{name}\t\t\t- {line}" for line in before if line not in after]
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "job", "mac", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    if args.action == "base":
        platform = args.paths[0]
        folder = ROOT / "tests" / "captures" / ("windows" if platform == "windows" else "")
        name = (
            "structure_more_base.xlsx" if platform == "windows" else "structure_more_base_mac.xlsx"
        )
        base(platform, folder / name)
        print(folder / name)
    elif args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        base_path = ROOT / "tests" / "captures" / "windows" / "structure_more_base.xlsx"
        print(write_job(Path(args.paths[0]), job(stamp), [base_path]))
    elif args.action == "mac":
        mac()
    else:
        print(record(args.paths[0], Path(args.paths[1])))


if __name__ == "__main__":
    main()
