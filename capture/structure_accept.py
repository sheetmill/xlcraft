"""Acceptance for structural edits: Excel's against xlcraft's, on both platforms.

    uv run python -m capture.structure_accept base PLATFORM   # the base, into tests/captures/
    uv run python -m capture.structure_accept job DIR         # Windows job: every sequence
    uv run python -m capture.structure_accept mac             # drive Excel for Mac:
                                                              # one copy per sequence and the
                                                              # refusals, into capture/build/
    uv run python -m capture.structure_accept compare EXCEL OURS
    uv run python -m capture.structure_accept record windows RESULTS  # tests/captures/windows/
                                                              # structure.tsv from a job's
                                                              # results (result.json, artifacts/)
    uv run python -m capture.structure_accept record mac BUILD  # structure_mac.tsv from the
                                                              # ``mac`` action's capture/build/

The base (``base``, made once per platform with xlcraft and committed): sheets ``Data`` (values,
formulas reading their own rows, ``ROW()``, another sheet, a legacy array in D20:D22, a merge,
a column and a row sized by hand, a wrapped text in E1 and fitted columns H and I), ``Other``
(formulas reading ``Data`` and ``Gone``, a sheet-level name), ``Gone`` and ``Edge`` (a value in
the last row); a workbook name over ``Data``. Each sequence (``SEQUENCES``) is made on its own
copy of the base and saved; ``REFUSALS`` are tried on one more copy, each recorded as made or
refused. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import zipfile
from pathlib import Path
from typing import Any

# (op, target, argument): insert/delete a range (whole rows or columns, or cells with a shift),
# rename a sheet, delete a sheet, set a cell, fit columns.
Step = tuple[str, str, str | None]
SEQUENCES: dict[str, list[Step]] = {
    "rows": [("insert", "Data!3:4", None), ("delete", "Data!8:8", None)],
    "columns": [("insert", "Data!B:B", None), ("delete", "Data!D:E", None)],
    "cells": [("insert", "Data!A2:A3", "down"), ("delete", "Data!C1:C2", "left")],
    "rename": [("rename", "Other", "Other sheet")],
    "delete_sheet": [("delete_sheet", "Gone", None)],
    "fit_rows": [("insert", "Data!1:2", None), ("fit", "Data!E:E", None)],
    "fit_columns": [("delete", "Data!H:H", None), ("fit", "Data!H:H", None)],
    "recalc": [("set", "Data!A5", "50"), ("insert", "Data!1:1", None)],
}
REFUSALS: list[Step] = [
    ("insert", "Data!21:21", None),
    ("insert", "Edge!5:5", None),
    ("delete", "Data!D21:D21", "up"),
    ("rename", "Other", "a:b"),
    ("rename", "Other", "History"),
    ("rename", "Other", "x" * 32),
    ("rename", "Other", "gone"),
    ("rename", "Other", "'quoted"),
]
LONG = "a long text that wraps over several lines in this column"


def base(platform: str, path: Path) -> None:
    """The base workbook, as xlcraft makes it for ``platform``."""
    import xlcraft

    with xlcraft.new(platform=platform) as book:  # type: ignore[arg-type]
        data = book["Sheet1"]
        book.rename_sheet("Sheet1", "Data")
        for row in range(1, 11):
            data.set(f"A{row}", row)
        data.set_formula("B1", "=SUM(A1:A10)")
        data.set_formula("B2", "=A5*2")
        data.set_formula("B3", "=ROW()")
        data.set_formula("B4", "=Other!A1+1")
        data.set_formula("B6", "=COLUMN()")
        for row, text in ((1, "one"), (2, "two"), (3, "three")):
            data.set(f"C{row}", text)
        data.set_array_formula("D20:D22", "=A1:A3*2")
        data.merge_cells("F1:G2")
        data.set_column_width("C", 15)
        data.set_row_height(2, 25)
        data.set("E1", LONG)
        data.set_column_width("E", 10)
        data.format("E1", alignment=xlcraft.Alignment(wrap_text=True))
        data.set("H1", "a wider text in H")
        data.set("I1", "short")
        data.autofit_columns("H:I")
        other = book.create_sheet("Other")
        other.set("A1", 7)
        other.set_formula("A2", "=Data!A10+1")
        other.set_formula("A3", "=SUM(Data!A:A)")
        other.set_formula("A4", "=Gone!A1*2")
        other.set_formula("A5", "=SUM(Data!A1:A3)")
        book.create_sheet("Gone").set("A1", 5)
        book.create_sheet("Edge").set("A1048576", 1)
        book.define_name("Rate", "=Data!$A$1:$A$10")
        book.define_name("Local", "=Other!$A$1", scope="Other")
        book.set_active_sheet("Data")
        book.save(path)


def _job_step(step: Step) -> dict[str, Any]:
    op, target, arg = step
    if op in ("insert", "delete"):
        out: dict[str, Any] = {"op": op, "range": target}
        if arg is not None:
            out["shift"] = arg
        return out
    if op == "rename":
        return {"op": "rename_sheet", "sheet": target, "name": arg}
    if op == "delete_sheet":
        return {"op": "delete_sheet", "sheet": target}
    if op == "set":
        return {"op": "set_text", "range": target, "text": [[arg]]}
    return {"op": "autofit", "columns": target}


def job(stamp: str) -> dict[str, Any]:
    close = {"op": "close", "save": False}
    books = [
        {"file": "structure_base.xlsx", "steps": [{"op": "open"}, *map(_job_step, steps),
         {"op": "save_as", "name": f"{name}.xlsx", "format": "xlsx"}, close]}
        for name, steps in SEQUENCES.items()
    ]  # fmt: skip
    refusals = [{**_job_step(step), "id": f"refusal_{i}"} for i, step in enumerate(REFUSALS)]
    books.append({"file": "structure_base.xlsx", "steps": [{"op": "open"}, *refusals,
                  {"op": "close", "save": False}]})  # fmt: skip
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-structure",
        "package": "xlcraft",
        "purpose": "xlcraft acceptance: rows, columns, cells, sheets renamed and deleted",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def _ws(sheet: str) -> str:
    return f'worksheet "{sheet}" of active workbook'


def _mac_lines(step: Step) -> list[str]:
    op, target, arg = step
    if op in ("insert", "delete"):
        sheet, ref = target.split("!")
        first = ref.partition(":")[0]
        if arg is None:  # whole rows or columns
            rows = first.isdigit()
            arg = ("down" if rows else "right") if op == "insert" else ("up" if rows else "left")
        shift = {"down": "shift down", "right": "shift to right", "up": "shift up",
                 "left": "shift to left"}[arg]  # fmt: skip
        verb = "insert into range" if op == "insert" else "delete range"
        return [f'{verb} (range "{ref}" of {_ws(sheet)}) shift {shift}']
    if op == "rename":
        quoted = (arg or "").replace("\\", "\\\\").replace('"', '\\"')
        return [f'set name of {_ws(target)} to "{quoted}"']
    if op == "delete_sheet":
        return [f"delete {_ws(target)}"]
    sheet, ref = target.split("!")
    if op == "set":
        return [f'set value of range "{ref}" of {_ws(sheet)} to {arg}']
    return [f'autofit columns of range "{ref}" of {_ws(sheet)}']


def mac() -> None:
    import shutil

    from capture.excel import BUILD, CONTAINER, ROOT
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / "structure_base_mac.xlsx"
    log: list[str] = []

    def tell(*lines: str) -> bool:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log.append(
            f"{lines[0][:100]!r}: {r.returncode} {r.stderr.strip()[:200]} {r.stdout.strip()}"
        )
        return r.returncode == 0

    def opened(name: str) -> Path:
        path = CONTAINER / f"structure_{name}_mac.xlsx"
        shutil.copy(source, path)
        tell("activate", "set display alerts to false",
             f'open workbook workbook file name "{path}" '
             "update links do not update links")  # fmt: skip
        return path

    for name, steps in SEQUENCES.items():
        path = opened(name)
        for step in steps:
            for line in _mac_lines(step):
                tell(line)
        tell("save active workbook", "close active workbook saving no")
        shutil.copy(path, BUILD / path.name)
    opened("refusals")
    results = []
    for step in REFUSALS:
        made = tell(*_mac_lines(step))
        results.append(f"{step}\t{'made' if made else 'refused'}")
    tell("close active workbook saving no", "set display alerts to true")
    (BUILD / "structure_refusals_mac.txt").write_text("\n".join(results) + "\n", encoding="utf-8")
    (BUILD / "structure_mac_log.txt").write_text("\n".join(log) + "\n", encoding="utf-8")
    print("\n".join(log))


def edit_with_xlcraft(base_path: Path, out: Path, platform: str, steps: list[Step]) -> None:
    import xlcraft

    said: list[xlcraft.Notice] = []
    with xlcraft.open(base_path, platform=platform, on_notice=said.append) as book:  # type: ignore[arg-type]
        for op, target, arg in steps:
            _xlcraft_step(book, op, target, arg)
        book.save(out)
    # formulas that lose the cells they read are counted, as Excel shows them #REF!
    assert {n.code for n in said} <= {"references.lost"}, [n.message for n in said]


def _xlcraft_step(book: Any, op: str, target: str, arg: str | None) -> None:
    if op == "rename":
        book.rename_sheet(target, arg)
        return
    if op == "delete_sheet":
        book.delete_sheet(target)
        return
    sheet_name, ref = target.split("!")
    sheet = book[sheet_name]
    if op == "set":
        sheet.set(ref, float(arg) if arg and arg.replace(".", "").isdigit() else arg)
    elif op == "fit":
        sheet.autofit_columns(ref)
    else:
        first, _, last = ref.partition(":")
        insert = op == "insert"
        if arg is not None:
            (sheet.insert_cells if insert else sheet.delete_cells)(ref, shift=arg)
        elif first.isdigit():
            count = int(last or first) - int(first) + 1
            (sheet.insert_rows if insert else sheet.delete_rows)(first, count)
        else:
            from xlcraft._refs import column_number

            count = column_number(last or first) - column_number(first) + 1
            (sheet.insert_columns if insert else sheet.delete_columns)(first, count)


def refusals_with_xlcraft(base_path: Path, platform: str) -> list[str]:
    import xlcraft

    out = []
    for step in REFUSALS:
        with xlcraft.open(base_path, platform=platform) as book:  # type: ignore[arg-type]
            try:
                _xlcraft_step(book, *step)
                out.append(f"{step}\tmade")
            except xlcraft.EditError as exc:
                out.append(f"{step}\trefused {exc.code}")
    return out


def records(path: Path, *, selection: bool = True) -> list[str]:
    """What a structural edit changes, part by part, without ids, spans or times."""
    import xlio

    out = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        workbook = z.read("xl/workbook.xml").decode()
        app = z.read("docProps/app.xml").decode() if "docProps/app.xml" in names else ""
    out.append("sheets " + " ".join(re.findall(r'<sheet name="([^"]*)"', workbook)))
    out += [f"name {m}" for m in re.findall(r"<definedName\b[^>]*>[^<]*</definedName>", workbook)]
    titles = re.search(r"<TitlesOfParts>.*?</TitlesOfParts>", app, re.S)
    out.append(
        "titles "
        + " ".join(re.findall(r"<vt:lpstr>([^<]*)</vt:lpstr>", titles[0] if titles else ""))
    )
    parts = {}
    with xlio.open(path) as book:
        formats = book.styles.cell_formats
        for sheet in book.sheets:
            parts[sheet.part] = sheet.name
            for c in sheet.cells():
                formula = (
                    None if c.formula is None else (c.formula.text, c.formula.kind, c.formula.ref)
                )
                shown = _format(formats[c.style]) if c.style < len(formats) else c.style
                out.append(f"{sheet.name}!{_ref(c.row, c.column)} {c.value!r} {formula} {shown}")
    with zipfile.ZipFile(path) as z:
        for part, name in parts.items():
            xml = z.read(part).decode()
            patterns = (r"<dimension[^>]*>", r"<cols>.*?</cols>", r"<mergeCells.*?</mergeCells>",
                        r"<sheetFormatPr[^>]*>", r"<selection[^>]*>")  # fmt: skip
            patterns = patterns if selection else patterns[:4]
            for pattern in patterns:
                m = re.search(pattern, xml)
                out.append(f"{name} {m[0] if m else '-'}")
            for m in re.finditer(r"<row ([^>]*)>", xml):
                out.append(f"{name} row " + re.sub(r' spans="[^"]*"', "", m[1]))
    return out


def _format(f: Any) -> str:
    """A cell format by what it shows, not its index (Excel renumbers formats at its save)."""
    # bold as on or off: a reader may tell an absent flag (None) from an explicit off one
    font = None if f.font is None else (f.font.name, f.font.size, bool(f.font.bold))
    align = None if f.alignment is None else (f.alignment.horizontal, f.alignment.wrap_text)
    return f"fmt={f.number_format_id},{f.number_format},{font},{repr(f.fill)[:60]},{align}"


def _ref(row: int, column: int) -> str:
    letters = ""
    while column:
        column, rem = divmod(column - 1, 26)
        letters = chr(65 + rem) + letters
    return f"{letters}{row}"


def compare(excel: Path, ours: Path) -> list[str]:
    a, b = records(excel), records(ours)
    only_a = [line for line in a if line not in b]
    only_b = [line for line in b if line not in a]
    return [f"Excel {line}" for line in only_a] + [f"ours  {line}" for line in only_b]


def record(folder: Path, platform: str, refusals: list[str], comment: str) -> Path:
    """Excel's records for every sequence, and its refusals, as one TSV in tests/captures/."""
    from capture.excel import ROOT

    lines = [comment]
    for name in SEQUENCES:
        excel = folder / (f"{name}.xlsx" if platform == "windows" else f"structure_{name}_mac.xlsx")
        lines += [f"{name}\t{line}" for line in records(excel)]
    lines += [f"refusal\t{line}" for line in refusals]
    target = (
        ROOT
        / "tests"
        / "captures"
        / ("windows/structure.tsv" if platform == "windows" else "structure_mac.tsv")
    )
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def record_results(platform: str, results: Path) -> Path:
    """The TSV from saved results: a Windows job's folder (``result.json``, ``artifacts/``),
    each refusal's status from its step, or the Mac's ``capture/build/`` folder."""
    import json

    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        status = {
            s["id"]: s["status"] for w in result["workbooks"] for s in w["steps"] if s.get("id")
        }
        refusals = [
            f"{step}\t{'refused' if status[f'refusal_{i}'] == 'refused' else 'made'}"
            for i, step in enumerate(REFUSALS)
        ]
        build = result["environment"]["excel"]["build"]
        comment = (f"# capture/structure_accept.py job {result['job_id']} (manifest_sha256 "
                   f"{result['manifest_sha256']}); Excel {build}, en-US")  # fmt: skip
        return record(results / "artifacts", platform, refusals, comment)
    refused = (results / "structure_refusals_mac.txt").read_text(encoding="utf-8").splitlines()
    comment = "# capture/structure_accept.py mac; Excel for Mac 16.115, en-US"
    return record(results, platform, refused, comment)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "job", "mac", "compare", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    if args.action == "base":
        from capture.excel import ROOT

        platform = args.paths[0]
        folder = ROOT / "tests" / "captures" / ("windows" if platform == "windows" else "")
        name = "structure_base.xlsx" if platform == "windows" else "structure_base_mac.xlsx"
        base(platform, folder / name)
        print(folder / name)
    elif args.action == "job":
        from capture.accept import write_job
        from capture.excel import ROOT

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        base_path = ROOT / "tests" / "captures" / "windows" / "structure_base.xlsx"
        print(write_job(Path(args.paths[0]), job(stamp), [base_path]))
    elif args.action == "mac":
        mac()
    elif args.action == "record":
        print(record_results(args.paths[0], Path(args.paths[1])))
    else:
        print("\n".join(compare(Path(args.paths[0]), Path(args.paths[1]))))


if __name__ == "__main__":
    main()
