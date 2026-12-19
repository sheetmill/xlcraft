"""Charts' references and caches after structural edits, on both platforms.

    uv run python -m capture.chart_structure base           # the base, into tests/captures/
    uv run python -m capture.chart_structure job DIR        # Windows job: every sequence
    uv run python -m capture.chart_structure mac            # drive Excel for Mac
    uv run python -m capture.chart_structure record PLATFORM RESULTS

The base (``base``, built with openpyxl; a few references written into its chart parts as Excel
writes them): sheet ``S`` holds a list in A1:D10 (labels in A, numbers in B to D, names in row 1)
and two columns of labels for multi-level categories in H2:I10; on ``S``, a line chart over B and C
with its title read from B1, a column chart with the two label columns as categories, a scatter
chart over B and D, and a chart whose values are two areas of B; on ``Other``, a chart reading
``S`` and one reading ``Other``; the chart sheet ``CS`` reads ``S``. Each sequence (``SEQUENCES``)
is made on its own copy of the base by the object model (the job format's ``insert``, ``delete``,
``rename_sheet``, ``delete_sheet``, ``cut_range`` and ``sort``; AppleScript's ``insert into
range``, ``delete range``, the sheet's ``name``, ``delete``, ``cut range`` with ``paste
worksheet`` and ``sort``) and saved; ``capture.chart_read`` records every chart part as saved.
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

BASE = "chart_structure_base.xlsx"
SEQUENCES: dict[str, list[dict[str, Any]]] = {
    "none": [],
    "rows_insert_through": [{"op": "insert", "range": "S!5:6"}],
    "rows_insert_above": [{"op": "insert", "range": "S!1:1"}],
    "rows_delete_through": [{"op": "delete", "range": "S!4:4"}],
    "rows_delete_all": [{"op": "delete", "range": "S!2:10"}],
    "columns_insert": [{"op": "insert", "range": "S!C:C"}],
    "columns_delete": [{"op": "delete", "range": "S!C:C"}],
    "rename": [{"op": "rename_sheet", "sheet": "S", "name": "Data S"}],
    "delete_s": [{"op": "delete_sheet", "sheet": "S"}],
    "delete_other": [{"op": "delete_sheet", "sheet": "Other"}],
    "cut": [{"op": "cut_range", "range": "S!A1:D10", "destination": "S!M20"}],
    "sort": [
        {
            "op": "sort",
            "range": "S!A1:D10",
            "keys": [{"key": "B1", "order": "descending"}],
            "header": "yes",
        }
    ],
}


def base(path: Path, *, blank_first: bool = False, number_format: str | None = None) -> None:
    """The base; ``blank_first``: with an empty first sheet ``Blank``, the one it opens on;
    ``number_format``: the numbers of columns B and D shown in it."""
    import openpyxl
    from openpyxl.chart import BarChart, LineChart, Reference, ScatterChart, Series

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    s.append(["Item", "North", "South", "East"])
    for k in range(1, 10):
        s.append([f"i{k}", k, 10 * k, k * k])
        if number_format is not None:
            for column in (2, 4):
                s.cell(k + 1, column).number_format = number_format
    for r, (outer, inner) in enumerate(
        [
            ("A", "a1"),
            (None, "a2"),
            (None, "a3"),
            ("B", "b1"),
            (None, "b2"),
            ("C", "c1"),
            (None, "c2"),
            (None, "c3"),
            (None, "c4"),
        ],
        start=2,
    ):
        s.cell(r, 8, outer)
        s.cell(r, 9, inner)
    line = LineChart()
    line.add_data(Reference(s, min_col=2, max_col=3, min_row=1, max_row=10), titles_from_data=True)
    line.set_categories(Reference(s, min_col=1, min_row=2, max_row=10))
    line.title = "TITLE_FROM_CELL"
    s.add_chart(line, "F12")
    multi = BarChart()
    multi.add_data(Reference(s, min_col=2, min_row=1, max_row=10), titles_from_data=True)
    multi.set_categories(Reference(s, min_col=8, max_col=9, min_row=2, max_row=10))
    multi.title = "multi"
    s.add_chart(multi, "F28")
    scatter = ScatterChart()
    scatter.series.append(
        Series(
            Reference(s, min_col=4, min_row=2, max_row=10),
            Reference(s, min_col=2, min_row=2, max_row=10),
        )
    )
    scatter.title = "scatter"
    s.add_chart(scatter, "P12")
    areas = LineChart()
    areas.add_data(Reference(s, min_col=2, min_row=2, max_row=10))
    areas.title = "AREAS"
    s.add_chart(areas, "P28")
    other = wb.create_sheet("Other")
    for k in range(1, 6):
        other.append([f"o{k}", k])
    reading_s = LineChart()
    reading_s.add_data(Reference(s, min_col=4, min_row=1, max_row=10), titles_from_data=True)
    reading_s.set_categories(Reference(s, min_col=1, min_row=2, max_row=10))
    reading_s.title = "reads S"
    other.add_chart(reading_s, "D1")
    own = LineChart()
    own.add_data(Reference(other, min_col=2, min_row=1, max_row=5))
    own.title = "reads Other"
    other.add_chart(own, "D17")
    cs = wb.create_chartsheet("CS")
    sheet_chart = BarChart()
    sheet_chart.add_data(Reference(s, min_col=3, min_row=1, max_row=10), titles_from_data=True)
    sheet_chart.set_categories(Reference(s, min_col=1, min_row=2, max_row=10))
    sheet_chart.title = "chart sheet"
    cs.add_chart(sheet_chart)
    if blank_first:
        blank = wb.create_sheet("Blank", 0)
        for sheet in wb.worksheets:
            sheet.sheet_view.tabSelected = sheet is blank
        wb.active = 0
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    _rewrite(path)


def _rewrite(path: Path) -> None:
    """The title read from a cell, and the two-area values, as Excel writes them (openpyxl
    writes the chart's elements in the default namespace)."""
    with zipfile.ZipFile(path) as z:
        parts = [(info, z.read(info)) for info in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in parts:
            if info.filename.startswith("xl/charts/chart"):
                text = data.decode("utf-8")
                if "TITLE_FROM_CELL" in text:
                    text, n = re.subn(
                        r"<tx><rich>(?:(?!</rich>).)*TITLE_FROM_CELL.*?</rich></tx>",
                        "<tx><strRef><f>S!$B$1</f></strRef></tx>",
                        text,
                        count=1,
                        flags=re.S,
                    )
                    assert n == 1
                if "AREAS" in text:
                    old = "<f>'S'!$B$2:$B$10</f>"
                    assert text.count(old) == 1
                    text = text.replace(old, "<f>('S'!$B$2:$B$4,'S'!$B$7:$B$10)</f>")
                data = text.encode("utf-8")
            z.writestr(info, data)


def job(stamp: str) -> dict[str, Any]:
    close = {"op": "close", "save": False}
    books = [
        {
            "file": BASE,
            "steps": [
                {"op": "open"},
                *({**s, "id": f"{n}_{i}"} for i, s in enumerate(steps)),
                {"op": "save_as", "name": f"{n}.xlsx", "format": "xlsx"},
                close,
            ],
        }
        for n, steps in SEQUENCES.items()
    ]
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-chart-structure",
        "package": "xlcraft",
        "purpose": "xlcraft charts: series references and caches after structural edits",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def edit_with_xlcraft(
    base: Path, out: Path, platform: str, steps: list[dict[str, Any]]
) -> list[str]:
    """A sequence made by xlcraft on ``base``, saved to ``out``; the codes of its notices."""
    import xlcraft
    from xlcraft._refs import column_number

    said: list[xlcraft.Notice] = []
    with xlcraft.open(base, platform=platform, on_notice=said.append) as book:  # type: ignore[arg-type]
        for step in steps:
            op = step["op"]
            if op == "rename_sheet":
                book.rename_sheet(step["sheet"], step["name"])
            elif op == "delete_sheet":
                book.delete_sheet(step["sheet"])
            elif op == "cut_range":
                name, ref = step["range"].split("!")
                book[name].move_range(ref, step["destination"].split("!")[1])
            elif op == "touch":
                continue  # a cell read: nothing to make
            elif op == "delete" and "shift" in step:
                name, ref = step["range"].split("!")
                book[name].delete_cells(ref, shift=step["shift"])
            elif op == "sort":
                name, ref = step["range"].split("!")
                keys = [
                    xlcraft.SortKey(
                        re.sub(r"\d", "", k["key"]), descending=k["order"] == "descending"
                    )
                    for k in step["keys"]
                ]
                book[name].sort_range(ref, keys, header=step["header"] == "yes")
            else:
                name, ref = step["range"].split("!")
                first, _, last = ref.partition(":")
                sheet = book[name]
                if first.isdigit():
                    count = int(last or first) - int(first) + 1
                    (sheet.insert_rows if op == "insert" else sheet.delete_rows)(first, count)
                else:
                    count = column_number(last or first) - column_number(first) + 1
                    (sheet.insert_columns if op == "insert" else sheet.delete_columns)(first, count)
        book.save(out)
    return [n.code for n in said]


def _mac_lines(step: dict[str, Any]) -> list[str]:
    from capture.structure_accept import _mac_lines as structural

    op = step["op"]
    if op in ("insert", "delete"):
        return structural((op, step["range"], None))
    if op == "rename_sheet":
        return structural(("rename", step["sheet"], step["name"]))
    if op == "delete_sheet":
        return structural(("delete_sheet", step["sheet"], None))
    ws = 'worksheet "S" of active workbook'
    if op == "cut_range":
        return [
            f'cut range (range "A1:D10" of {ws})',
            f'paste worksheet ({ws}) destination (range "M20" of {ws})',
        ]
    if op == "sort":
        return [
            f'sort range "A1:D10" of {ws} key1 (range "B1" of {ws}) order1 sort descending '
            "header header yes"
        ]
    raise ValueError(op)


def mac() -> None:
    from capture.excel import BUILD, CONTAINER, ROOT, note_run
    from capture.keys_probe import osascript

    note_run("chartstr")
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / BASE
    log: dict[str, list[str]] = {}
    osascript('tell application "Microsoft Excel"\nset display alerts to false\nend tell')
    for name, steps in SEQUENCES.items():
        path = CONTAINER / f"chartstr_{name}_mac.xlsx"
        shutil.copy(source, path)
        osascript(
            'tell application "Microsoft Excel"\nactivate\n'
            f'open workbook workbook file name "{path}" update links do not update links\n'
            "delay 1\nend tell"
        )
        for step in steps:
            for line in _mac_lines(step):
                r = osascript(f'tell application "Microsoft Excel"\n{line}\nend tell')
                log.setdefault(name, []).append(f"{r.returncode} {r.stderr.strip()[:160]}")
        osascript(
            'tell application "Microsoft Excel"\nsave active workbook\n'
            "close active workbook saving no\nend tell"
        )
        shutil.copy(path, BUILD / path.name)
    osascript('tell application "Microsoft Excel"\nset display alerts to true\nend tell')
    (BUILD / "chartstr_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:3000])


def record(platform: str, results: Path) -> Path:
    from capture.chart_read import rows
    from capture.excel import ROOT, headed, mac_head

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {n: results / "artifacts" / f"{n}.xlsx" for n in SEQUENCES}
        lines = [
            f"# capture/chart_structure.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        ]
        target = folder / "windows" / "chart_structure.tsv"
    else:
        files = {n: results / f"chartstr_{n}_mac.xlsx" for n in SEQUENCES}
        lines = [mac_head("chart_structure.py mac", results, "chartstr")]
        target = folder / "chart_structure_mac.tsv"
    lines += [f"{n}\t{line}" for n, path in files.items() for line in rows(path)]
    target.write_text(headed("case\tpart\twhere\tfield\tvalues", lines), encoding="utf-8")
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
