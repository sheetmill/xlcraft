"""Structural edits on a sheet holding charts and sheet-level places, on both platforms.

    uv run python -m capture.structure_objects base            # the base, into tests/captures/
    uv run python -m capture.structure_objects job DIR         # Windows job: every sequence
    uv run python -m capture.structure_objects mac             # drive Excel for Mac
    uv run python -m capture.structure_objects record PLATFORM RESULTS

The base (``base``, built with openpyxl, the parts it does not write added as Excel writes them,
committed): sheet ``S`` with a table of numbers in A1:D10, an auto filter over it sorted by B2:B10,
a row break after row 12 and a column break before column F, two charts reading ``S`` (one moving
and sizing with its cells, one moving only), sparklines in E2:E4 over B2:D4, an ignored error over
A12:A14, a protected range B2:B5, a scenario with input cell B2 and a watched cell C3; sheet
``Other`` with a chart and a formula reading ``S``. Each sequence (``SEQUENCES``) is made on its
own copy of the base, by the object model (the job format's ``insert``, ``delete``,
``rename_sheet`` and ``delete_sheet``; AppleScript's ``insert into range``, ``delete range``,
the sheet's ``name`` and ``delete``), and saved. ``places`` reads what these edits move: each
sheet's places above, the drawings' anchors and the charts' series. Nothing here drives Excel
unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

from capture.structure_accept import Step

SEQUENCES: dict[str, list[Step]] = {
    "rows_insert": [("insert", "S!3:4", None)],
    "rows_delete": [("delete", "S!6:6", None)],
    "columns_insert": [("insert", "S!B:B", None)],
    "columns_delete": [("delete", "S!C:C", None)],
    "cells_right": [("insert", "S!A12:A13", "right")],
    "rename": [("rename", "S", "Data S")],
    "delete_other": [("delete_sheet", "Other", None)],
    "delete_s": [("delete_sheet", "S", None)],
}
BASE = "structure_objects_base.xlsx"
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_SPARKLINES = (
    '<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" '
    'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
    '<x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
    '<x14:sparklineGroup displayEmptyCellsAs="gap"><x14:colorSeries rgb="FF376092"/>'
    '<x14:colorNegative rgb="FFD00000"/><x14:colorAxis rgb="FF000000"/>'
    '<x14:colorMarkers rgb="FFD00000"/><x14:colorFirst rgb="FFD00000"/>'
    '<x14:colorLast rgb="FFD00000"/><x14:colorHigh rgb="FFD00000"/>'
    '<x14:colorLow rgb="FFD00000"/><x14:sparklines>'
    + "".join(
        f"<x14:sparkline><xm:f>S!B{r}:D{r}</xm:f><xm:sqref>E{r}</xm:sqref></x14:sparkline>"
        for r in (2, 3, 4)
    )
    + "</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>"
)


def base(path: Path) -> None:
    """The base: openpyxl's workbook, then the places openpyxl does not write."""
    import io

    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
    from openpyxl.worksheet.pagebreak import Break

    wb = Workbook()
    s = wb.active
    s.title = "S"
    s.append(["Item", "Q1", "Q2", "Q3"])
    for i in range(1, 10):
        s.append([f"item {i}", i * 10, i * 20 + 1, i * 30 + 2])
    for r in (12, 13, 14):
        s.cell(r, 1, str(r))  # numbers stored as text: the ignored error
    s.auto_filter.ref = "A1:D10"
    s.auto_filter.add_sort_condition("B2:B10")
    s.row_breaks.append(Break(id=12))
    s.col_breaks.append(Break(id=5))

    def chart(sheet: Any, column: int) -> BarChart:
        c = BarChart()
        c.add_data(Reference(sheet, min_col=column, min_row=1, max_row=10), titles_from_data=True)
        c.set_categories(Reference(sheet, min_col=1, min_row=2, max_row=10))
        return c

    sized = chart(s, 2)
    sized.anchor = TwoCellAnchor(
        _from=AnchorMarker(col=6, colOff=0, row=1, rowOff=0),
        to=AnchorMarker(col=12, colOff=0, row=14, rowOff=0),
    )
    s.add_chart(sized)
    moving = chart(s, 3)
    moving.anchor = TwoCellAnchor(
        editAs="oneCell",
        _from=AnchorMarker(col=6, colOff=0, row=16, rowOff=0),
        to=AnchorMarker(col=12, colOff=0, row=28, rowOff=0),
    )
    s.add_chart(moving)
    other = wb.create_sheet("Other")
    other["A1"] = "=S!B2*2"
    other.add_chart(chart(s, 4), "B3")
    buffer = io.BytesIO()
    wb.save(buffer)
    with zipfile.ZipFile(buffer) as z:
        parts = {name: z.read(name) for name in z.namelist()}
    sheet = parts["xl/worksheets/sheet1.xml"].decode()
    sheet = sheet.replace(
        "<autoFilter",
        '<protectedRanges><protectedRange sqref="B2:B5" name="Edits"/></protectedRanges>'
        '<scenarios><scenario name="High" count="1" user="">'
        '<inputCells r="B2" val="100"/></scenario></scenarios><autoFilter',
        1,
    )
    sheet = sheet.replace(
        "<drawing ",
        '<cellWatches><cellWatch r="C3"/></cellWatches>'
        '<ignoredErrors><ignoredError sqref="A12:A14" numberStoredAsText="1"/></ignoredErrors>'
        "<drawing ",
        1,
    )
    sheet = sheet.replace("</worksheet>", _SPARKLINES + "</worksheet>")
    parts["xl/worksheets/sheet1.xml"] = sheet.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


_PLACES = {
    "auto_filter": re.compile(r"<(?:\w+:)?autoFilter\b[^>]*\bref=\"([^\"]+)\""),
    "sort": re.compile(r"<(?:\w+:)?sortCondition\b[^>]*\bref=\"([^\"]+)\""),
    "breaks": re.compile(r"<(?:\w+:)?(rowBreaks|colBreaks)\b.*?</(?:\w+:)?\1>"),
    "sparkline": re.compile(r"<xm:f>([^<]*)</xm:f><xm:sqref>([^<]*)</xm:sqref>"),
    "ignored": re.compile(r"<(?:\w+:)?ignoredError\b[^>]*\bsqref=\"([^\"]+)\""),
    "protected": re.compile(r"<(?:\w+:)?protectedRange\b[^>]*\bsqref=\"([^\"]+)\""),
    "scenario": re.compile(r"<(?:\w+:)?inputCells\b[^>]*\br=\"([^\"]+)\""),
    "watch": re.compile(r"<(?:\w+:)?cellWatch\b[^>]*\br=\"([^\"]+)\""),
}
_ANCHOR = re.compile(
    r"<(?:\w+:)?(from|to)><(?:\w+:)?col>(\d+)</(?:\w+:)?col><(?:\w+:)?colOff>(-?\d+)"
    r"</(?:\w+:)?colOff><(?:\w+:)?row>(\d+)</(?:\w+:)?row><(?:\w+:)?rowOff>(-?\d+)"
    r"</(?:\w+:)?rowOff></(?:\w+:)?\1>"
)
_BRK = re.compile(r'<(?:\w+:)?brk\b[^>]*\bid="(\d+)"')


def places(path: Path) -> list[str]:
    """What the edits move besides cells: each sheet's places, anchors and chart series."""
    import xlio

    out: list[str] = []
    with xlio.open(path) as book:
        sheets = [(s.name, s.part) for s in book.sheets]
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        for name, part in sheets:
            xml = re.sub(r">\s+<", "><", z.read(part).decode("utf-8"))
            for label, pattern in _PLACES.items():
                for m in pattern.finditer(xml):
                    found = (m[1], *_BRK.findall(m[0])) if label == "breaks" else m.groups()
                    out.append(f"{name} {label} {' '.join(found)}")
            folder, _, base_name = part.rpartition("/")
            rels = f"{folder}/_rels/{base_name}.rels"
            if rels not in names:
                continue
            for target in re.findall(r'Target="([^"]*drawing\d+\.xml)"', z.read(rels).decode()):
                drawing = f"xl/drawings/{target.rpartition('/')[2]}"
                text = re.sub(r">\s+<", "><", z.read(drawing).decode("utf-8"))
                anchors = ["/".join(m.groups()) for m in _ANCHOR.finditer(text)]
                out.append(f"{name} anchors {' '.join(anchors)}")
        for chart in sorted(n for n in names if re.fullmatch(r"xl/charts/chart\d+\.xml", n)):
            text = z.read(chart).decode("utf-8")
            refs = re.findall(r"<(?:\w+:)?f>([^<]*)</(?:\w+:)?f>", text)
            out.append(f"series {' '.join(sorted(refs))}")
    return sorted(out)


def job(stamp: str) -> dict[str, Any]:
    from capture.structure_accept import _job_step

    close = {"op": "close", "save": False}
    books = [
        {"file": BASE, "steps": [{"op": "open"},
         *[{**_job_step(s), "id": f"{name}_{i}"} for i, s in enumerate(steps)],
         {"op": "save_as", "name": f"{name}.xlsx", "format": "xlsx"}, close]}
        for name, steps in SEQUENCES.items()
    ]  # fmt: skip
    books.insert(0, {"file": BASE, "steps": [{"op": "open"},
                 {"op": "save_as", "name": "none.xlsx", "format": "xlsx"}, close]})  # fmt: skip
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-structure-objects",
        "package": "xlcraft",
        "purpose": "xlcraft structural edits: charts, drawings and a sheet's own places",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def mac() -> None:
    import shutil

    from capture.excel import BUILD, CONTAINER, ROOT
    from capture.keys_probe import osascript
    from capture.structure_accept import _mac_lines

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / BASE
    log: dict[str, list[str]] = {}
    for name, steps in {"none": [], **SEQUENCES}.items():
        path = CONTAINER / f"objects_{name}_mac.xlsx"
        shutil.copy(source, path)
        osascript('tell application "Microsoft Excel"\nactivate\nset display alerts to false\n'
                  f'open workbook workbook file name "{path}" update links do not update links\n'
                  "delay 1\nend tell")  # fmt: skip
        for step in steps:
            for line in _mac_lines(step):
                r = osascript(f'tell application "Microsoft Excel"\n{line}\nend tell')
                log.setdefault(name, []).append(f"{r.returncode} {r.stderr.strip()[:160]}")
        osascript('tell application "Microsoft Excel"\nsave active workbook\n'
                  "close active workbook saving no\n"
                  "set display alerts to true\nend tell")  # fmt: skip
        shutil.copy(path, BUILD / path.name)
    (BUILD / "objects_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:3000])


def record(platform: str, results: Path) -> Path:
    """Each sequence's places and cells as Excel left them: what changed from its own save."""
    from capture.excel import ROOT
    from capture.structure_more import changes, state

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {n: results / "artifacts" / f"{n}.xlsx" for n in ("none", *SEQUENCES)}
        build = result["environment"]["excel"]["build"]
        lines = [f"# capture/structure_objects.py job {result['job_id']} (manifest_sha256 "
                 f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
        target = folder / "windows" / "structure_objects.tsv"
    else:
        files = {n: results / f"objects_{n}_mac.xlsx" for n in ("none", *SEQUENCES)}
        lines = ["# capture/structure_objects.py mac; Excel for Mac 16.115"]
        target = folder / "structure_objects_mac.tsv"
    lines += [f"none\t\t{line}" for line in places(files["none"])]
    for name in SEQUENCES:
        lines += [f"{name}\t\t{line}" for line in places(files[name])]
        before, after = state(files["none"], selection=False), state(files[name], selection=False)
        lines += [f"{name}\tcells\t{line}" for line in changes(before, after)]
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "job", "mac", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    if args.action == "base":
        base(ROOT / "tests" / "captures" / BASE)
        print(ROOT / "tests" / "captures" / BASE)
    elif args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        made = job(stamp)
        print(write_job(Path(args.paths[0]), made, [ROOT / "tests" / "captures" / BASE]))
    elif args.action == "mac":
        mac()
    else:
        print(record(args.paths[0], Path(args.paths[1])))


if __name__ == "__main__":
    main()
