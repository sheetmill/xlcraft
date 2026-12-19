"""A deletion that takes a whole pivot table: its slicers, timelines, cache and pivot charts.

    uv run python -m capture.pivot_whole base          # the base, into tests/captures/
    uv run python -m capture.pivot_whole job DIR       # Windows job: every case
    uv run python -m capture.pivot_whole mac           # drive Excel for Mac
    uv run python -m capture.pivot_whole record PLATFORM RESULTS

The base (``base``, built with xlcraft; the two pivot charts written into it as parts, linked to
their tables by ``c:pivotSource`` as Excel links them): sheet ``Data`` holds two sources and a block
of numbers to paste; ``P1`` holds ``PT1`` with the slicer ``Shared`` (connected to ``PT1`` and to
``PT2``) and the timeline ``TL1`` (``PT1`` alone) below it; ``P2`` holds ``PT2``, sharing ``PT1``'s
cache; ``P3`` holds ``PT3`` over the second source (a cache of its own) with the slicer ``Only``
and a pivot chart of ``PT3`` below and beside it; ``G`` holds a ``GETPIVOTDATA`` reading ``PT3``
and a pivot chart of ``PT1``. Each case (``CASES``) deletes or overwrites one table whole by the
object model (rows, columns, the sheet, Clear All, a paste of values over it) and saves. The record
lists the parts, the workbook's pivot caches and slicer and timeline caches, each slicer and
timeline cache's tables, the drawings' objects, each chart's ``pivotSource`` and series, and
``G!A1``. Nothing here drives Excel unless told to.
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

BASE = "pivot_whole_base.xlsx"
CASES: dict[str, list[dict[str, Any]]] = {
    "none": [],
    "rows_p3": [{"op": "delete", "range": "P3!1:20"}],
    "columns_p3": [{"op": "delete", "range": "P3!A:D"}],
    "sheet_p3": [{"op": "delete_sheet", "sheet": "P3"}],
    "clear_p3": [{"op": "clear", "range": "P3!A1:D20", "what": "all"}],
    "paste_p3": [{"op": "copy_range", "range": "Data!I1:L20", "destination": "P3!A1"}],
    "rows_p1": [{"op": "delete", "range": "P1!1:20"}],
    "sheet_p1": [{"op": "delete_sheet", "sheet": "P1"}],
}
_NS = (
    'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
)
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _chart(sheet: str, table: str, first: int, last: int, book: str = BASE) -> str:
    """A column chart of ``table``'s values, rows ``first`` to ``last``, as a pivot chart of the
    workbook ``book`` (its file's name, as Excel names it in ``pivotSource``)."""
    at = f"{sheet}!$A${first}:$A${last}"
    return (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace {_NS}>'
        '<c:date1904 val="0"/><c:roundedCorners val="0"/>'
        f'<c:pivotSource><c:name>[{book}]{sheet}!{table}</c:name><c:fmtId val="0"/></c:pivotSource>'
        '<c:chart><c:autoTitleDeleted val="0"/><c:pivotFmts><c:pivotFmt><c:idx val="0"/>'
        '</c:pivotFmt></c:pivotFmts><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/>'
        '<c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/>'
        f'<c:order val="0"/><c:tx><c:strRef><c:f>{sheet}!$B${first - 1}</c:f></c:strRef></c:tx>'
        f"<c:cat><c:strRef><c:f>{at}</c:f></c:strRef></c:cat>"
        f"<c:val><c:numRef><c:f>{at.replace('$A$', '$B$')}</c:f></c:numRef></c:val></c:ser>"
        '<c:gapWidth val="150"/><c:axId val="1"/><c:axId val="2"/></c:barChart>'
        '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
        '<c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>'
        '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
        '<c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea>'
        '<c:legend><c:legendPos val="r"/></c:legend><c:plotVisOnly val="1"/></c:chart>'
        "</c:chartSpace>"
    )


def _anchor(rid: str, col: int, row: int, ident: int) -> str:
    return (
        f"<xdr:twoCellAnchor><xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff>"
        f"<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to>"
        f"<xdr:col>{col + 7}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row + 15}</xdr:row>"
        '<xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>'
        f'<xdr:cNvPr id="{ident}" name="Chart {ident}"/><xdr:cNvGraphicFramePr/>'
        '</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
        '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        f'xmlns:r="{_REL}" r:id="{rid}"/></a:graphicData></a:graphic></xdr:graphicFrame>'
        "<xdr:clientData/>"
        "</xdr:twoCellAnchor>"
    )


def base(path: Path) -> None:
    import xlcraft

    with xlcraft.new(now=dt.datetime(2026, 12, 17, 9, 0)) as book:
        book.rename_sheet("Sheet1", "Data")
        data = book["Data"]
        regions = ["North", "South", "East", "West"]
        data.set_values(
            "A1",
            [["Region", "Day", "Amount"]]
            + [
                [regions[k % 4], dt.datetime(2026, 1 + k % 3, 1 + k), 10 * (k + 1)]
                for k in range(12)
            ],
        )
        data.set_values(
            "E1", [["Group", "Item", "Qty"]] + [[k % 2, f"item{k % 4}", k + 1] for k in range(8)]
        )
        data.set_values("I1", [[r * 4 + c for c in range(4)] for r in range(20)])
        for name in ("P1", "P2", "P3", "G"):
            book.create_sheet(name)
        sum_amount = [("Amount", "sum")]
        book["P1"].add_pivot_table(
            "Data!A1:C13", "A3", rows=["Region"], values=sum_amount, name="PT1"
        )
        book["P2"].add_pivot_table(
            "Data!A1:C13", "A3", rows=["Region"], values=sum_amount, name="PT2"
        )
        book["P3"].add_pivot_table(
            "Data!E1:G9", "A3", rows=["Item"], values=[("Qty", "sum")], name="PT3"
        )
        book["P1"].add_slicer("PT1", "Region", "F25", name="Shared")
        book.connect_slicer("Shared", "PT2", table_sheet="P2")
        book["P1"].add_timeline("PT1", "Day", "F40", name="TL1")
        book["P3"].add_slicer("PT3", "Item", "F25", name="Only")
        book["G"].set_formula("A1", '=GETPIVOTDATA("Qty",P3!$A$3)')
        book.save(path)
    _add_pivot_charts(path)


_CHARTS = [("P3", "PT3", "P3", 4, 7, 9, 29), ("G", "PT1", "P1", 4, 7, 2, 2)]


def _add_pivot_charts(
    path: Path,
    charts: list[tuple[str, str, str, int, int, int, int]] = _CHARTS,
    file_name: str = BASE,
) -> None:
    """Pivot charts written into the workbook at ``path``: chart parts, drawings, relationships.

    Each of ``charts``: the sheet that shows it, its table, the table's sheet, the table's first
    and last item rows, and the anchor's column and row; by default ``PT3``'s on ``P3``, ``PT1``'s
    on ``G``.
    """
    with zipfile.ZipFile(path) as z:
        parts = {i.filename: z.read(i) for i in z.infolist()}
    book = parts["xl/workbook.xml"].decode()
    rels = parts["xl/_rels/workbook.xml.rels"].decode()

    def sheet_part(name: str) -> str:
        rid = re.search(rf'<sheet [^>]*name="{name}"[^>]*r:id="(\w+)"', book)
        assert rid is not None
        target = re.search(
            rf'Id="{rid.group(1)}"[^>]*Target="/?(?:xl/)?([^"]+)"', rels
        ) or re.search(rf'Target="/?(?:xl/)?([^"]+)"[^>]*Id="{rid.group(1)}"', rels)
        assert target is not None
        return "xl/" + target.group(1)

    types = parts["[Content_Types].xml"].decode()
    for n, (sheet, table, table_sheet, first, last, col, row) in enumerate(charts, start=1):
        chart = f"xl/charts/chart{n}.xml"
        parts[chart] = _chart(table_sheet, table, first, last, file_name).encode()
        types = types.replace(
            "</Types>",
            f'<Override PartName="/{chart}" ContentType='
            '"application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>'
            "</Types>",
        )
        part = sheet_part(sheet)
        srels = part.replace("worksheets/", "worksheets/_rels/") + ".rels"
        held = parts.get(srels, b"").decode()
        drawing = re.search(
            r'Type="[^"]*/drawing" Target="\.\./drawings/(\w+\.xml)"', held
        ) or re.search(r'Target="\.\./drawings/(\w+\.xml)"[^>]*Type="[^"]*/drawing"', held)
        if drawing is None:  # a drawing of its own, and the sheet's reference to it
            drawings = [p for p in parts if re.fullmatch(r"xl/drawings/drawing\d+\.xml", p)]
            name = f"drawing{len(drawings) + 1}.xml"
            parts[f"xl/drawings/{name}"] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr '
                'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
                'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                f'xmlns:r="{_REL}"></xdr:wsDr>'
            ).encode()
            types = types.replace(
                "</Types>",
                f'<Override PartName="/xl/drawings/{name}" ContentType='
                '"application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>',
            )
            if not held:
                held = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships '
                    'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
                )
            held = held.replace(
                "</Relationships>",
                f'<Relationship Id="rIdDrw" Type="{_REL}/drawing" '
                f'Target="../drawings/{name}"/></Relationships>',
            )
            parts[srels] = held.encode()
            xml = parts[part].decode()
            at = min(
                i
                for i in (xml.find("<tableParts"), xml.find("<extLst"), xml.find("</worksheet>"))
                if i >= 0
            )
            parts[part] = (xml[:at] + '<drawing r:id="rIdDrw"/>' + xml[at:]).encode()
            dname = name
        else:
            dname = drawing.group(1)
        dpart = f"xl/drawings/{dname}"
        drels = f"xl/drawings/_rels/{dname}.rels"
        dheld = parts.get(drels, b"").decode() or (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships '
            'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
        )
        rid = f"rIdPc{n}"
        parts[drels] = dheld.replace(
            "</Relationships>",
            f'<Relationship Id="{rid}" Type="{_REL}/chart" '
            f'Target="../charts/chart{n}.xml"/></Relationships>',
        ).encode()
        dxml = parts[dpart].decode()
        ids = [int(i) for i in re.findall(r'<xdr:cNvPr id="(\d+)"', dxml)] or [1]
        parts[dpart] = dxml.replace(
            "</xdr:wsDr>", _anchor(rid, col, row, max(ids) + 1) + "</xdr:wsDr>"
        ).encode()
    parts["[Content_Types].xml"] = types.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def job(stamp: str) -> dict[str, Any]:
    close = {"op": "close", "save": False}
    books = [
        {
            "file": BASE,
            "steps": [
                {"op": "open", "repair": "refuse"},
                *({**s, "id": f"{n}_{i}"} for i, s in enumerate(steps)),
                {"op": "save_as", "name": f"{n}.xlsx", "format": "xlsx"},
                close,
            ],
        }
        for n, steps in CASES.items()
    ]
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-pivot-whole",
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: a deletion that takes a whole table, with its slicers, "
        "timelines, cache and pivot charts",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def _mac_lines(step: dict[str, Any]) -> list[str]:
    from capture.structure_accept import _mac_lines as structural

    def at(ref: str) -> str:
        sheet, cells = ref.split("!")
        return f'range "{cells}" of worksheet "{sheet}" of active workbook'

    op = step["op"]
    if op in ("insert", "delete"):
        return structural((op, step["range"], None))
    if op == "delete_sheet":
        return structural(("delete_sheet", step["sheet"], None))
    if op == "clear":
        return [f"clear range ({at(step['range'])})"]
    if op == "copy_range":
        return [f"copy range ({at(step['range'])}) destination ({at(step['destination'])})"]
    raise ValueError(op)


def mac() -> None:
    from capture.excel import BUILD, CONTAINER, ROOT, note_run
    from capture.keys_probe import osascript

    note_run("pivot_whole")
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / BASE
    log: dict[str, list[str]] = {}
    osascript('tell application "Microsoft Excel"\nset display alerts to false\nend tell')
    for name, steps in CASES.items():
        folder = CONTAINER / f"pivot_whole_{name}"  # the base's own name: the charts' links name it
        folder.mkdir(parents=True, exist_ok=True)
        path = folder / BASE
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
        shutil.copy(path, BUILD / f"pivot_whole_{name}_mac.xlsx")
    osascript('tell application "Microsoft Excel"\nset display alerts to true\nend tell')
    (BUILD / "pivot_whole_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:3000])


def pivot_rows(path: Path) -> list[str]:
    """The workbook's pivot caches, slicer and timeline caches and their tables, the drawings'
    objects, and ``G!A1``."""
    out = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        book = z.read("xl/workbook.xml").decode()
        out += [f"workbook\tsheet\t{n}" for n in re.findall(r'<sheet [^>]*name="([^"]*)"', book)]
        out += [
            f"workbook\tpivotCache\t{c}"
            for c in re.findall(r'<pivotCache [^>]*cacheId="(\d+)"', book)
        ]
        out += [
            f"workbook\tslicerCache\t{c}"
            for c in re.findall(r'<x14:slicerCache r:id="(\w+)"', book)
        ]
        out += [
            f"workbook\ttimelineCache\t{c}"
            for c in re.findall(r'<x15:timelineCacheRef r:id="(\w+)"', book)
        ]
        for part in sorted(
            n for n in names if re.match(r"xl/(slicerCaches|timelines|timelineCaches)/", n)
        ):
            xml = z.read(part).decode()
            kinds = r"(?:slicerCacheDefinition|timelineCacheDefinition)"
            head = re.search(r"<(?:\w+:)?" + kinds + r'\b[^>]*name="([^"]*)"', xml)
            tables = re.findall(r'<(?:\w+:)?pivotTable [^>]*name="([^"]*)"', xml)
            out.append(f"{part}\t{head.group(1) if head else ''}\ttables={','.join(tables)}")
        for part in sorted(n for n in names if re.fullmatch(r"xl/drawings/drawing\d+\.xml", n)):
            xml = z.read(part).decode()
            out += [
                f"{part}\tobject\t{o}"
                for o in re.findall(r'<(?:\w+:)?cNvPr [^>]*name="([^"]*)"', xml)
            ]
        for part in sorted(
            n for n in names if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)
        ):
            xml = z.read(part).decode()
            head = re.search(r'<pivotTableDefinition [^>]*name="([^"]*)"[^>]*cacheId="(\d+)"', xml)
            out.append(
                f"{part}\t{head.group(1) if head else ''}\tcache={head.group(2) if head else ''}"
            )
        for part in (n for n in names if n.startswith("xl/worksheets/sheet")):
            xml = z.read(part).decode()
            cell = re.search(r'<c r="A1"[^>]*>(.*?)</c>', xml)
            if cell and "GETPIVOTDATA" in cell.group(1):
                out.append(f"{part}\tA1\t{cell.group(1)}")
    return out


def record(platform: str, results: Path) -> Path:
    from capture.chart_read import rows
    from capture.excel import ROOT, headed, mac_head

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {n: results / "artifacts" / f"{n}.xlsx" for n in CASES}
        lines = [
            f"# capture/pivot_whole.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        ]
        target = folder / "windows" / "pivot_whole.tsv"
    else:
        files = {n: results / f"pivot_whole_{n}_mac.xlsx" for n in CASES}
        lines = [mac_head("pivot_whole.py mac", results, "pivot_whole")]
        target = folder / "pivot_whole_mac.tsv"
    stored = (folder / BASE).read_bytes()
    for n, path in files.items():
        if not path.exists() or path.read_bytes() == stored:  # the copy Excel never saved
            lines.append(f"{n}\tnot saved")
            continue
        lines += [f"{n}\t{line}" for line in [*pivot_rows(path), *rows(path)]]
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
