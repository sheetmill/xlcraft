"""Which drawings a block of cells cut within its sheet takes along, and how Excel writes them.

    uv run python -m capture.drawing_cut base             # the base, into tests/captures/
    uv run python -m capture.drawing_cut mac              # drive Excel for Mac
    uv run python -m capture.drawing_cut job DIR          # Windows job, on the base
    uv run python -m capture.drawing_cut record PLATFORM RESULTS

The base (``drawing_cut_base.xlsx``, built with xlcraft, its drawing part written here): a sheet
``Data`` with nine objects (``OBJECTS``), each exactly over ``D3:F8`` of its own twenty rows:
a picture as Excel inserts one (it moves with its cells), one that moves and sizes with them, one
fixed to the sheet, one anchored to a single cell; a rectangle, a text box, a fixed rectangle, a
group of two rectangles and a chart. Columns W to AA are wide, and rows 201 to 380 tall. Each case
(``CASES``) cuts the same block of every band, through the object model, to the same place beside it
(``wide``, ``tall``: where lines have other sizes), and saves. Recorded: the sheet's drawing part,
whole. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import struct
import zipfile
import zlib
from pathlib import Path

from capture.chart_combo import record, run_mac

BASE = "drawing_cut_base.xlsx"
# each object: its name, its anchor's kind and editAs, and what it is
OBJECTS: list[tuple[str, str, str, str]] = [
    ("Picture", "twoCell", "oneCell", "pic"),
    ("Picture sized", "twoCell", "", "pic"),
    ("Picture fixed", "twoCell", "absolute", "pic"),
    ("Picture one", "oneCell", "", "pic"),
    ("Rectangle", "twoCell", "", "rect"),
    ("Text box", "twoCell", "", "text"),
    ("Rectangle fixed", "twoCell", "absolute", "rect"),
    ("Group", "twoCell", "", "group"),
    ("Chart", "twoCell", "", "chart"),
]
BAND = 20
# case: the block's first and last cells in the first band, and where it goes there
CASES: dict[str, tuple[str, str, str] | None] = {
    "none": None,
    "around": ("C2", "G9", "L2"),
    "exact": ("D3", "F8", "L3"),
    "one_less": ("E4", "E7", "L4"),
    "one_less_start": ("E4", "F8", "L4"),
    "two_less": ("D3", "F6", "L3"),
    "two_less_start": ("D5", "F8", "L5"),
    "corner": ("D3", "D3", "L3"),
    "middle": ("E5", "E6", "L5"),
    "touching": ("G9", "H11", "L9"),
    "wide": ("C2", "G9", "W2"),
    "tall": ("C2", "G9", "C202"),
    "down_less": ("C2", "G9", "C4"),
}


def _png() -> bytes:
    """A small blue picture."""

    def chunk(kind: bytes, data: bytes) -> bytes:
        body = kind + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body))

    row = b"\x00" + b"\x20\x60\xc0" * 48
    head = struct.pack(">IIBBBBB", 48, 48, 8, 2, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", head)
            + chunk(b"IDAT", zlib.compress(row * 48)) + chunk(b"IEND", b""))  # fmt: skip


def _shape(number: int, name: str, text: bool) -> str:
    box = ' txBox="1"' if text else ""
    return (
        f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{number}" name="{name}"/>'
        f"<xdr:cNvSpPr{box}/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"1\" y=\"1\"/>"
        '<a:ext cx="1828800" cy="1143000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
        '</a:prstGeom><a:solidFill><a:srgbClr val="C0E0C0"/></a:solidFill></xdr:spPr><xdr:txBody>'
        "<a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\"/><a:t>Note</a:t></a:r></a:p>"
        "</xdr:txBody></xdr:sp>"
    )  # fmt: skip


def base(path: Path) -> None:
    import io

    import xlcraft

    held = io.BytesIO()
    plain = path.with_suffix(".tmp.xlsx")
    with xlcraft.new(now=dt.datetime(2026, 12, 18, 9, 0)) as book:
        book.rename_sheet("Sheet1", "Data")
        sheet = book["Data"]
        sheet.set_values("A1", [["Kind", "Count"], ["A", 3], ["B", 5]])
        sheet.add_chart("D3", "column", "A1:B3", name="Chart")
        sheet.insert_picture("H3", _png())
        for column in ("W", "X", "Y", "Z", "AA"):
            sheet.set_column_width(column, 20)
        for row in range(201, 381):
            sheet.set_row_height(row, 30)
        book.save(plain)
    with zipfile.ZipFile(plain) as z:
        drawing = z.read("xl/drawings/drawing1.xml").decode()
        root = re.match(r".*?<xdr:wsDr\b[^>]*>", drawing, re.S)
        pic = re.search(r"<xdr:pic\b.*?</xdr:pic>", drawing, re.S)
        frame = re.search(r"<xdr:graphicFrame\b.*?</xdr:graphicFrame>", drawing, re.S)
        assert root is not None
        assert pic is not None
        assert frame is not None
        anchors = []
        for k, (name, kind, edit_as, what) in enumerate(OBJECTS):
            number, top = k + 2, 2 + BAND * k
            named = f'<xdr:cNvPr id="{number}" name="{name}"'
            body = {
                "pic": re.sub(r'<xdr:cNvPr id="\d+" name="[^"]*"', named, pic[0]),
                "chart": re.sub(r'<xdr:cNvPr id="\d+" name="[^"]*"', named, frame[0]),
                "rect": _shape(number, name, False),
                "text": _shape(number, name, True),
                "group": f'<xdr:grpSp><xdr:nvGrpSpPr>{named}/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>'
                '<xdr:grpSpPr><a:xfrm><a:off x="1" y="1"/><a:ext cx="1828800" cy="1143000"/>'
                '<a:chOff x="1" y="1"/><a:chExt cx="1828800" cy="1143000"/></a:xfrm></xdr:grpSpPr>'
                + _shape(50, "Left", False) + _shape(51, "Right", False) + "</xdr:grpSp>",
            }[what]  # fmt: skip

            def mark(tag: str, column: int, row: int) -> str:
                return (f"<xdr:{tag}><xdr:col>{column}</xdr:col><xdr:colOff>0</xdr:colOff>"
                        f"<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff>"
                        f"</xdr:{tag}>")  # fmt: skip

            end = (mark("to", 6, top + 6) if kind == "twoCell"
                   else '<xdr:ext cx="1828800" cy="1143000"/>')  # fmt: skip
            attribute = f' editAs="{edit_as}"' if edit_as else ""
            anchors.append(f"<xdr:{kind}Anchor{attribute}>{mark('from', 3, top)}{end}{body}"
                           f"<xdr:clientData/></xdr:{kind}Anchor>")  # fmt: skip
        with zipfile.ZipFile(held, "w", zipfile.ZIP_DEFLATED) as out:
            for info in z.infolist():
                data = z.read(info)
                if info.filename == "xl/drawings/drawing1.xml":
                    data = (root[0] + "".join(anchors) + "</xdr:wsDr>").encode()
                out.writestr(info, data)
    plain.unlink()
    path.write_bytes(held.getvalue())


def blocks(case: str) -> list[tuple[str, str]]:
    """Each band's block and where it goes."""
    given = CASES[case]
    if given is None:
        return []

    def down(cell: str, rows: int) -> str:
        found = re.fullmatch(r"([A-Z]+)(\d+)", cell)
        assert found is not None
        return f"{found[1]}{int(found[2]) + rows}"

    first, last, to = given
    return [(f"{down(first, BAND * k)}:{down(last, BAND * k)}", down(to, BAND * k))
            for k in range(len(OBJECTS))]  # fmt: skip


def _rows(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/drawings/drawing1.xml").decode()
    return ["drawing\t" + re.sub(r"[\r\n]+", " ", xml).strip()]


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "mac", "job", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    source = ROOT / "tests" / "captures" / BASE
    if args.action == "base":
        base(source)
    elif args.action == "mac":
        sheet = 'worksheet "Data" of active workbook'
        run_mac("drawing_cut", source, {
            case: [s for block, to in blocks(case) for s in (
                f'cut range (range "{block}" of {sheet})',
                f'paste worksheet ({sheet}) destination (range "{to}" of {sheet})',
            )] for case in CASES
        })  # fmt: skip
    elif args.action == "job":
        from capture.accept import write_job
        from capture.chart_caches import _job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        steps = {
            case: [{"op": "cut_range", "range": f"Data!{block}", "destination": f"Data!{to}"}
                   for block, to in blocks(case)]
            for case in CASES
        }  # fmt: skip
        made = _job(stamp, "drawing-cut", BASE, steps)
        made["purpose"] = "xlcraft drawings: which drawings a block cut within a sheet takes along"
        print(write_job(Path(args.paths[0]), made, [source]))
    else:
        print(record("drawing_cut", args.paths[0], Path(args.paths[1]), list(CASES),
                     "kind\tvalue", _rows))  # fmt: skip


if __name__ == "__main__":
    main()
