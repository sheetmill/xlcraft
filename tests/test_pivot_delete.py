"""Pivot tables deleted, as Excel's Clear All over the whole table leaves the workbook (xlio's
capture ``pivot_remove``, both platforms)."""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest
from capture import archives
from capture.pivot_import import driven_records

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "xlio"
FILES = archives.folder(CAPTURES / "files" / "pivot_remove")
CASES = sorted(p.stem for p in FILES.glob("*.xlsx"))


def _recorded(platform: str, case: str) -> list[list[str]]:
    name = "windows/pivot_remove.tsv" if platform == "windows" else "pivot_remove.tsv"
    lines = (CAPTURES / name).read_text(encoding="utf-8").splitlines()
    return [x.split("\t")[1:] for x in lines if x.startswith(f"{case}\t")]


def _parts(names: list[str]) -> list[str]:
    kept = r"(pivotTables|pivotCache|slicers|slicerCaches|timelines|timelineCaches)/[^/]+\.xml$"
    return sorted(re.sub(r"\d+(?=\.xml)", "", n) for n in names if re.search(kept, n))


def _cells(rows: list[list[str]]) -> list[tuple[str, str]]:
    """Each pivot sheet's cells with a value."""
    return sorted((r[1], r[2]) for r in rows if r[0] == "cell" and r[2] != "None")


def _connected(rows: list[list[str]]) -> list[tuple[str, list[str]]]:
    """Each slicer's or timeline's cache, and the pivot tables it filters."""
    out = []
    for r in rows:
        if r[0] == "part" and re.search(r"(slicer|timeline)Caches/[^/]+\.xml$", r[1]):
            name = re.search(r'\sname="([^"]*)"', r[2])
            assert name is not None
            out.append((name[1], re.findall(r'<pivotTable tabId="\d+" name="([^"]*)"', r[2])))
    return sorted(out)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", CASES)
def test_deleted_as_excel_clears_it(tmp_path, case, platform):
    with xlcraft.open(FILES / f"{case}.xlsx", platform=platform, on_notice="ignore") as book:
        book["Pivot"].delete_pivot_table("pt")
        with pytest.raises(KeyError):
            book["Pivot"].refresh_pivot("PT")
        if case == "slicer_copied":  # a slicer left choosing items of no table at all
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                book.refresh_pivots()
            assert caught.value.code == "pivot.slicer"
        else:
            book.refresh_pivots()  # the others still work
        book.save(tmp_path / "out.xlsx", recalculate="off")
    with xlcraft.open(FILES / f"{case}.xlsx", platform=platform, on_notice="ignore") as book:
        book["Pivot"].delete_pivot_table("PT")
        book.save(tmp_path / "out.xlsx", recalculate="off")
    data = (tmp_path / "out.xlsx").read_bytes()
    ours = [line.split("\t") for line in driven_records(data)]
    excel = _recorded(platform, case)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        assert _parts(z.namelist()) == _parts([r[1] for r in excel if r[0] == "name"])
    assert _cells(ours) == _cells(excel)
    assert _connected(ours) == _connected(excel)


def test_a_table_made_and_deleted_leaves_the_place_free():
    with xlcraft.open(FILES / "alone.xlsx", on_notice="ignore") as book:
        pivot = book["Pivot"]
        options = {"rows": ["Region"], "values": [("Amount", "sum")]}
        first = pivot.add_pivot_table("Data!A1:D9", "K3", **options)
        pivot.delete_pivot_table(first)
        assert pivot.value("K3") is None
        assert pivot.add_pivot_table("Data!A1:D9", "K3", **options) == first
        assert pivot.value("K3") == "Row Labels"


def test_refused():
    with xlcraft.open(FILES / "alone.xlsx", on_notice="ignore") as book:
        with pytest.raises(KeyError):
            book["Pivot"].delete_pivot_table("Nothing")
        book["Pivot"].protect()
        with pytest.raises(xlcraft.RefusedError) as caught:
            book["Pivot"].delete_pivot_table("PT")
    assert caught.value.code == "protection.sheet"


def test_a_table_with_a_chart_leaves_it_a_plain_chart(tmp_path):
    """A chart whose ``pivotSource`` is the table stays, unlinked."""
    held = io.BytesIO()
    main = "http://schemas.openxmlformats.org/drawingml/2006/"
    kinds = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    chart = (
        f'<c:chartSpace xmlns:c="{main}chart"><c:pivotSource><c:name>[in.xlsx]Pivot!PT</c:name>'
        '<c:fmtId val="0"/></c:pivotSource><c:chart><c:plotArea/></c:chart></c:chartSpace>'
    )
    drawing = (
        '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
        f'xmlns:a="{main}main" xmlns:r="{kinds}" xmlns:c="{main}chart"><xdr:absoluteAnchor>'
        '<xdr:pos x="0" y="0"/><xdr:ext cx="9" cy="9"/><xdr:graphicFrame macro="">'
        "<xdr:nvGraphicFramePr>"
        '<xdr:cNvPr id="2" name="C"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm>'
        f'<a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic>'
        f'<a:graphicData uri="{main}chart"><c:chart r:id="rId1"/></a:graphicData>'
        "</a:graphic></xdr:graphicFrame>"
        "<xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"
    )
    head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    rels = "http://schemas.openxmlformats.org/package/2006/relationships"
    sheet = "xl/worksheets/sheet2.xml"
    with zipfile.ZipFile(FILES / "alone.xlsx") as z, zipfile.ZipFile(held, "w") as made:
        names = z.namelist()
        book = z.read("xl/workbook.xml").decode()
        rid = re.search(r'<sheet name="Pivot"[^>]*r:id="(\w+)"', book)
        assert rid is not None
        found = re.search(rf'<Relationship [^>]*Id="{rid[1]}"[^>]*>',
                          z.read("xl/_rels/workbook.xml.rels").decode())  # fmt: skip
        assert found is not None
        target = re.search(r'Target="/?(?:xl/)?([^"]*)"', found[0])
        assert target is not None
        sheet = "xl/" + target[1]
        own = sheet.replace("worksheets/", "worksheets/_rels/") + ".rels"
        assert own in names
        for n in names:
            body = z.read(n)
            if n == "[Content_Types].xml":
                body = body.replace(b"</Types>", (
                    b'<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.'
                    b'openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/xl/'
                    b'drawings/drawing9.xml" ContentType="application/vnd.openxmlformats-'
                    b'officedocument.drawing+xml"/></Types>'))  # fmt: skip
            elif n == own:
                body = body.replace(b"</Relationships>", (
                    f'<Relationship Id="rId99" Type="{kinds}/drawing" '
                    'Target="../drawings/drawing9.xml"/></Relationships>').encode())  # fmt: skip
            elif n == sheet:
                body = body.replace(b"</worksheet>", b'<drawing r:id="rId99"/></worksheet>')
            made.writestr(n, body)
        made.writestr("xl/drawings/drawing9.xml", head + drawing)
        made.writestr("xl/drawings/_rels/drawing9.xml.rels", (
            f'{head}<Relationships xmlns="{rels}"><Relationship Id="rId1" Type="{kinds}/chart" '
            'Target="../charts/chart1.xml"/></Relationships>'))  # fmt: skip
        made.writestr("xl/charts/chart1.xml", head + chart)
    said: list[xlcraft.Notice] = []
    with xlcraft.open(io.BytesIO(held.getvalue()), on_notice=said.append) as book:
        book["Pivot"].delete_pivot_table("PT")
        assert book.pivot_tables == ()
        (chart,) = book.charts
        assert chart.pivot_table is None  # a plain chart now (capture pivot_whole)
    unlinked = [n for n in said if n.code == "pivot.chart_unlinked"]
    assert [(n.sheet, n.count) for n in unlinked] == [("Pivot", 1)]
    assert unlinked[0].message.startswith("C showed")
