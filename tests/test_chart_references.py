"""Charts' references after structural edits: through xlio's chart model, every other byte kept."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest
from capture import archives

import xlcraft

CX = "http://schemas.microsoft.com/office/drawing/2014/chartex"
_CHARTEX = (
    f'<cx:chartSpace xmlns:cx="{CX}"><cx:chartData>'
    '<cx:data id="0"><cx:strDim type="cat"><cx:f>S!$A$2:$A$10</cx:f></cx:strDim>'
    '<cx:numDim type="val"><cx:f>S!$B$2:$B$10</cx:f></cx:numDim></cx:data>'
    '</cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="waterfall">'
    '<cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart>'
    "</cx:chartSpace>"
)


def _base(path: Path, *, shown: bool = True, filtered: bool = False) -> None:
    """Sheet ``S`` with labels in A and numbers in B, a line chart over them and, beside it, a
    ``chartEx`` part reading them (shown by a frame of the drawing, or by none)."""
    import openpyxl
    from openpyxl.chart import LineChart, Reference

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    for k in range(1, 10):
        s.append([f"i{k}", k])
    chart = LineChart()
    chart.add_data(Reference(s, min_col=2, min_row=1, max_row=10))
    chart.set_categories(Reference(s, min_col=1, min_row=2, max_row=10))
    s.add_chart(chart, "D2")
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        parts = {i.filename: z.read(i) for i in z.infolist()}
    chart_xml = parts["xl/charts/chart1.xml"].decode()
    if filtered:  # a filtered series' full range, as Excel writes it in a c15 extension
        chart_xml = chart_xml.replace(
            "</ser>",
            '<extLst><ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" '
            'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart">'
            "<c15:formulaRef><c15:sqref>S!$B$2:$B$10</c15:sqref></c15:formulaRef></ext></extLst>"
            "</ser>",
            1,
        )
        parts["xl/charts/chart1.xml"] = chart_xml.encode()
    parts["xl/charts/chartEx1.xml"] = _CHARTEX.encode()
    types = parts["[Content_Types].xml"].decode()
    parts["[Content_Types].xml"] = types.replace(
        "</Types>",
        '<Override PartName="/xl/charts/chartEx1.xml" '
        'ContentType="application/vnd.ms-office.chartex+xml"/></Types>',
    ).encode()
    if shown:
        rels = parts["xl/drawings/_rels/drawing1.xml.rels"].decode()
        parts["xl/drawings/_rels/drawing1.xml.rels"] = rels.replace(
            "</Relationships>",
            '<Relationship Id="rIdX" Type="http://schemas.microsoft.com/office/2014/relationships/'
            'chartEx" Target="../charts/chartEx1.xml"/></Relationships>',
        ).encode()
        drawing = parts["xl/drawings/drawing1.xml"].decode()
        anchor = re.search(r"<(\w+:|)oneCellAnchor\b.*?</\1oneCellAnchor>", drawing, re.S)
        assert anchor is not None
        second = anchor[0].replace('r:id="rId1"', 'r:id="rIdX"').replace('id="1"', 'id="2"')
        second = second.replace("<c:chart ", f'<cx:chart xmlns:cx="{CX}" ')
        assert "cx:chart" in second
        parts["xl/drawings/drawing1.xml"] = drawing.replace(anchor[0], anchor[0] + second).encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def _references(path: Path, part: str) -> list[str]:
    with zipfile.ZipFile(path) as z:
        data = z.read(part).decode()
    return re.findall(r"<(?:\w+:)?(?:f|sqref)>([^<]*)<", data)


def test_a_row_inserted_moves_every_chart_reference(tmp_path):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    _base(base, filtered=True)
    with xlcraft.open(base) as book:
        book["S"].insert_rows(1)
        book.save(out)
    assert _references(out, "xl/charts/chart1.xml") == [
        "'S'!$A$3:$A$11", "'S'!$B$2:$B$11", "S!$B$3:$B$11",
    ]  # fmt: skip
    assert _references(out, "xl/charts/chartEx1.xml") == ["S!$A$3:$A$11", "S!$B$3:$B$11"]


def test_only_the_references_change(tmp_path):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    _base(base)
    with xlcraft.open(base) as book:
        book["S"].insert_rows(20)  # below the data: no reference moves
        book.save(out)
    with zipfile.ZipFile(base) as a, zipfile.ZipFile(out) as b:
        for part in ("xl/charts/chart1.xml", "xl/charts/chartEx1.xml"):
            assert a.read(part) == b.read(part)
    with xlcraft.open(base) as book:
        book["S"].insert_rows(1)
        book.save(out)
    with zipfile.ZipFile(base) as a, zipfile.ZipFile(out) as b:
        before, after = a.read("xl/charts/chartEx1.xml"), b.read("xl/charts/chartEx1.xml")
    assert after == before.replace(b"$2:", b"$3:").replace(b"$10<", b"$11<")


def test_a_sheet_renamed_and_deleted(tmp_path):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    _base(base)
    with xlcraft.open(base) as book:
        book.create_sheet("T")
        book.rename_sheet("S", "Data S")
        book.save(out)
    assert _references(out, "xl/charts/chartEx1.xml") == [
        "'Data S'!$A$2:$A$10", "'Data S'!$B$2:$B$10",
    ]  # fmt: skip


def test_a_chart_no_drawing_shows_moves_too(tmp_path):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    _base(base, shown=False)
    with xlcraft.open(base) as book:
        book["S"].insert_rows(1)
        book.save(out)
    assert _references(out, "xl/charts/chartEx1.xml") == ["S!$A$3:$A$11", "S!$B$3:$B$11"]


# xlio's capture pivot_chart_unlink: a pivot table PT on Pivot, two pivot charts of it
UNLINK = archives.folder(archives.CAPTURES / "xlio/files/pivot_chart_unlink")
PIVOT_CHARTS = UNLINK / "basic.xlsx"


@pytest.mark.parametrize("taken", [True, False])
def test_a_pivot_chart_whose_table_the_edit_takes_keeps_its_references(tmp_path, taken):
    """The references stay as stored: one of the two forms Excel gives a chart that held no caches
    (xlio's capture ``pivot_chart_unlink``), and the one xlcraft writes. An edit deletes the table
    first, which fixes the values of a chart with caches, so the mover itself is called here."""
    from xlrecalc import structure

    from xlcraft import _chart_refs

    out = tmp_path / "out.xlsx"
    with xlcraft.open(PIVOT_CHARTS) as book:
        charts = _chart_refs.shown(PIVOT_CHARTS.read_bytes())
        kept = {("pivot", "pt")} if taken else set()
        _chart_refs.move(book._pkg, charts, structure.Edit.delete_rows("Pivot", 1, 30), kept=kept)
        book._pkg.save_to(out.open("wb"))
    refs = _references(out, "xl/charts/chart1.xml")
    if taken:
        assert refs == _references(PIVOT_CHARTS, "xl/charts/chart1.xml")
    else:
        assert set(refs) == {"Pivot!#REF!"}


def _unlinked(platform: str, case: str) -> dict[str, str]:
    """Each chart part Excel saved in a case of xlio's capture pivot_chart_unlink."""
    folder = archives.CAPTURES / "xlio" / ("windows" if platform == "windows" else "")
    lines = (folder / "pivot_chart_unlink.tsv").read_text("utf-8").splitlines()
    rows = [line.split("\t") for line in lines]
    return {r[2]: _plain(r[3]) for r in rows if r[:2] == [case, "chart"]}


def _plain(xml: str) -> str:
    xml = xml.replace("\\r\\n", "\n").replace("\r\n", "\n")
    return re.sub(r'(uniqueId val=")[^"]*"', r'\1"', xml)


def _data(xml: str) -> str:
    """What each series of a chart part holds: its name, labels and values."""
    found = re.findall(r"<c:(?:tx|cat|val)>.*?</c:(?:tx|cat|val)>", xml)
    assert found
    return "".join(found)


@pytest.mark.parametrize(
    ("base", "how", "case"),
    [("cached", "table", "saved_clear"), ("cached", "clear", "saved_clear"),
     ("cached", "rows", "cached_rows"),
     ("nest", "table", "nested_clear")],
)  # fmt: skip
@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_a_pivot_chart_with_caches_keeps_its_last_values(tmp_path, platform, base, how, case):
    """The table gone, its charts hold their names, labels and values as Excel writes them. The
    Mac's chart on the table's own sheet, whose series and labels Excel numbers, is the one listed
    difference (docs/differs.md)."""
    out = tmp_path / "out.xlsx"
    said: list[xlcraft.Notice] = []
    with xlcraft.open(UNLINK / f"{base}.xlsx", platform=platform, on_notice=said.append) as book:
        sheet = book["Pivot"]
        (table,) = book.pivot_tables
        if how == "table":
            sheet.delete_pivot_table("PT")
        elif how == "clear":
            sheet.clear(table.range)
        else:
            sheet.delete_rows(3, 6)
        book.save(out)
    with zipfile.ZipFile(out) as z:
        ours = {n: _plain(z.read(n).decode()) for n in z.namelist()
                if re.fullmatch(r"xl/charts/chart\d+\.xml", n)}  # fmt: skip
    excel = _unlinked(platform, case)
    assert len(ours) == len(excel) > 0
    if case != "saved_clear":  # Excel started from a file of other pivot formats: the data alone
        ours, excel = ({n: _data(x) for n, x in held.items()} for held in (ours, excel))
    differ = {n for n in excel if ours[n] != excel[n]}
    assert differ == (set() if platform == "windows" else {"xl/charts/chart1.xml"})
    told = [n for n in said if n.code == "pivot.chart_unlinked"]
    assert sum(n.count for n in told) == len(excel)
    assert all("last values, and no longer follow" in n.message for n in told)


def test_the_values_fixed_are_those_the_table_shows_now(tmp_path):
    """A refresh earlier in the session, then the table deleted: not the values last saved."""
    with xlcraft.open(UNLINK / "cached.xlsx", on_notice="ignore") as book:
        (table,) = book.pivot_tables
        before = {c.name: c.series[0].cached_values for c in book.charts}
        source, _, cells = str(table.source).rpartition("!")
        data = book[source.strip("'")]
        first = cells.replace("$", "").split(":")[0]
        row = int(re.sub(r"\D", "", first)) + 1
        for column in "ABCDEF":
            if isinstance(data.value(f"{column}{row}"), int | float):
                data.set(f"{column}{row}", 1000)
        book["Pivot"].refresh_pivot("PT")
        shown = [book["Pivot"].values("B5:B7"), book["Pivot"].values("C5:C7"),
                 book["Pivot"].values("D5:D7")]  # fmt: skip
        book["Pivot"].delete_pivot_table("PT")
        after = book.charts
    assert all(c.series[0].values is None for c in after)  # literals
    for chart in after:
        assert [list(s.cached_values) for s in chart.series] == [
            [r[0] or 0 for r in column] for column in shown
        ]
    assert any((v or 0) >= 1000 for c in after for s in c.series for v in s.cached_values)
    assert before
