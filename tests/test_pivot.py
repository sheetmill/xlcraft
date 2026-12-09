"""Pivot refresh end to end against Excel's (xlio's captures ``pivot_refresh``, ``pivot_spill``).

Each case's workbook before the refresh is opened, the changed source copied over ``Data`` as the
capture's job copies it (``Range.Copy`` of ``Next`` onto ``Data!A1``), and the table ``PT``
refreshed through :meth:`xlcraft.Sheet.refresh_pivot`: the cache, its records, the table part and
sheet ``Pivot``'s cells are compared with Excel for Windows' refresh and Excel for Mac's
recording, as xlio's own tests compare its writer.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest
import xlio
from capture.pivot_import import anonymous, records

import xlcraft

XLIO = Path(__file__).parent / "captures" / "xlio"
REFRESH = XLIO / "files" / "pivot_refresh"
SPILL = XLIO / "files" / "pivot_spill"
CASES = sorted(p.name.removesuffix(".before.xlsx") for p in REFRESH.glob("*.before.xlsx"))
SPILLS = sorted(p.name.removesuffix(".before.xlsx") for p in SPILL.glob("*.before.xlsx"))


def _normal(rows: list[list[str]], bounds: bool = False) -> list[tuple[str, ...]]:
    """Rows without the cache's id; with ``bounds``, without a field's date bounds."""
    out = []
    for row in rows:
        text = re.sub(r'\bcacheId="\d+"', 'cacheId="*"', "\t".join(row))
        if bounds:  # xlio's known deviation: dates among numbers
            text = re.sub(r'\s(?:minDate|maxDate)="[^"]*"', "", text)
        out.append(tuple(text.split("\t")))
    return out


def _for_mac(rows: list[tuple[str, ...]]) -> list[tuple[str, ...]]:
    """Without revision ids, and the cache extension Excel for Mac's save drops."""
    out = []
    for row in rows:
        text = re.sub(r'\s?xr:uid="\{[^}]*\}"', "", "\t".join(row))
        text = re.sub(r'<ext uri="\{9F748A41[^"]*"[^>]*>.*?</ext>', "", text)
        out.append(tuple(text.split("\t")))
    return out


def _recorded(name: str, case: str) -> list[list[str]]:
    text = (XLIO / name).read_text(encoding="utf-8")
    return [
        line.split("\t")[1:]
        for line in text.splitlines()
        if line and not line.startswith(("#", "case\t")) and line.split("\t", 1)[0] == case
    ]


def _spill_records(data: bytes) -> list[list[str]]:
    """xlio's ``pivot_spill`` record step: the refresh's, each Pivot cell's ``vm``, rich parts."""
    out = records(data)
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        names = z.namelist()
        sheet = "xl/worksheets/sheet3.xml"  # Pivot, the third sheet
        xml = z.read(sheet).decode() if sheet in names else ""
        for m in re.finditer(r'<c r="([A-Z]+\d+)"[^>]*\bvm="(\d+)"', xml):
            out.append(["vm", m[1], m[2]])
        for name in sorted(names):
            if (name == "xl/metadata.xml" or name.startswith("xl/richData/")) and not name.endswith(
                ".rels"
            ):
                body = z.read(name).decode()
                out.append(["part", name, body.replace("\r", "\\r").replace("\n", "\\n")])
    return out


def _source(path: Path) -> str:
    with xlio.open(path) as book:
        (table,) = book["Pivot"].pivot_tables
        assert table.cache.source is not None
        return str(table.cache.source.ref)


def _refreshed(before: Path, platform: str, nexts: list[str], out: Path) -> tuple[bytes, list[str]]:
    """The workbook after each changed source is copied over ``Data`` and ``PT`` refreshed."""
    ref = _source(before)
    places = []
    with xlcraft.open(before, platform=platform, author="user") as book:
        for name in nexts:
            book[name].copy_range(ref, f"Data!{ref.split(':')[0]}")
            places.append(book["Pivot"].refresh_pivot("pt"))  # a name in any case
        book.save(out, recalculate="off")
    return out.read_bytes(), places


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", CASES)
def test_refresh_is_excel_s(case: str, platform: str, tmp_path: Path) -> None:
    nexts = ["Next", "Next2"] if case == "return" else ["Next"]
    data, places = _refreshed(REFRESH / f"{case}.before.xlsx", platform, nexts, tmp_path / "o.xlsx")
    mixed = case == "order"  # dates among numbers: xlio's known deviation on their bounds
    ours = _normal(records(data), mixed)
    if platform == "windows":
        after = (REFRESH / f"{case}.after.xlsx").read_bytes()
        assert ours == _normal(records(after), mixed)
        (table,) = xlio.open(io.BytesIO(after))["Pivot"].pivot_tables
        assert places[-1] == table.location.ref
    else:
        assert _for_mac(ours) == _for_mac(_normal(_recorded("pivot_refresh.tsv", case), mixed))


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", SPILLS)
def test_a_refresh_that_would_grow_over_a_value_is_left_as_spill(
    case: str, platform: str, tmp_path: Path
) -> None:
    data, places = _refreshed(SPILL / f"{case}.before.xlsx", platform, ["Next"], tmp_path / "o")
    assert places == ["A3"]
    ours = _for_mac(_normal(_spill_records(data)))
    if platform == "windows":
        excel = _spill_records((SPILL / f"{case}.after.xlsx").read_bytes())
    else:
        excel = _recorded("pivot_spill.tsv", case)
    assert ours == _for_mac(_normal(excel))


def test_the_refresh_changes_the_table(tmp_path: Path) -> None:
    before = (REFRESH / "basic.before.xlsx").read_bytes()
    data, _ = _refreshed(REFRESH / "basic.before.xlsx", "windows", ["Next"], tmp_path / "o.xlsx")
    assert _normal(records(data)) != _normal(records(before))


def _edited(tmp_path: Path, pattern: str, replacement: str) -> Path:
    """basic's workbook before, its table part edited."""
    out = tmp_path / "edited.xlsx"
    with zipfile.ZipFile(REFRESH / "basic.before.xlsx") as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename.startswith("xl/pivotTables/pivotTable"):
                new = re.sub(pattern.encode(), replacement.encode(), body, count=1)
                assert new != body
                body = new
            dst.writestr(info, body)
    return out


@pytest.mark.parametrize(
    ("pattern", "replacement", "code"),
    [
        # outline form, which xlio does not write
        (r'<pivotField axis="axisRow"', '<pivotField axis="axisRow" compact="0"', "pivot.layout"),
        # mixed forms: the row field compact, the column field tabular
        (
            r'<pivotField axis="axisCol"',
            '<pivotField axis="axisCol" compact="0" outline="0"',
            "pivot.layout",
        ),
        # the values field twice on the columns
        (
            r'<field x="1"/></colFields>',
            '<field x="-2"/><field x="-2"/><field x="1"/></colFields>',
            "pivot.shape",
        ),
    ],
)
def test_tables_outside_the_subset_are_refused(
    tmp_path: Path, pattern: str, replacement: str, code: str
) -> None:
    with xlcraft.open(_edited(tmp_path, pattern, replacement)) as book:
        with pytest.raises(xlcraft.UnsupportedError) as raised:
            book["Pivot"].refresh_pivot("PT")
        assert raised.value.code == code
        with pytest.raises(xlcraft.UnsupportedError):
            book.refresh_pivots()


def test_a_source_in_another_workbook_is_refused(tmp_path: Path) -> None:
    """A range of another workbook, named by a relationship: the sheet of the same name here is
    not its source (``pivot.source``)."""
    out = tmp_path / "external.xlsx"
    with zipfile.ZipFile(REFRESH / "basic.before.xlsx") as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename.startswith("xl/pivotCache/pivotCacheDefinition"):
                new = body.replace(b'sheet="Data"/>', b'sheet="Data" r:id="rId9"/>')
                assert new != body
                body = new
            dst.writestr(info, body)
    with xlcraft.open(out) as book:
        with pytest.raises(xlcraft.UnsupportedError) as raised:
            book["Pivot"].refresh_pivot("PT")
        assert raised.value.code == "pivot.source"


def test_a_cache_shared_by_two_tables_is_refused(tmp_path: Path) -> None:
    """A second table on the same cache: Refresh would redo both (``pivot.shared_cache``)."""
    out = tmp_path / "shared.xlsx"
    kind = b"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"
    override = b'<Override PartName="/xl/pivotTables/pivotTable2.xml" ContentType="' + kind
    rel = b"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable"
    relation = b'<Relationship Id="rId9" Type="' + rel + b'" Target="../pivotTables/pivotTable2'
    with zipfile.ZipFile(REFRESH / "basic.before.xlsx") as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == "[Content_Types].xml":
                body = body.replace(b"</Types>", override + b'"/></Types>')
            elif info.filename == "xl/worksheets/_rels/sheet3.xml.rels":
                body = body.replace(b"</Relationships>", relation + b'.xml"/></Relationships>')
            elif info.filename.startswith("xl/pivotTables/"):
                twin = info.filename.replace("pivotTable1", "pivotTable2")
                copy = body.replace(b'name="PT"', b'name="PT2"')
                dst.writestr(twin, copy.replace(b'ref="A3:E8"', b'ref="J3:N8"'))
            dst.writestr(info, body)
    with xlcraft.open(out) as book:
        for name in ("PT", "PT2"):
            with pytest.raises(xlcraft.UnsupportedError) as raised:
                book["Pivot"].refresh_pivot(name)
            assert raised.value.code == "pivot.shared_cache"
        with pytest.raises(xlcraft.UnsupportedError):
            book.refresh_pivots()


def test_refusals_by_name_and_protection() -> None:
    with xlcraft.open(REFRESH / "basic.before.xlsx") as book:
        with pytest.raises(KeyError):
            book["Pivot"].refresh_pivot("Nope")
        book["Pivot"].protect()
        with pytest.raises(xlcraft.RefusedError) as raised:
            book["Pivot"].refresh_pivot("PT")
        assert raised.value.code == "protection.sheet"


def test_refresh_pivots_and_the_refresh_s_stamps(tmp_path: Path) -> None:
    import datetime as dt

    out = tmp_path / "out.xlsx"
    with xlcraft.open(REFRESH / "basic.before.xlsx", author="Ann",
                      now=dt.datetime(2026, 3, 15, 9, 30)) as book:  # fmt: skip
        (table,) = xlio.open(REFRESH / "basic.before.xlsx")["Pivot"].pivot_tables
        assert book.refresh_pivots() == {("Pivot", "PT"): table.location.ref}  # source as it was
        book.save(out, recalculate="off")
    with zipfile.ZipFile(out) as z:
        cache = next(z.read(n).decode() for n in z.namelist() if "pivotCacheDefinition" in n
                     and n.endswith(".xml"))  # fmt: skip
    assert 'refreshedBy="Ann"' in cache
    assert 'refreshedDate="46096.395833' in cache


def test_without_an_author_the_refresh_names_no_one(tmp_path: Path) -> None:
    """``refreshedBy`` is left out, as Excel opens and keeps it (capture ``pivot_no_author``)."""
    out = tmp_path / "out.xlsx"
    with xlcraft.open(REFRESH / "basic.before.xlsx") as book:
        book["Pivot"].refresh_pivot("PT")
        book.save(out, recalculate="off")
    with zipfile.ZipFile(out) as z:
        cache = next(
            z.read(n).decode() for n in z.namelist()
            if "pivotCacheDefinition" in n and n.endswith(".xml")
        )  # fmt: skip
    head = re.search(r"<pivotCacheDefinition\b[^>]*>", cache)
    assert head is not None
    assert "refreshedBy=" not in head[0]
    assert "refreshedDate=" in head[0]


def test_an_outline_layout_is_refused(tmp_path: Path) -> None:
    """Compact and tabular are checked end to end; outline is not yet (``pivot.layout``)."""
    edited = _edited(tmp_path, r'<pivotField axis="axisRow"',
                     '<pivotField axis="axisRow" compact="0"')  # fmt: skip
    with xlcraft.open(edited) as book, pytest.raises(xlcraft.UnsupportedError) as raised:
        book["Pivot"].refresh_pivot("PT")
    assert raised.value.code == "pivot.layout"


_GRANDCOL = XLIO / "files" / "pivot_shapes" / "grandcol_label.xlsx"  # a format record, a dxf
_FORMAT_CHANGES = {
    # a record xlio does not lay out (refused reading the table)
    "action": ("xl/pivotTables/pivotTable1.xml", b'<format dxfId="0">',
               b'<format action="blank" dxfId="0">'),
    # conditional formats of the table's own
    "conditional": ("xl/pivotTables/pivotTable1.xml", b"</formats>",
                    b'</formats><conditionalFormats count="1"><conditionalFormat priority="1">'
                    b'<pivotAreas count="1"><pivotArea type="data"/></pivotAreas>'
                    b"</conditionalFormat></conditionalFormats>"),
    # a gradient fill: refused by xlio while it writes the table's cells
    "gradient": ("xl/styles.xml", b'<fill><patternFill patternType="solid"><bgColor '
                 b'rgb="FFFF0000"/></patternFill></fill></dxf>',
                 b'<fill><gradientFill degree="90"><stop position="0"><color rgb="FFFF0000"/>'
                 b'</stop><stop position="1"><color rgb="FF0000FF"/></stop></gradientFill>'
                 b"</fill></dxf>"),
}  # fmt: skip


@pytest.mark.parametrize("change", list(_FORMAT_CHANGES))
def test_formats_xlio_does_not_lay_out_are_refused_before_any_change(
    tmp_path: Path, change: str
) -> None:
    """``pivot.formats``, from refresh_pivot and refresh_pivots, the workbook left as it was."""
    name, old, new = _FORMAT_CHANGES[change]
    base = tmp_path / "base.xlsx"
    with zipfile.ZipFile(_GRANDCOL) as src, zipfile.ZipFile(base, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == name:
                assert body.count(old) == 1
                body = body.replace(old, new)
            dst.writestr(info, body)
    with xlcraft.open(base, author="user") as book:
        for refresh in (lambda: book["Pivot"].refresh_pivot("PT"), book.refresh_pivots):
            with pytest.raises(xlcraft.UnsupportedError) as raised:
                refresh()
            assert raised.value.code == "pivot.formats"
        book.save(tmp_path / "out.xlsx", recalculate="off")
    assert _normal(records((tmp_path / "out.xlsx").read_bytes())) == _normal(
        records(base.read_bytes())
    )


@pytest.mark.parametrize(("kind", "tab"), [("slicer", "3"), ("timeline", "3"), ("slicer", "1")])
def test_a_table_a_slicer_or_timeline_drives_is_refused(tmp_path: Path, kind: str, tab: str):
    """Its filter is the slicer's or timeline's (``pivot.slicer``); a cache naming the table on
    another sheet (``tabId`` 1, Data) leaves it alone."""
    out = tmp_path / "driven.xlsx"
    folder = "slicerCaches" if kind == "slicer" else "timelineCaches"
    part = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<cache '
            b'xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" name="C">'
            b'<pivotTables><pivotTable tabId="' + tab.encode() + b'" name="PT"/></pivotTables>'
            b"</cache>")  # fmt: skip
    with zipfile.ZipFile(REFRESH / "basic.before.xlsx") as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            dst.writestr(info, src.read(info))
        dst.writestr(f"xl/{folder}/{kind}Cache1.xml", part)
    with xlcraft.open(out) as book:
        if tab != "3":
            book["Pivot"].refresh_pivot("PT")
            return
        with pytest.raises(xlcraft.UnsupportedError) as raised:
            book["Pivot"].refresh_pivot("PT")
        assert raised.value.code == "pivot.slicer"
        assert kind in str(raised.value)
