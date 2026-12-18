"""Which cells an edit reached, told without reading the sheets in full (``_chart_reach``)."""

from __future__ import annotations

import io
import zipfile
from collections.abc import Callable
from pathlib import Path
from typing import Any

import pytest

import xlcraft
from xlcraft import _chart_caches, _chart_reach, _reading
from xlcraft._chart_reach import Reach

CAPTURES = Path(__file__).parent / "captures"


def _base(folder: Path) -> bytes:
    with xlcraft.new() as book:
        book.rename_sheet("Sheet1", "Data")
        sheet = book["Data"]
        sheet.set_values("A1", [["k", "a", "b"], *([f"t{i}", i, i * 2] for i in range(2, 8))])
        sheet.set_formula("D2", "=B2*10")
        sheet.set_formula("D3", '="x"&A3')
        sheet.set_formula("D4", "=1/0")
        sheet.set_formula("D5", "=B5>3")
        path = folder / "base.xlsx"
        book.save(path)
    return path.read_bytes()


AREAS = ["A2:A7", "B2:B7", "C2:C7", "D2:D5", "F1:F9", "B6"]
EDITS: dict[str, tuple[Callable[[Any], object], set[str]]] = {
    "nothing near": (lambda s: s.set("XA400", 1), set()),
    "a value": (lambda s: s.set("C6", 99), {"C2:C7"}),
    "a formula's cell": (lambda s: s.set("B2", 99), {"B2:B7", "D2:D5"}),
    "another cell of the row": (lambda s: s.set("E6", 1), set()),
    "a text": (lambda s: s.set("A7", "new"), {"A2:A7"}),
    "a text elsewhere": (lambda s: s.set("H1", "new & other"), set()),
    "a format": (lambda s: s.format("B6", number_format="0.00"), {"B2:B7", "B6"}),
    "a blank filled": (lambda s: s.set("F4", 1), {"F1:F9"}),
    "emptied": (lambda s: s.clear("B6"), {"B2:B7", "B6"}),
    "a row hidden": (lambda s: s.hide_rows(6), {"A2:A7", "B2:B7", "C2:C7", "F1:F9", "B6"}),
    "a column hidden": (lambda s: s.hide_columns("Z"), set(AREAS)),  # any: read in full then
}


@pytest.mark.parametrize("case", sorted(EDITS))
def test_the_cells_an_edit_changes_are_the_ones_reached(case: str, tmp_path: Path) -> None:
    edit, expected = EDITS[case]
    opened = _base(tmp_path)
    (tmp_path / "in.xlsx").write_bytes(opened)
    with xlcraft.open(tmp_path / "in.xlsx") as book:
        edit(book["Data"])
        engine, edited = book._engine("excel")
        updates = engine.cached_updates()
        now = edited.getvalue()
        reach = Reach(_reading.book(now), now, _reading.book(opened), opened, engine, updates,
                      [("Data", a) for a in AREAS])  # fmt: skip
        assert {a for a in AREAS if reach("Data", a)} == expected
        # and no cell that reads otherwise in full is missed
        ours = _chart_caches.Cells(now, engine)
        theirs = _chart_caches.Cells(opened)
        differ = {a for a in AREAS if ours.area("Data", a) != theirs.area("Data", a)}
        assert differ <= expected
        book.save(tmp_path / "out.xlsx")


@pytest.mark.parametrize(
    ("change", "reached"),
    [
        (lambda t: t, False),
        (lambda t: t.replace(b"<row ", b"<x:row "), True),  # rows this module does not find
        (lambda t: t.replace(b' r="3"', b"", 1), True),  # a row without its number
        (lambda t: t.replace(b"</row>", b"<!-- </c> --></row>"), True),
        (lambda t: t.replace(b"</sheetData>", b'</sheetData><rowBreaks count="1"/>'), False),
    ],
)
def test_a_sheet_not_spelled_plainly_is_read_in_full(
    change: Callable[[bytes], bytes], reached: bool, tmp_path: Path
) -> None:
    opened = _base(tmp_path)
    with zipfile.ZipFile(io.BytesIO(opened)) as z:
        part = z.read("xl/worksheets/sheet1.xml")
    wanted = _chart_reach._Wanted([(2, 1, 7, 3)])
    read = True
    try:
        _, rows = _chart_reach._scan(io.BytesIO(change(part)), wanted)
        read = len(rows) == 6
    except _chart_reach._UnplainError:
        read = False
    assert read is not reached


def test_a_scan_reads_a_row_across_its_chunks(monkeypatch: pytest.MonkeyPatch) -> None:
    rows = b"".join(
        b'<row r="%d" ht="3"><c r="A%d" t="str"><v>%s</v></c><c r="B%d"/></row>'
        % (r, r, b"v" * (r % 40), r) for r in range(1, 400) if r % 7
    )  # fmt: skip
    part = b'<worksheet><cols><col min="1"/></cols><sheetData>' + rows + b"</sheetData></worksheet>"
    wanted = _chart_reach._Wanted([(5, 1, 60, 1), (300, 2, 390, 2)])
    whole = _chart_reach._scan(io.BytesIO(part), wanted)
    for size in (7, 64, 1000):
        monkeypatch.setattr(_chart_reach, "_CHUNK", size)
        assert _chart_reach._scan(io.BytesIO(part), wanted) == whole
    assert set(whole[1]) == {r for r in (*range(5, 61), *range(300, 391)) if r % 7}
    assert all(set(row.cells) == {1 if r < 100 else 2} for r, row in whole[1].items())


def test_a_save_whose_edit_reaches_no_chart_reads_no_sheet(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def unread(*_: object) -> None:
        raise AssertionError("a charted sheet was read in full")

    base = CAPTURES / "chart_change_excel_mac.xlsx"
    monkeypatch.setattr(_chart_caches.Cells, "_stored", unread)
    with xlcraft.open(base) as book:
        book["Data"].set("H200", 1)
        book.save(tmp_path / "out.xlsx")
    with xlcraft.open(base, on_notice="ignore") as book:
        book["Data"].set("B3", 1)
        with pytest.raises(AssertionError):
            book.save(tmp_path / "out.xlsx")


@pytest.mark.parametrize(
    ("part", "areas"),
    [
        (b"<c:f>S!$A$1:$A$3</c:f><f>'A&amp;B'!$B$1</f><c:f>S!$A$1:$A$3</c:f>",
         [("S", "$A$1:$A$3"), ("A&B", "$B$1")]),
        (b"<c:f>(S!$A$1,S!$C$1)</c:f>", [("S", "$A$1"), ("S", "$C$1")]),
        (b"<c:f>S!Sales</c:f>", None),
        (b"<c:f>[1]S!$A$1</c:f>", None),
        (b"<c:f>S!$A$1</c:f><c:f>S!#REF!</c:f>", None),
        (b"<c:f>S!$A$1</c:f><c:pivotSource/>", None),
        (b"<c:f>S!$A$1</c:f><!-- <c:f> -->", None),
        (b"<c:f>S\xe9!$A$1</c:f>", None),
        ("<c:f>S!$A$1</c:f>".encode("utf-16"), None),
        (b"<c:chart/>", None),
    ],
)  # fmt: skip
def test_the_areas_a_chart_names_are_read_from_its_bytes(
    part: bytes, areas: list[tuple[str, str]] | None
) -> None:
    assert _chart_caches._plain_areas(part) == areas
