"""``change_pivot_table(cell=, name=)`` as Excel moves and renames a pivot table (xlio's capture
``pivot_moved``, both platforms)."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest
import xlio

import xlcraft
from xlcraft import PivotField, RefusedError

CAPTURES = Path(__file__).parent / "captures" / "xlio"
FILES = CAPTURES / "files" / "pivot_moved"
# case -> what moves or renames its table; a place is below the report filters
MOVES = {
    "right": "H5", "over": "B6", "down": "A30", "top": "F1", "sheet": "Data!M3",
    "two_values": "K3", "formats": "H5", "no_style": "H5", "page": "H7", "page_sheet": "Data!M5",
    "slicer": "H5", "slicer_sheet": "Data!M3",
}  # fmt: skip
NAMES = ("name", "name_slicer", "name_shared")  # the Mac alone
CASES = [("windows", c) for c in MOVES] + [("mac", c) for c in (*MOVES, *NAMES)]
_PARTS = re.compile(r"xl/(pivotTables/pivotTable|slicerCaches/|worksheets/_rels/)")


def _said(name: str, text: str) -> str:
    """A part by what it says: no ids a save gives, attributes in order."""
    if "_rels/" in name:
        found = sorted(re.findall(r'Target="([^"]*)"', text))
        return f"rels {name} " + " ".join(found) if found else ""
    text = re.sub(r' (?:xr|xr10):uid="[^"]*"| cacheId="[^"]*"| dxfId="\d+"', "", text)
    text = re.sub(r'(<reference\b[^>]*?) count="\d+"', r"\1", text.replace("&gt;", ">"))
    text = re.sub(
        r"<([\w:]+)((?:\s[\w:]+=\"[^\"]*\")+)\s*/?>",
        lambda m: f"<{m[1]} " + " ".join(sorted(re.findall(r'[\w:]+="[^"]*"', m[2]))) + ">", text,
    )  # fmt: skip
    text = text[text.index("?>") + 2 :].removeprefix(r"\r\n").strip()
    return f"{name} " + re.sub(r"</[\w:]+>", "", text).replace("/>", ">")


def _ours(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as z:
        out = [
            _said(n, " ".join(z.read(n).decode("utf-8").split("\n")))
            for n in z.namelist() if _PARTS.match(n)
        ]  # fmt: skip
    with xlio.open(path) as book:
        for sheet in book:
            out += [f"merge {sheet.name}!{m}" for m in sheet.merges]
            out += [
                f"cell {sheet.name}!{c.column},{c.row} {c.value!r}" for c in sheet.cells()
                if c.value is not None and not (sheet.name == "Data" and c.column <= 5)
            ]  # fmt: skip
    return sorted(filter(None, out))


def _excels(platform: str, case: str) -> list[str]:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    out = []
    for line in (folder / "pivot_moved.tsv").read_text(encoding="utf-8").splitlines():
        row = line.split("\t")
        if row[0] != case:
            continue
        if row[1] == "part":
            out.append(_said(row[2], "\t".join(row[3:])))
        elif row[1] == "merge":
            out.append(f"merge {row[2]}")
        elif row[1] == "cell" and row[3] != "None":
            out.append(f"cell {row[2]} {row[3]}")
    return sorted(filter(None, out))


@pytest.mark.parametrize(("platform", "case"), CASES, ids=[f"{c}-{p}" for p, c in CASES])
def test_moved_or_renamed_as_excel_does(tmp_path, platform, case):
    given = {"cell": MOVES[case]} if case in MOVES else {"name": "Renamed"}
    with xlcraft.open(FILES / f"{case}.xlsx", platform=platform) as book:
        book["Pivot"].change_pivot_table("PT", **given)
        assert book.notices == ()
        book.save(tmp_path / "out.xlsx", recalculate="off")
    assert _ours(tmp_path / "out.xlsx") == _excels(platform, case)


def _book():
    book = xlcraft.new(platform="windows")
    book["Sheet1"].set_values("A1", [["Region", "Amount"], ["East", 1], ["West", 2]])
    sheet = book.create_sheet("P")
    for name, cell in (("PT", "A3"), ("Two", "F3")):
        sheet.add_pivot_table(
            "Sheet1!A1:B3", cell, rows=["Region"], values=[("Amount", "sum")], name=name
        )
    return book, sheet


def test_a_change_goes_with_the_move():
    book, sheet = _book()
    with book:
        wide = sheet._layout().stored_width(1)
        ref = sheet.change_pivot_table(
            "PT", cell="Sheet1!E5", name="Sales", rows=[PivotField("Region", caption="A caption")],
            form="tabular",
        )  # fmt: skip
        assert ref == "E5:F8"
        assert book["Sheet1"].value("E5") == "A caption"
        assert sheet.value("A3") is None
        assert sheet._layout().stored_width(1) == wide
        assert book["Sheet1"]._layout().stored_width(5) != sheet._layout().stored_width(30)
        assert [(t.sheet, t.name) for t in book.pivot_tables] == [("Sheet1", "Sales"), ("P", "Two")]
        assert book["Sheet1"].refresh_pivot("Sales") == "E5:F8"


def test_places_and_names_refused():
    book, sheet = _book()
    with book:
        sheet.set("J9", "a value")
        before = book.pivot_tables
        for cell in ("F3", "I7", "Sheet1!A1"):
            with pytest.raises(RefusedError) as caught:
                sheet.change_pivot_table("PT", cell=cell)
            assert caught.value.code == "pivot.destination"
        for given, error, message in (
            ({"name": "two"}, ValueError, "already"),
            ({"name": ""}, ValueError, "without a name"),
            ({"cell": "Elsewhere!A1"}, KeyError, "Elsewhere"),
        ):
            with pytest.raises(error, match=message):
                sheet.change_pivot_table("PT", **given)
        assert book.pivot_tables == before
