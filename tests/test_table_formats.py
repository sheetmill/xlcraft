"""A calculated column's number format, as Excel fills it (capture ``table_dxf``, both platforms).

The captures are xlio's (``tests/captures/table_dxf_mac.tsv`` and
``windows/table_dxf.tsv`` here, copied with the Windows job's manifest): a table at B2:E7, its
empty ``Total`` column's cells formatted per case, and a formula typed into one of them. Excel
gives every filled cell without a number format of its own the typed cell's number format, and
nothing else of its format.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
BUILTIN = {0: "General", 2: "0.00", 9: "0%"}
# Each case: the formats of the Total column's cells before (cell, bold, number format), and
# the cell typed into (capture/table_dxf.py in xlio).
CASES = {
    "typed later": ([("E3", False, "0.000"), ("E5", False, "0.00")], "E5"),
    "typed first": ([("E3", False, "0.00"), ("E5", False, "0.000")], "E3"),
    "typed bold": ([("E3", True, "0.00")], "E3"),
    "built-in": ([("E3", False, 9)], "E3"),
    "every row": ([(f"E{r}", False, "0.00") for r in range(3, 8)], "E3"),
}


def _data_format(table_xml: str, dxfs: str) -> str:
    """The ``numFmt`` of the differential format the ``Total`` column names as its data format."""
    column = re.search(r'<tableColumn [^>]*name="Total"[^>]*>', table_xml)
    assert column is not None
    dxf_id = re.search(r'dataDxfId="(\d+)"', column[0])
    assert dxf_id is not None, column[0]
    dxf = re.findall(r"<dxf>.*?</dxf>|<dxf/>", dxfs)[int(dxf_id[1])]
    found = re.search(r"<numFmt [^>]*/>", dxf)
    assert found is not None
    return found[0]


def _excel_data_formats(path: Path) -> dict[str, str]:
    """Each case's ``Total`` column data format, as Excel recorded it."""
    rows = [line.split("\t") for line in path.read_text("utf-8").splitlines() if "\t" in line]
    out = {}
    for case in CASES:
        held = {r[2]: r[3] for r in rows if r[0] == case}
        out[case] = _data_format(held["xl/tables/table1.xml"], held["dxfs"])
    return out


def _excel(path: Path) -> dict[str, dict[str, tuple[str, bool]]]:
    """Each case's filled cells: their number format's code and whether they are bold."""
    rows = [
        line.split("\t")
        for line in path.read_text("utf-8").splitlines()
        if line and not line.startswith("#")
    ]
    out: dict[str, dict[str, tuple[str, bool]]] = {}
    for case in CASES:
        held = {r[2]: r[3] for r in rows if r[0] == case}
        codes = dict(BUILTIN)
        for m in re.finditer(r'numFmtId="(\d+)" formatCode="([^"]*)"', held.get("numFmts", "")):
            codes[int(m[1])] = m[2]
        bold_fonts = {i for i, f in enumerate(re.findall(r"<font>.*?</font>", held["fonts"]))
                      if "<b/>" in f}  # fmt: skip
        xfs = re.findall(r"<xf [^>]*?/?>", held["cellXfs"])
        cells = {}
        for r in range(3, 8):
            style = re.search(r' s="(\d+)"', held[f"E{r}"])
            xf = xfs[int(style[1])] if style else xfs[0]
            number = int(re.search(r'numFmtId="(\d+)"', xf)[1])  # type: ignore[index]
            font = int(re.search(r'fontId="(\d+)"', xf)[1])  # type: ignore[index]
            cells[f"E{r}"] = (codes[number], font in bold_fonts)
        out[case] = cells
    return out


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("case", CASES)
def test_filled_cells_take_the_typed_cells_number_format(tmp_path, platform, case):
    capture = CAPTURES / ("table_dxf_mac.tsv" if platform == "mac" else "windows/table_dxf.tsv")
    expected = _excel(capture)[case]
    formats, typed = CASES[case]
    with xlcraft.new(platform=platform) as book:
        sheet = book["Sheet1"]
        sheet.set_values(
            "B2",
            [["Item", "Qty", "Price", "Total"]]
            + [[f"item {r}", r, r + 1.5, None] for r in range(1, 6)],
        )
        for ref, bold, number_format in formats:
            sheet.format(ref, number_format=number_format, font=xlcraft.Font(bold=bold or None))
        sheet.add_table("B2:E7")
        row = int(typed[1:])
        sheet.enter(typed, f"=C{row}*D{row}")
        out = tmp_path / "filled.xlsx"
        book.save(out)
    with xlcraft.open(out) as again:
        ours = {}
        for r in range(3, 8):
            fmt = again["Sheet1"].cell_format(f"E{r}")
            ours[f"E{r}"] = (fmt.number_format, fmt.font.bold)
        assert ours == expected
        assert again["Sheet1"].values("E3:E7") == [[r * (r + 1.5)] for r in range(1, 6)]
    with zipfile.ZipFile(out) as z:
        table_xml = z.read("xl/tables/table1.xml").decode()
        styles = z.read("xl/styles.xml").decode()
    dxfs = re.search(r"<dxfs.*?</dxfs>", styles, re.S)
    assert dxfs is not None
    assert _data_format(table_xml, dxfs[0]) == _excel_data_formats(capture)[case]


def test_a_filled_column_records_one_data_format(tmp_path):
    """One ``dxf`` for the column, however often the workbook is read before the save."""
    out = tmp_path / "once.xlsx"
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [["Qty", "Total"], [1, None], [2, None]])
        sheet.add_table("A1:B3")
        sheet.format("B2", number_format="0.00")
        sheet.enter("B2", "=[@Qty]*2")
        sheet.values("B2:B3")
        book.recalculate()
        sheet.set("D1", "after")
        book.save(out)
    with zipfile.ZipFile(out) as z:
        styles = z.read("xl/styles.xml").decode()
    assert styles.count("<dxf>") == 1
