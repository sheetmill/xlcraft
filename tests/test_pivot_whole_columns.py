"""A pivot table over whole columns, or a range ending below its data (capture
``pivot_whole_columns``, both platforms)."""

from __future__ import annotations

import io
import json
import re
import zipfile
from pathlib import Path

import pytest
from capture.pivot_whole_columns import CASES, MAC, NAME, base

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
RECORDED = {
    "windows": CAPTURES / "windows" / "pivot_whole_columns.tsv",
    "mac": CAPTURES / "pivot_whole_columns_mac.tsv",
}


def _excel(platform):
    """After each act of a case Excel made: the cache's source, its records' count
    (as it says and as they are), and the table's cells."""
    out = {}
    for line in RECORDED[platform].read_text(encoding="utf-8").splitlines()[1:]:
        case, k, _, what, *rest = line.split("\t")
        if what == "cache":
            out[case, int(k)] = [json.loads(rest[0]), int(rest[1]), int(rest[2])]
        elif what == "table":
            out[case, int(k)].append(rest[1])
    return out


def _ours(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        (name,) = [n for n in z.namelist() if re.search(r"Definition\d+\.xml$", n) and "Cache" in n]
        cache = z.read(name).decode()
        records = z.read(name.replace("Definition", "Records")).decode()
    source = dict(re.findall(r'(\w+)="([^"]*)"', re.search("<worksheetSource[^>]*>", cache)[0]))
    count = int(re.search(r'recordCount="(\d+)"', cache)[1])
    return source, count, len(re.findall("<r>", records))


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", CASES)
def test_the_records_kept_are_excel_s(tmp_path, case, platform):
    if platform == "mac" and case not in MAC:
        pytest.skip("not captured on the Mac")
    excel = _excel(platform)
    extra, acts = CASES[case]
    base(extra, tmp_path / "base.xlsx")
    compared = 0
    with xlcraft.open(tmp_path / "base.xlsx", platform=platform, on_notice="ignore") as book:
        sheet, pivot = book["Data"], book["Pivot"]
        for k, act in enumerate(acts, start=1):
            if act[0] in ("model", "dialog", "named"):
                source = NAME if act[0] == "named" else f"Data!{act[1]}"
                source = "Sales" if case == "table" else source
                made = pivot.add_pivot_table(
                    source, "A3", rows=["Region"], values=[("Amount", "sum")]
                )
            elif act[0] == "write":
                sheet.set_values(act[1].partition(":")[0], act[2])
            elif act[0] == "clear":
                sheet.clear(act[1])
            elif act[0] == "fill":
                sheet.format(act[1], fill="#FFFF00")
            else:
                pivot.refresh_pivot(made)
            if (case, k) not in excel:
                continue
            compared += 1
            source, count, kept, *cells = excel[case, k]
            book.save(tmp_path / "out.xlsx")
            assert _ours((tmp_path / "out.xlsx").read_bytes()) == (source, count, kept)
            if act[0] != "dialog" and cells and "Row Labels" in cells[0]:
                rows = pivot.values("A3:B12")
                shown = [" ".join(str(v) for v in r if v is not None) for r in rows]
                assert "; ".join(x for x in shown if x) == cells[0]
    assert compared


def test_a_cell_typed_below_the_data_counts(tmp_path):
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [["Region", "Amount"], ["East", 1], ["West", 2]])
        book.create_sheet("P")
        for cell in ("A3", "D3"):  # the second on the first's copy of the data
            book["P"].add_pivot_table("Sheet1!A:B", cell, rows=["Region"],
                                      values=[("Amount", "sum")])  # fmt: skip
        sheet.enter("B6", "=B2+B3")
        book.refresh_pivots()
        assert book["P"].values("A3:E7") == [
            ["Row Labels", "Sum of Amount", None, "Row Labels", "Sum of Amount"],
            ["East", 1.0, None, "East", 1.0],
            ["West", 2.0, None, "West", 2.0],
            ["(blank)", 3.0, None, "(blank)", 3.0],
            ["Grand Total", 6.0, None, "Grand Total", 6.0],
        ]
        book.save(tmp_path / "out.xlsx")
        assert book.notices == ()
        assert [t.source for t in book.pivot_tables] == ["Sheet1!A1:B1048576"] * 2
        assert _ours((tmp_path / "out.xlsx").read_bytes())[1:] == (6, 6)


def test_a_table_pointed_at_whole_columns(tmp_path):
    with xlcraft.new() as book:
        book["Sheet1"].set_values("A1", [["Region", "Amount"], ["East", 1], ["West", 2]])
        book.create_sheet("P")
        name = book["P"].add_pivot_table("Sheet1!A1:B2", "A3", rows=["Region"],
                                         values=[("Amount", "sum")])  # fmt: skip
        book["P"].change_pivot_table(name, source="Sheet1!$A:$B")
        assert book["P"].values("A4:B7")[-1] == ["Grand Total", 3.0]
        book.save(tmp_path / "out.xlsx")
        source, count, _ = _ours((tmp_path / "out.xlsx").read_bytes())
        assert (source["ref"], count) == ("A1:B1048576", 3)
