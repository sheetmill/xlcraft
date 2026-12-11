"""The grand totals' two flags, against what each of Excel's controls leaves (xlrecalc's capture
``pivot_grand_totals``, both platforms).

The capture's table (Sum of Qty by Region against Item) is built through
:meth:`xlcraft.Sheet.add_pivot_table` with the flags each control means: the file's attributes
and the cells come out as Excel's.
"""

from __future__ import annotations

import json
import re
import zipfile
from pathlib import Path

import pytest
import xlio
from capture import archives
from capture.pivot_recalc_import import cells

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "xlrecalc"
# case -> (grand_totals_for_rows, grand_totals_for_columns)
ASKED = {
    "r_off": (False, False),  # Grand Totals > Off for Rows and Columns
    "r_on": (True, True),  # On for Rows and Columns
    "r_rows": (True, False),  # On for Rows Only
    "r_cols": (False, True),  # On for Columns Only
    "d_rows": (False, True),  # PivotTable Options, "Show grand totals for rows" unchecked
    "d_cols": (True, False),  # "Show grand totals for columns" unchecked
    "o_row": (False, True),  # RowGrand = False
    "o_col": (True, False),  # ColumnGrand = False
    "m_row": (False, True),  # the Mac's row grand = false
    "m_col": (True, False),  # column grand = false
}


def _recorded(case: str) -> tuple[dict[str, str], list[str]]:
    name = "pivot_grand_totals_mac.tsv" if case[0] == "m" else "windows/pivot_grand_totals.tsv"
    rows = [
        line.split("\t")
        for line in (CAPTURES / name).read_text(encoding="utf-8").splitlines()
        if line.startswith(f"{case}\t")
    ]
    flags = next(json.loads(r[3]) for r in rows if r[1] == "grand")
    return flags, ["\t".join(r[1:]) for r in rows if r[1] == "cell"]


@pytest.mark.parametrize("case", list(ASKED))
def test_the_flags_leave_the_lines_excel_leaves(tmp_path, case):
    for_rows, for_columns = ASKED[case]
    source = archives.folder(CAPTURES / "files" / "pivot_grand_totals") / "rc.xlsx"
    with xlio.open(source) as read:
        ref = next(iter(read["Pivot"].pivot_tables)).cache.source.ref
    with xlcraft.open(source, platform="mac" if case[0] == "m" else "windows") as book:
        book["Pivot"].add_pivot_table(
            f"Data!{ref}", "H3", rows=["Region"], columns=["Item"], values=[("Qty", "sum")],
            name="Built", grand_totals_for_rows=for_rows, grand_totals_for_columns=for_columns,
        )  # fmt: skip
        book.save(tmp_path / "out.xlsx", recalculate="off")
    flags, recorded = _recorded(case)
    out = (tmp_path / "out.xlsx").read_bytes()
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        parts = [z.read(n).decode() for n in z.namelist() if "pivotTables/pivotTable" in n]
    head = next(
        m[0] for p in parts if (m := re.search(r"<pivotTableDefinition\b[^>]*>", p))
        and 'name="Built"' in m[0]
    )  # fmt: skip
    assert dict(re.findall(r'\b(rowGrandTotals|colGrandTotals)="(\d)"', head)) == flags
    moved = str.maketrans("HIJKL", "ABCDE")
    ours = [
        "\t".join((kind, ref.translate(moved), *rest))
        for kind, ref, *rest in (line.split("\t") for line in cells(out))
        if ref[0] in "HIJKL"
    ]
    assert ours == recorded
