"""``Sheet.sort_range`` against Excel's Data > Sort (xlrecalc's capture ``sort_order``).

The workbook xlrecalc's capture sorted (``capture/sort_order_import.py``) is sorted through
xlcraft on the capture's platform, sheet by sheet as the capture sorted it, and every recorded
cell's formula and value compared with Excel's: the order of every type of value, descending,
case-sensitive, a custom list, two keys, a header row, left to right, and how formulas in the
sorted range move.
"""

from __future__ import annotations

import ast
import shutil
from pathlib import Path

import pytest
import xlio
from capture.sort_order_import import FILES, MONTHS, SORTS

import xlcraft
from xlcraft._refs import address

CAPTURES = Path(__file__).parent / "captures" / "xlrecalc"
PATHS = {"windows": CAPTURES / "windows" / "sort_order.tsv", "mac": CAPTURES / "sort_order.tsv"}


def _excel(platform: str) -> dict[tuple[str, str], tuple[str, object]]:
    out = {}
    for line in PATHS[platform].read_text(encoding="utf-8").splitlines():
        if line.startswith("#"):
            continue
        sheet, ref, formula, _, value = line.split("\t")
        text = ast.literal_eval(formula)
        out[sheet, ref] = (text if text == "-" else text[0], ast.literal_eval(value))
    return out


@pytest.mark.parametrize("platform", list(PATHS))
def test_sorted_as_excel_sorts(tmp_path, platform):
    path = tmp_path / "base.xlsx"
    shutil.copyfile(FILES / "sort_order.xlsx", path)
    with xlcraft.open(path, platform=platform) as book:
        for sheet, (ref, keys, header, case, custom, across) in SORTS.items():
            given = [
                xlcraft.SortKey(
                    int(cell[1:]) if across else cell[0],
                    descending=descending,
                    custom_list=MONTHS.split(",") if custom and k == 0 else None,
                )
                for k, (cell, descending) in enumerate(keys)
            ]
            book[sheet].sort_range(
                ref, given, header=header, case_sensitive=case, by_columns=across
            )
        book.save(tmp_path / "out.xlsx")
    excel = _excel(platform)
    ours = {}
    with xlio.open(tmp_path / "out.xlsx") as saved:
        for sheet in SORTS:
            read = saved.sheet(sheet)
            formulas = {(f.row, f.column): f.formula.text for f in read.formulas()}
            for c in read.cells():
                ours[sheet, address(c.row, c.column)] = (
                    formulas.get((c.row, c.column), "-"),
                    str(c.value) if isinstance(c.value, xlio.ErrorCode) else c.value,
                )
    for (sheet, ref), want in excel.items():
        got = ours.get((sheet, ref), ("-", None))
        assert got == want, (sheet, ref)
