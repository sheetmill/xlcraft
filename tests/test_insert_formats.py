"""The formats and sizes inserted rows, columns and cells take, as Excel gives them (capture
``insert_formats``, both platforms)."""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture.insert_formats import BASE, CASES, sheet_lines

import xlcraft
from xlcraft._refs import area

CAPTURES = Path(__file__).parent / "captures"
RECORDED = {"windows": "windows/insert_formats.tsv", "mac": "insert_formats_mac.tsv"}
PLATFORMS = [p for p in ("windows", "mac") if (CAPTURES / RECORDED[p]).exists()]
# the cells shifted down cut the merge, whose second cell Excel keeps, filled and empty
APART = {"cells_down": {"cell\t8,3\tNone\t0 FFFFFF00"}}


def _recorded(platform: str, case: str) -> list[str]:
    lines = (CAPTURES / RECORDED[platform]).read_text(encoding="utf-8").splitlines()
    return [x.split("\t", 1)[1] for x in lines if x.startswith(f"{case}\t")][1:]


def _plain(lines: list[str]) -> list[str]:
    """Widths left out of columns that have Excel's default one, in its platform's own units."""
    out = []
    for line in lines:
        line = line.replace("yyyy\\-mm\\-dd", "yyyy-mm-dd")
        if line.startswith("column"):
            kind, span, width, hidden, style = line.split("\t")
            first, last = span.split(":")
            width = "own" if float(width) > 15 else ""
            out += [f"{kind}\t{c}\t{width}\t{hidden}\t{style}"
                    for c in range(int(first), int(last) + 1)]  # fmt: skip
            continue
        out.append(re.sub(r"\.0+(?=\t|$)", "", line))
    return sorted(out)


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("case", list(CASES))
def test_inserted_lines_and_cells_take_formats(tmp_path, case, platform):
    ref, shift = CASES[case]
    with xlcraft.open(BASE, platform=platform) as book:
        sheet = book["Data"]
        first = ref.partition(":")[0]
        r1, c1, r2, c2 = area(ref)
        if shift is not None:
            sheet.insert_cells(ref, shift=shift)
        elif first.isdigit():
            sheet.insert_rows(int(first), r2 - r1 + 1)
        else:
            sheet.insert_columns(first, c2 - c1 + 1)
        book.save(tmp_path / "out.xlsx")
    ours = _plain(sheet_lines(tmp_path / "out.xlsx"))
    assert ours == [x for x in _plain(_recorded(platform, case)) if x not in APART.get(case, ())]
