"""The columns fitted under a pivot table's display options (capture ``pivot_display_widths``,
both platforms)."""

from __future__ import annotations

import pytest
from capture.pivot_display_widths import BOOKS, CASES, SUITE, base
from capture.pivot_label_widths import WIDE, changed, spread, widths

import xlcraft
from tests.test_pivot_label_widths import CAPTURES

# labels merged with the field headers hidden, which xlio does not lay out yet
MERGED = {"m1_columns", "c2_merged", "m2_headers", "m2_outer", "m2_outer_bare", "m2_inner"}


def _recorded(platform, option, font):
    name = f"windows/{SUITE}.tsv" if platform == "windows" else f"{SUITE}_mac.tsv"
    out = {}
    for line in (CAPTURES / name).read_text(encoding="utf-8").splitlines():
        row = line.split("\t")
        if row[:2] == [option, font]:
            out.setdefault(row[2], []).append("\t".join(row[3:]))
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("option", "font"), BOOKS)
def test_the_columns_are_fitted_as_excel_fits_them(tmp_path, option, font, platform):
    path = tmp_path / "book.xlsx"
    base(path, option, font)
    excel = _recorded(platform, option, font)
    cases = [c for c in CASES if option != "no_headers" or c not in MERGED]
    with xlcraft.open(path, platform=platform, on_notice="ignore") as book:
        for case in cases:
            book["Pivot"].set_column_width(spread(case), WIDE)
            book["Data"].set(changed(case), 2 if platform == "windows" else 3)
        for case in cases:
            book["Pivot"].refresh_pivot(case)
        book.save(path, recalculate="off")
    ours = widths(path)
    assert {c: ours[c] for c in cases} == {c: excel[c] for c in cases}
