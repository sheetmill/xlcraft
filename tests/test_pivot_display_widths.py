"""The columns fitted under a pivot table's display options (capture ``pivot_display_widths``,
both platforms)."""

from __future__ import annotations

import pytest
from capture.pivot_display_widths import BOOKS, CASES, SUITE, base
from capture.pivot_label_widths import WIDE, changed, spread, widths

import xlcraft
from tests.test_pivot_label_widths import CAPTURES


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
    with xlcraft.open(path, platform=platform, on_notice="ignore") as book:
        for case in CASES:
            book["Pivot"].set_column_width(spread(case), WIDE)
            book["Data"].set(changed(case), 2 if platform == "windows" else 3)
        for case in CASES:
            book["Pivot"].refresh_pivot(case)
        book.save(path, recalculate="off")
    ours = widths(path)
    assert {c: ours[c] for c in CASES} == {c: excel[c] for c in CASES}
