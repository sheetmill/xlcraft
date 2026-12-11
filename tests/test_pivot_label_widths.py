"""The columns fitted to a pivot table, against Excel's (capture ``pivot_label_widths``, both
platforms, eight Normal fonts).

Refreshes: the workbook Excel for Windows saved, every table's columns set wide, a value of each
source changed and every table refreshed through xlcraft, as the capture's ``widened`` copy was
made. Builds: each table made through :meth:`xlcraft.Sheet.add_pivot_table` over the capture's
source, against the ``built`` copy.
"""

from __future__ import annotations

import functools
import itertools
import tempfile
from pathlib import Path
from typing import Any

import pytest
import xlio
from capture import archives
from capture.pivot_label_widths import (
    CASES,
    FONTS,
    KEPT,
    SUITE,
    WIDE,
    base,
    changed,
    first,
    source,
    spread,
    widths,
)

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
NUMBERS = [c for c in CASES if c.startswith("g_")]
LABELS = [c for c in CASES if c not in NUMBERS]


@functools.cache
def _recorded(platform: str, copy: str) -> dict[tuple[str, str], list[str]]:
    name = f"windows/{SUITE}.tsv" if platform == "windows" else f"{SUITE}_mac.tsv"
    out: dict[tuple[str, str], list[str]] = {}
    for line in (CAPTURES / name).read_text(encoding="utf-8").splitlines():
        row = line.split("\t")
        if len(row) == 5 and row[1] == copy:
            out.setdefault((row[0], row[2]), []).append(f"{row[3]}\t{row[4]}")
    return out


@functools.cache
def _refreshed(platform: Any, font: str) -> dict[str, list[str]]:
    with tempfile.TemporaryDirectory() as scratch:
        saved = Path(scratch) / "out.xlsx"
        with xlcraft.open(
            archives.workbook(KEPT / f"{font}.xlsx"), platform=platform, on_notice="ignore"
        ) as book:
            for case in CASES:
                book["Pivot"].set_column_width(spread(case), WIDE)
                book["Data"].set(changed(case), 2 if platform == "windows" else 3)
            for case in CASES:
                book["Pivot"].refresh_pivot(case)
            book.save(saved, recalculate="off")
        return widths(saved)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("font", list(FONTS))
@pytest.mark.parametrize("case", LABELS)
def test_a_refresh_fits_the_columns_excel_fits(case, font, platform):
    assert _refreshed(platform, font)[case] == _recorded(platform, "widened")[font, case]


def _given(case: str) -> dict[str, Any]:
    """The case's table in xlcraft's words."""
    c = CASES[case]
    given: dict[str, Any] = {"rows": [n for n, _ in c["rows"]],
                             "columns": [n for n, _ in c["columns"]]}  # fmt: skip
    for setting in c["settings"]:
        if "row_axis_layout" in setting:
            given["form"] = setting["row_axis_layout"]
        if "merge_labels" in setting:
            given["merge_labels"] = True
        if "style" in setting:
            given["style"] = setting["style"]
        if "field" in setting:
            own = ({"subtotals": False} if setting.get("subtotals") == []
                   else {"subtotals_at": setting["subtotal_location"]})  # fmt: skip
            given["rows"] = [
                xlcraft.PivotField(n, **own) if n == setting["field"] else n for n in given["rows"]
            ]
    return given


@functools.cache
def _built(font: str) -> dict[str, list[str]]:
    with tempfile.TemporaryDirectory() as scratch:
        path, saved = Path(scratch) / "base.xlsx", Path(scratch) / "out.xlsx"
        base(path, font)
        with xlcraft.open(path, platform="windows", on_notice="ignore") as book:
            for case in LABELS:
                value = xlcraft.PivotValue("V", "sum", name=None if _three(case) else "S")
                at = spread(case).split(":")[0] + "3"
                book["Pivot"].add_pivot_table(
                    source(case), at, values=[value], name=case, **_given(case)
                )
            book.save(saved, recalculate="off")
        return widths(saved)


def _three(case: str) -> bool:
    """Three row fields in outline or tabular form: the second's column keeps the width of the
    value field, named as Excel names it first (the capture renames it last)."""
    return len(CASES[case]["rows"]) == 3 and case[0] != "c"


@pytest.mark.parametrize("font", list(FONTS))
@pytest.mark.parametrize("case", LABELS)
def test_a_build_fits_the_columns_excel_fits(case, font):
    ours, excel = _built(font)[case], _recorded("windows", "built")[font, case]
    if _three(case):
        ours, excel = ours[:2], excel[:2]
    assert ours == excel


def test_the_tables_stand_apart():
    """Each case's columns are its own: what one fits another does not touch."""
    starts = [first(c) for c in CASES]
    assert all(b - a == 8 for a, b in itertools.pairwise(starts))
    with xlio.open(archives.workbook(KEPT / "calibri11.xlsx")) as book:
        assert len(list(book["Pivot"].pivot_tables)) == len(CASES)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", NUMBERS)
def test_long_numbers_are_fitted_as_autofit_fits_them(case, platform):
    """Excel gives the table's column the width AutoFit gives the number in a cell of its own."""
    excel = _recorded(platform, "widened")["calibri11", case]
    assert excel[1].split("\t")[1] == excel[7].split("\t")[1]
    assert _refreshed(platform, "calibri11")[case][1] == excel[1]
