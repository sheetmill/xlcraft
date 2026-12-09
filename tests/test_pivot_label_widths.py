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
# outline tables are built, not refreshed yet (pivot.layout)
OUTLINE = [c for c in CASES if c.startswith("o")]
# numbers AutoFit itself fits wider than xlformat measures them (the decimal point a digit wide):
# a cell of its own takes the same width in the capture (``plain``)
NUMBERS = [c for c in CASES if c.startswith("g_")]
LABELS = [c for c in CASES if c not in NUMBERS]
# the room on a label's left, 1 to 3 units apart: the table in _layout.py is whole units measured
# by one label, the same for a bold one (xlformat's to measure)
_VERDANA = {"c2_outer", "c3_middle", "t1_columns_two", "t1_columns_second", "t1_columns_outer",
            "c1_columns_outer", "m1_columns", "c2_merged"}  # fmt: skip
_BOTH = {("c2_inner_20", "calibri11"), ("c2_inner_20", "aptos11"), ("c3_middle", "arial12"),
         *((c, "verdana10") for c in _VERDANA)}  # fmt: skip
ROOM = {
    "windows": _BOTH,
    "mac": {(c, "verdana10") for c in ("c2_inner_20", "c2_inner_36", "c3_middle")},
    "built": _BOTH | {("o3_middle", "arial12"), ("t3_middle", "arial12")}
    | {(c, "verdana10") for c in ("o2_outer", "o3_middle", "t2_outer", "t2_outer_bare",
                                  "t2_outer_plain", "t3_middle", "m2_outer", "m2_outer_bare")},
}  # fmt: skip


def _apart(request: pytest.FixtureRequest, known: bool, why: str) -> None:
    if known:
        request.applymarker(pytest.mark.xfail(strict=True, reason=why))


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
        with xlcraft.open(KEPT / f"{font}.xlsx", platform=platform, on_notice="ignore") as book:
            for case in CASES:
                if case in OUTLINE:
                    continue
                book["Pivot"].set_column_width(spread(case), WIDE)
                book["Data"].set(changed(case), 2 if platform == "windows" else 3)
            for case in CASES:
                if case not in OUTLINE:
                    book["Pivot"].refresh_pivot(case)
            book.save(saved, recalculate="off")
        return widths(saved)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("font", list(FONTS))
@pytest.mark.parametrize("case", [c for c in LABELS if c not in OUTLINE])
def test_a_refresh_fits_the_columns_excel_fits(case, font, platform, request):
    _apart(request, (case, font) in ROOM[platform], "a label's room")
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
                if case == "o1_columns":
                    continue  # outline form beside column fields: refused (its own test)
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
@pytest.mark.parametrize("case", [c for c in LABELS if c != "o1_columns"])
def test_a_build_fits_the_columns_excel_fits(case, font, request):
    _apart(request, (case, font) in ROOM["built"], "a label's room")
    ours, excel = _built(font)[case], _recorded("windows", "built")[font, case]
    if _three(case):
        ours, excel = ours[:2], excel[:2]
    assert ours == excel


def test_the_tables_stand_apart():
    """Each case's columns are its own: what one fits another does not touch."""
    starts = [first(c) for c in CASES]
    assert all(b - a == 8 for a, b in itertools.pairwise(starts))
    with xlio.open(KEPT / "calibri11.xlsx") as book:
        assert len(list(book["Pivot"].pivot_tables)) == len(CASES)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", NUMBERS)
def test_long_numbers_are_fitted_as_autofit_fits_them(case, platform, request):
    """Excel gives the table's column the width AutoFit gives the number in a cell of its own."""
    whole = case in ("g_ten_digits", "g_eleven_digits")
    _apart(request, not whole, "the decimal point a digit wide (xlformat)")
    excel = _recorded(platform, "widened")["calibri11", case]
    assert excel[1].split("\t")[1] == excel[7].split("\t")[1]
    assert _refreshed(platform, "calibri11")[case][1] == excel[1]


def test_outline_form_beside_column_fields_is_refused(tmp_path):
    """Excel heads the fields by their names there, which is not written yet."""
    path = tmp_path / "base.xlsx"
    base(path, "calibri11")
    with xlcraft.open(path) as book:
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            book["Pivot"].add_pivot_table(
                source("o1_columns"), "A3", values=[("V", "sum")], **_given("o1_columns")
            )
        assert caught.value.code == "pivot.layout"
        assert book["Pivot"].value("A3") is None
