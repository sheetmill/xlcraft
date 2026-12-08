"""Rows and columns grouped, ungrouped, collapsed and expanded, against Excel's.

Capture ``outline``, both platforms: each case made through xlcraft on a new workbook of the
capture's platform and compared with Excel's records (the sheet's outline levels, its ``<col>``
elements and rows), row spans and descents aside.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture.outline import CASES, COLUMNS, GROUP, HIDE, ROWS, SHOW, UNGROUP, outline

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
PATHS = {"windows": CAPTURES / "windows" / "outline.tsv", "mac": CAPTURES / "outline_mac.tsv"}


def _call(sheet: xlcraft.Sheet, cells: str, keys: list) -> None:
    first, _, last = cells.partition(":")
    last = last or first
    if keys in (HIDE, SHOW):
        rows = first.startswith("A")
        line = re.sub(r"\D", "", first) if rows else re.sub(r"\d", "", first)
        method = ("expand_" if keys == SHOW else "collapse_") + ("rows" if rows else "columns")
        getattr(sheet, method)(line)
    elif keys[:1] == ROWS[:1]:
        span = (int(re.sub(r"\D", "", first)), int(re.sub(r"\D", "", last)))
        (sheet.group_rows if keys[-2:] == GROUP else sheet.ungroup_rows)(span)
    else:
        assert keys[:1] == COLUMNS[:1]
        span = (re.sub(r"\d", "", first), re.sub(r"\d", "", last))
        (sheet.group_columns if keys[-2:] == GROUP else sheet.ungroup_columns)(span)
    assert keys[-2:] in (GROUP, UNGROUP) or keys in (HIDE, SHOW)


def _comparable(lines: list[str]) -> list[str]:
    out = []
    for line in lines:
        line = re.sub(r' spans="[^"]*"| x14ac:dyDescent="[^"]*"', "", line)
        if line.startswith("row\t") and re.fullmatch(r'row\t<row r="\d+">', line):
            continue  # a row with nothing of its own
        out.append(line)
    return out


def _excel(platform: str, case: str) -> list[str]:
    rows = [ln.split("\t", 1) for ln in PATHS[platform].read_text(encoding="utf-8").splitlines()]
    return [r[1] for r in rows if r[0] == case and not r[1].startswith("status")]


@pytest.mark.parametrize("platform", list(PATHS))
@pytest.mark.parametrize("case", list(CASES))
def test_outline_is_excel_s(tmp_path, case, platform):
    out = tmp_path / "out.xlsx"
    with xlcraft.new(platform=platform) as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [[f"row {r}"] for r in range(1, 11)])
        sheet.set_values("B1", [[f"col {c}" for c in "BCDEF"]])
        for cells, keys in CASES[case]:
            _call(sheet, cells, keys)
        book.save(out, recalculate="off")
    assert _comparable(outline(out)["Sheet1"]) == _comparable(_excel(platform, case))


def test_eight_levels_at_most_and_ungroup_needs_a_group():
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        with pytest.raises(ValueError, match="grouped"):
            sheet.ungroup_rows(3)
        for _ in range(7):
            sheet.group_rows((2, 9))
        with pytest.raises(xlcraft.RefusedError) as caught:
            sheet.group_rows((2, 9))
        assert caught.value.code == "outline.levels"


LEVELS = CAPTURES / "windows" / "outline_levels.tsv"


@pytest.mark.parametrize("case", ["rows_1", "rows_2", "rows_1_then_3", "columns_1"])
def test_show_outline_levels_is_excel_s(tmp_path, case):
    from capture.outline import LEVELS as SHOWS

    out = tmp_path / "out.xlsx"
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [[f"row {r}"] for r in range(1, 11)])
        sheet.group_rows((2, 9))
        sheet.group_rows((3, 5))
        sheet.group_columns(("C", "E"))
        for rows, columns in SHOWS[case]:
            sheet.show_outline_levels(rows=rows, columns=columns)
        book.save(out, recalculate="off")
    rows = [ln.split("\t", 1) for ln in LEVELS.read_text(encoding="utf-8").splitlines()]
    excel = [r[1] for r in rows if r[0] == case and not r[1].startswith("status")]
    assert _comparable(outline(out)["Sheet1"]) == _comparable(excel)
