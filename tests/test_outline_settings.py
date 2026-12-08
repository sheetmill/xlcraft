"""``Sheet.set_outline_settings`` against Excel's Outline Settings (capture ``outline_settings``).

Each case is made through xlcraft on a new workbook of the capture's platform, as the capture made
it (lines grouped and their detail hidden or shown, the summaries' side set in the case's order),
and the sheet's outline records compared with Excel's as ``test_outline`` compares them.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from capture.outline import outline
from capture.outline_settings import CASES

import xlcraft
from tests.test_outline import _comparable

CAPTURES = Path(__file__).parent / "captures"
PATHS = {
    "windows": CAPTURES / "windows" / "outline_settings.tsv",
    "mac": CAPTURES / "outline_settings_mac.tsv",
}


def _excel(platform: str, case: str) -> list[str]:
    rows = [ln.split("\t", 1) for ln in PATHS[platform].read_text(encoding="utf-8").splitlines()]
    return [r[1] for r in rows if r[0] == case and not r[1].startswith("status")]


def _step(sheet: xlcraft.Sheet, kind: str, arg: str) -> None:
    if kind == "group":
        first, last = arg.split(":")
        if first.isdigit():
            sheet.group_rows((int(first), int(last)))
        else:
            sheet.group_columns((first, last))
    elif kind in ("hide", "show"):
        rows = arg.startswith("A")
        line = arg[1:] if rows else arg.rstrip("0123456789")
        prefix = "expand_" if kind == "show" else "collapse_"
        getattr(sheet, prefix + ("rows" if rows else "columns"))(line)
    elif kind == "row":
        sheet.set_outline_settings(summary_below=arg == "below")
    else:
        sheet.set_outline_settings(summary_right=arg == "right")


# waiting on xlio: set_outline_properties back to the defaults leaves <sheetPr></sheetPr>, which
# Excel removes (requested); the case passes once xlio drops the emptied element
WAITING = {"back_below"}


@pytest.mark.parametrize("platform", list(PATHS))
@pytest.mark.parametrize(
    "case",
    [
        pytest.param(c, marks=pytest.mark.xfail(strict=True, reason="xlio leaves <sheetPr/>"))
        if c in WAITING
        else c
        for c in CASES
    ],
)
def test_outline_settings_are_excel_s(tmp_path, case, platform):
    out = tmp_path / "out.xlsx"
    with xlcraft.new(platform=platform) as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [[f"row {r}"] for r in range(1, 11)])
        sheet.set_values("B1", [[f"col {c}" for c in "BCDEF"]])
        for kind, arg in CASES[case]:
            _step(sheet, kind, arg)
        book.save(out, recalculate="off")
    assert _comparable(outline(out)["Sheet1"]) == _comparable(_excel(platform, case))
