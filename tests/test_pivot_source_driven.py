"""Pivot tables something drives, refreshed after their source renamed a header or gained a column
(xlio's capture ``pivot_source_driven``, both platforms).

Each case's base (a slicer, a timeline, a filter, calculated items or fields, a grouping, a sort by
values or a value shown as another) has a header renamed through xlcraft, the driving field's,
another one's or the value field's, or a column inserted second; then the table is refreshed, and
its parts and cells are compared with Excel's recordings.
"""

from __future__ import annotations

import re
import shutil

import pytest
from capture import archives
from capture.pivot_import import driven_records

import xlcraft
from tests.test_pivot_driven import CAPTURES, _plain, _recorded

SUITE = "pivot_source_driven"
# the header cells renamed: the driving field's, another's, the value field's
HEADERS = {
    "slicer": ("A1", "C1", "E1"),
    "timeline": ("D1", "C1", "E1"),
    "label": ("A1", "C1", "E1"),
    "value": ("A1", "C1", "E1"),
    "calc_item": ("A1", "B1", "D1"),
    "calc_sorted": ("A1", "B1", "D1"),
    "calc_field": ("C1", "G1", "D1"),
    "dates": ("A1", "B1", "C1"),
    "numbers": ("B1", "A1", "C1"),
    "by_hand": ("B1", "A1", "C1"),
    "sorted": ("A1", "B1", "D1"),
    "running": ("A1", "B1", "D1"),
    "percent_of": ("A1", "B1", "D1"),
    "of_total": ("A1", "B1", "D1"),
}
CHANGES = ("own", "other", "data", "insert")
SLICED = {"slicer", "timeline", "label", "value"}  # a column inserted would move their slicer


def _rounded(lines):
    """Cells' numbers to 15 digits: a total's last bit depends on the order it is added up in."""

    def number(m):
        return f"\t{float(m[1]):.15g}\tn\t"

    return [re.sub(r"\t(-?[\d.]+(?:e-?\d+)?)\tn\t", number, x) for x in lines]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("change", CHANGES)
@pytest.mark.parametrize("base", HEADERS)
def test_a_source_changed_beside_what_drives_the_table(tmp_path, base, change, platform):
    case = f"{base}_{change}"
    shutil.copyfile(
        archives.folder(CAPTURES / "files" / SUITE) / f"{case}.xlsx", tmp_path / "in.xlsx"
    )
    with xlcraft.open(
        tmp_path / "in.xlsx", platform=platform, author="user", on_notice="ignore"
    ) as book:
        data = book["Data"]
        if change == "insert" and base in SLICED:
            with pytest.raises(xlcraft.UnsupportedError):
                data.insert_columns("B")
            return
        if change == "insert":
            data.insert_columns("B")
            # as Excel's takes it from the column at its left
            data.format("B2:B20", number_format=data.cell_format("A2").number_format)
            data.set_values("B1", [["New"], [5], [6]])
        else:
            data.set(HEADERS[base][CHANGES.index(change)], "Renamed")
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx", recalculate="off")
    ours = driven_records((tmp_path / "out.xlsx").read_bytes())
    excel = _recorded(platform, SUITE, case)
    assert _plain(_rounded(ours), case) == _plain(_rounded(excel), case)
