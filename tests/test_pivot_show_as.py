"""Each Show Values As form's number format, against Excel's (capture ``pivot_show_as_formats``).

Each table of the capture's workbook is built through :meth:`xlcraft.Sheet.add_pivot_table` at its
place over the same source, its form given through :class:`xlcraft.PivotValue`; the data field's
element, the values and their number formats come out as Excel for Windows recorded them.
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path
from typing import Any

import pytest
from capture.pivot_show_as_formats import BASE, CASES, STEP, SUITE, tables

import xlcraft
from xlcraft import PivotValue

RECORDED = Path(__file__).parent / "captures" / "windows" / f"{SUITE}.tsv"
# the job's names (the object model's) of xlrecalc's forms, where they differ
FORMS = {
    "percent_of_total": "percent_of_grand_total",
    "percent_of_row": "percent_of_row_total",
    "percent_of_column": "percent_of_column_total",
    "percent_of_parent_row": "percent_of_parent_row_total",
    "percent_of_parent_column": "percent_of_parent_column_total",
    "percent_of_parent": "percent_of_parent_total",
    "percent_running_total": "percent_running_total_in",
    "running_total": "running_total_in",
    "rank_ascending": "rank_smallest_to_largest",
    "rank_descending": "rank_largest_to_smallest",
}


def _recorded(case: str) -> list[str]:
    return [
        line.split("\t", 1)[1]
        for line in RECORDED.read_text(encoding="utf-8").splitlines()
        if line.startswith((f"{case}\tdataField", f"{case}\tcell"))
    ]


def _value(case: str) -> PivotValue:
    field, settings = CASES[case]
    given: dict[str, Any] = {}
    for s in settings:
        if "calculation" in s:
            given["show_as"] = FORMS.get(s["calculation"], s["calculation"])
            given.pop("number_format", None)  # a form given after a format replaces it
        if "base_field" in s:
            given["base_field"] = s["base_field"]
        if "base_item" in s:
            given["base_item"] = s["base_item"].strip("()")
        if "number_format" in s:
            given["number_format"] = s["number_format"]
    return PivotValue(field, "sum", **given)


@pytest.mark.parametrize("case", list(CASES))
def test_each_form_takes_the_number_format_excel_gives_it(tmp_path, case):
    path = tmp_path / "base.xlsx"
    shutil.copyfile(BASE, path)
    at = f"A{3 + list(CASES).index(case) * STEP}"
    with xlcraft.open(path, platform="windows", author="user", on_notice="ignore") as book:
        book["Pivot"].add_pivot_table(
            "Data!A1:D9", at, rows=["Region"], columns=["Product"], values=[_value(case)], name=case
        )
        book.save(tmp_path / "out.xlsx", recalculate="off")
    ours = tables((tmp_path / "out.xlsx").read_bytes())[case]
    excel = _recorded(case)
    if case == "format_after":  # a custom format's id is the workbook's own
        ours, excel = ([re.sub(r'"16\d"|\b16\d:', "*", x) for x in got] for got in (ours, excel))
    assert ours == excel
