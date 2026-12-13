"""Pivot tables in outline form, with fields of different forms, with three fields on an axis and
with fields but no values, refreshed through xlcraft against Excel's refreshes (xlio's captures
``pivot_outline``, ``pivot_header_labels`` and ``pivot_three_fields``, both platforms)."""

from __future__ import annotations

import shutil
from pathlib import Path

import pytest
from capture import archives
from capture.pivot_import import format_records, records

import xlcraft
from tests._onto import onto
from tests.test_pivot_options import _plain, _rows

CAPTURES = Path(__file__).parent / "captures" / "xlio"
CASES = [(suite, path.stem)
         for suite in ("pivot_outline", "pivot_header_labels", "pivot_three_fields")
         for path in sorted(
             archives.folder(CAPTURES / "files" / suite).glob("*.xlsx"))]  # fmt: skip

CASES_OF_LABELS = [case for suite, case in CASES if suite == "pivot_header_labels"]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("suite", "case"), CASES)
def test_every_form_refreshes_as_excel_s(tmp_path, suite, case, platform):
    base = tmp_path / "base.xlsx"
    shutil.copyfile(archives.folder(CAPTURES / "files" / suite) / f"{case}.xlsx", base)
    ref = archives.folder(CAPTURES / "files" / suite) / f"{case}.ref"
    with xlcraft.open(base, platform=platform, author="user", on_notice="ignore") as book:
        if ref.exists():
            block = ref.read_text(encoding="utf-8").strip()
            book["Next"].copy_range(block, onto(block))
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx", recalculate="off")
    data = (tmp_path / "out.xlsx").read_bytes()
    ours = _plain(records(data) + format_records(data))
    assert ours == _plain(_rows(platform, suite, case))


@pytest.mark.parametrize("outer", ["compact", "outline", "tabular"])
@pytest.mark.parametrize("inner", ["compact", "outline", "tabular"])
def test_row_fields_of_two_forms(outer, inner):
    """A refresh, whose layouts are Excel's (xlio's capture ``pivot_mixed_forms``, both platforms),
    leaves a build as it is."""
    path = (
        archives.folder(CAPTURES / "files" / "pivot_header_labels") / f"{CASES_OF_LABELS[0]}.xlsx"
    )
    with xlcraft.open(path, on_notice="ignore") as book:
        sheet = book.create_sheet("New")
        rows = [xlcraft.PivotField("Region", form=outer), xlcraft.PivotField("Product", form=inner)]
        made = sheet.add_pivot_table("Data!A1:F8", "A3", rows=rows, values=[("Amount", "sum")])
        before = sheet.values("A1:H60")
        assert sheet.refresh_pivot(made)
        assert sheet.values("A1:H60") == before


@pytest.mark.parametrize("position", [0, 1, None])
@pytest.mark.parametrize("form", ["compact", "outline", "tabular"])
def test_the_values_field_anywhere_on_the_rows(form, position):
    """A refresh, whose layouts are Excel's (``pivot_values_form``), leaves a build as it is."""
    path = (
        archives.folder(CAPTURES / "files" / "pivot_header_labels") / f"{CASES_OF_LABELS[0]}.xlsx"
    )
    with xlcraft.open(path, on_notice="ignore") as book:
        sheet = book.create_sheet("New")
        made = sheet.add_pivot_table(
            "Data!A1:F8", "A3", rows=["Region", "Product"], form=form, values_axis="rows",
            values_position=position, values=[("Amount", "sum"), ("Units", "sum")],
        )  # fmt: skip
        before = sheet.values("A1:H60")
        assert sheet.refresh_pivot(made)
        assert sheet.values("A1:H60") == before
