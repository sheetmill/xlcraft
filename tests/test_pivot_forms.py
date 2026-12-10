"""Pivot tables in outline form, with fields of different forms, with three fields on an axis and
with fields but no values, refreshed through xlcraft against Excel's refreshes (xlio's captures
``pivot_outline``, ``pivot_header_labels`` and ``pivot_three_fields``, both platforms)."""

from __future__ import annotations

import shutil
from pathlib import Path

import pytest
from capture.pivot_import import format_records, records

import xlcraft
from tests.test_pivot_options import _plain, _rows

CAPTURES = Path(__file__).parent / "captures" / "xlio"
CASES = [(suite, path.stem)
         for suite in ("pivot_outline", "pivot_header_labels", "pivot_three_fields")
         for path in sorted((CAPTURES / "files" / suite).glob("*.xlsx"))]  # fmt: skip

CASES_OF_LABELS = [case for suite, case in CASES if suite == "pivot_header_labels"]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("suite", "case"), CASES)
def test_every_form_refreshes_as_excel_s(tmp_path, suite, case, platform):
    base = tmp_path / "base.xlsx"
    shutil.copyfile(CAPTURES / "files" / suite / f"{case}.xlsx", base)
    ref = CAPTURES / "files" / suite / f"{case}.ref"
    with xlcraft.open(base, platform=platform, author="user", on_notice="ignore") as book:
        if ref.exists():
            book["Next"].copy_range(ref.read_text(encoding="utf-8").strip(), "Data!A1")
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx", recalculate="off")
    data = (tmp_path / "out.xlsx").read_bytes()
    ours = _plain(records(data) + format_records(data))
    assert ours == _plain(_rows(platform, suite, case))


@pytest.mark.parametrize(
    "given",
    [
        # labels of a compact field sharing a column with a tabular one's
        {"rows": [xlcraft.PivotField("Region", form="tabular"), "Product", "Channel"]},
    ],
)  # fmt: skip
def test_forms_not_written_yet_are_refused_in_a_build(tmp_path, given):
    path = tmp_path / "base.xlsx"
    shutil.copyfile(CAPTURES / "files" / "pivot_header_labels" / f"{CASES_OF_LABELS[0]}.xlsx", path)
    options = {"rows": ["Region", "Product"], "values": [("Amount", "sum")], **given}
    with xlcraft.open(path) as book:
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            book["Pivot"].add_pivot_table("Data!A1:F8", "P3", **options)
        assert caught.value.code == "pivot.layout"
        assert book["Pivot"].value("P3") is None


@pytest.mark.parametrize("position", [0, 1, None])
@pytest.mark.parametrize("form", ["compact", "outline", "tabular"])
def test_the_values_field_anywhere_on_the_rows(form, position):
    """A refresh, whose layouts are Excel's (``pivot_values_form``), leaves a build as it is."""
    path = CAPTURES / "files" / "pivot_header_labels" / f"{CASES_OF_LABELS[0]}.xlsx"
    with xlcraft.open(path, on_notice="ignore") as book:
        sheet = book.create_sheet("New")
        made = sheet.add_pivot_table(
            "Data!A1:F8", "A3", rows=["Region", "Product"], form=form, values_axis="rows",
            values_position=position, values=[("Amount", "sum"), ("Units", "sum")],
        )  # fmt: skip
        before = sheet.values("A1:H60")
        assert sheet.refresh_pivot(made)
        assert sheet.values("A1:H60") == before
