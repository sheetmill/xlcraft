"""A refreshed pivot table's columns fitted as Excel fits them (xlio's capture ``pivot_widths``).

``pivot_refresh``'s ``basic`` workbook, refreshed through xlcraft as the capture refreshed it
(with a long text above the table, or from a narrower source), its sheet ``Pivot``'s columns and
the table's place compared with Excel's: every column the table covers fitted to its own cells;
a column it leaves keeps its width as stored.
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path

import pytest
from capture import archives
from capture.pivot_import import (
    FIT_CHANGES,
    FIT_LONG,
    WIDTHS_LONG,
    WIDTHS_NARROW,
    fit_base,
    widths_records,
)

import xlcraft
from tests._onto import onto

CAPTURES = Path(__file__).parent / "captures" / "xlio"
BASE = archives.folder(CAPTURES / "files" / "pivot_refresh") / "basic.before.xlsx"
CASES = ("refresh_above", "refresh_narrower")


def _excel(platform: str, case: str) -> list[list[str]]:
    path = CAPTURES / ("windows" if platform == "windows" else "") / "pivot_widths.tsv"
    return [
        line.split("\t")[1:]
        for line in path.read_text(encoding="utf-8").splitlines()
        if line.startswith(case + "\t")
    ]


@pytest.mark.parametrize("every", [False, True])
@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", CASES)
def test_a_refreshed_pivot_s_columns_are_fitted(tmp_path, case, platform, every):
    """Refreshed by ``refresh_pivot`` or, ``every``, by ``Workbook.refresh_pivots``."""
    path = tmp_path / "base.xlsx"
    shutil.copyfile(BASE, path)
    with xlcraft.open(path, platform=platform) as book:
        if case == "refresh_above":
            book["Pivot"].set("A1", WIDTHS_LONG)
        else:
            book["Next"].set_values("A1", WIDTHS_NARROW)
        book["Next"].copy_range("A1:D9", onto("A1:D9"))
        if every:
            book.refresh_pivots()
        else:
            book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx")
    ours = widths_records((tmp_path / "out.xlsx").read_bytes())
    excel = _excel(platform, case)
    assert ours[0] == excel[0]  # the table's place
    covered = re.search(r'ref="A3:([A-Z])', excel[0][2])
    assert covered is not None
    last = ord(covered[1]) - 64
    ours_cols = {int(c[1]): c[2] for c in ours[1:]}
    for _, index, xml in excel[1:]:
        if int(index) <= last:
            assert ours_cols[int(index)] == xml, index
    before = {int(c[1]): c[2] for c in widths_records(BASE.read_bytes())[1:]}
    for index, xml in ours_cols.items():
        if index > last:
            assert xml == before[index], index  # a column the table leaves keeps its width


def _fit_excel(platform: str, case: str) -> set[tuple[str, ...]]:
    path = CAPTURES / ("windows" if platform == "windows" else "") / "pivot_fit.tsv"
    return {
        tuple(line.split("\t")[1:])
        for line in path.read_text(encoding="utf-8").splitlines()
        if line.startswith(case + "\t") and line.split("\t")[1] != "style"
    }


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(FIT_CHANGES))
def test_other_styles_and_headers_off_fit_as_excel(tmp_path, case, platform):
    """xlio's capture ``pivot_fit``: longer labels refreshed into a table of another style."""
    path = tmp_path / "base.xlsx"
    path.write_bytes(fit_base(BASE.read_bytes(), case))
    with xlcraft.open(path, platform=platform) as book:
        book["Next"].set_values("A1", FIT_LONG)
        book["Next"].copy_range("A1:D9", onto("A1:D9"))
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx")
    ours = {tuple(r) for r in widths_records((tmp_path / "out.xlsx").read_bytes())}
    assert ours == _fit_excel(platform, case)


def test_a_pivot_built_on_long_labels_fits_as_excel(tmp_path):
    """``pivot_fit``'s ``build`` (Windows): built at A3 on the longer labels."""
    from openpyxl import Workbook

    path = tmp_path / "base.xlsx"
    wb = Workbook()  # Calibri 11, as xlio's XlsxWriter base
    wb.active.title = "Data"
    for row in FIT_LONG:
        wb.active.append(row)
    wb.create_sheet("Pivot")
    wb.save(path)
    with xlcraft.open(path) as book:
        book["Pivot"].add_pivot_table(
            "Data!A1:D9", "A3", rows=["Region"], columns=["Product"], values=[("Amount", "sum")],
            name="PT",
        )  # fmt: skip
        book.save(tmp_path / "out.xlsx")
    ours = {tuple(r) for r in widths_records((tmp_path / "out.xlsx").read_bytes())}
    assert ours == _fit_excel("windows", "build")


# xlio's capture/pivot_refresh.py BASIC: the source pivot_widths' build_above builds from
BASIC = [
    ["Region", "Product", "Amount", "Units"],
    ["East", "Apple", 10, 1], ["East", "Banana", 20, 2], ["West", "Apple", 30, 3],
    ["West", "Cherry", 40, 4], ["North", "Banana", 50, 5], ["North", "Cherry", 60, 6],
    ["East", "Cherry", 70, 7], ["West", "Banana", 80, 8],
]  # fmt: skip


def test_a_built_pivot_s_columns_are_fitted(tmp_path):
    """``build_above`` (Windows): built at A3 under a long text in B1, which is not measured."""
    from openpyxl import Workbook

    path = tmp_path / "base.xlsx"
    wb = Workbook()  # Calibri 11, as xlio's XlsxWriter base
    data = wb.active
    data.title = "Data"
    for row in BASIC:
        data.append(row)
    wb.create_sheet("Pivot")["B1"] = WIDTHS_LONG
    wb.save(path)
    with xlcraft.open(path) as book:
        made = book["Pivot"].add_pivot_table(
            "Data!A1:D9", "A3", rows=["Region"], columns=["Product"], values=[("Amount", "sum")],
            name="PT",
        )  # fmt: skip
        assert made == "PT"
        book.save(tmp_path / "out.xlsx")
    ours = widths_records((tmp_path / "out.xlsx").read_bytes())
    assert ours == _excel("windows", "build_above")


def test_a_pivot_destination_in_use_is_refused(tmp_path):
    """Capture ``pivot_destination``: over a value, a table, a merge or a pivot table."""
    base = archives.folder(CAPTURES / "files" / "pivot_refresh") / "basic.before.xlsx"
    for prepare, cell in (
        (lambda s: s.set("I5", "in the way"), "H3"),
        (lambda s: s.merge_cells("I5:J5"), "H3"),
        (lambda s: None, "B5"),  # over PT
    ):
        path = tmp_path / "b.xlsx"
        shutil.copyfile(base, path)
        with xlcraft.open(path) as book:
            prepare(book["Pivot"])
            with pytest.raises(xlcraft.RefusedError) as caught:
                book["Pivot"].add_pivot_table(
                    "Data!A1:D9", cell, rows=["Region"], columns=["Product"],
                    values=[("Amount", "sum")],
                )  # fmt: skip
            assert caught.value.code == "pivot.destination", cell


def test_add_pivot_table_refusals_and_functions(tmp_path):
    base = archives.folder(CAPTURES / "files" / "pivot_refresh") / "basic.before.xlsx"
    path = tmp_path / "b.xlsx"
    shutil.copyfile(base, path)
    common = {"rows": ["Region"], "columns": ["Product"], "values": [("Amount", "sum")]}
    with xlcraft.open(path) as book:
        sheet = book["Pivot"]
        with pytest.raises(xlcraft.RefusedError) as refused:  # capture pivot_field_formats
            sheet.add_pivot_table(
                "Data!A1:D9", "H3", **{**common, "rows": [xlcraft.PivotField(  # type: ignore[arg-type]
                    "Region", number_format="0.00")]},
            )  # fmt: skip
        assert refused.value.code == "pivot.number_format"
        with pytest.raises(ValueError, match="report filter"):
            sheet.add_pivot_table(
                "Data!A1:D9", "H3",
                **{**common, "rows": [xlcraft.PivotField("Region", page_items="East")]},  # type: ignore[arg-type]
            )  # fmt: skip
        with pytest.raises(ValueError, match="no field"):
            sheet.add_pivot_table("Data!A1:D9", "H3", **{**common, "rows": ["Nope"]})
        name = sheet.add_pivot_table(
            "Data!A1:D9", "H3", rows=["Region"], values=[("Amount", "average")]
        )
        assert sheet.value("H3") == "Row Labels"
        assert sheet.value("I3") == "Average of Amount"
        assert book["Pivot"].refresh_pivot(name).startswith("H3")
        book.save(tmp_path / "out.xlsx")


def test_a_refresh_that_leaves_no_column():
    """Every record on an item filtered out of the columns: no columns to fit, and no error."""
    with xlcraft.new() as book:
        data = book["Sheet1"]
        data.set_values("A1", [["Item", "Year", "Units"], ["a", 2023, 10], ["b", 2024, 20]])
        year = xlcraft.PivotField("Year", hidden_items=2024)
        sheet = book.create_sheet("P")
        sheet.add_pivot_table(
            "Sheet1!A1:C3", "A3", rows=["Item"], columns=[year], values=[("Units", "sum")],
            form="tabular", grand_totals_for_rows=False, name="PT",
        )  # fmt: skip
        data.set("B2", 2024)
        assert sheet.refresh_pivot("PT") == "A3:A5"
