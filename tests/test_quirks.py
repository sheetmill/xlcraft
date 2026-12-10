"""``quirks=``: recalculation and pivot tables without some of Excel's quirks."""

from __future__ import annotations

import pytest
import xlrecalc

import xlcraft


def test_the_class_is_xlrecalc_s():
    assert xlcraft.Quirks is xlrecalc.Quirks


@pytest.mark.parametrize("opened", [False, True])
@pytest.mark.parametrize(
    ("quirks", "equal"),
    [(None, True), (xlcraft.Quirks.EXCEL, True),
     (xlcraft.Quirks(comparison_rounding=False), False)],
)  # fmt: skip
def test_recalculation(tmp_path, quirks, equal, opened):
    path = tmp_path / "book.xlsx"
    if opened:
        with xlcraft.new() as book:
            book.save(path)
    with xlcraft.open(path, quirks=quirks) if opened else xlcraft.new(quirks=quirks) as book:
        sheet = book.sheets[0]
        sheet.set_formula("A1", "=0.1+0.2=0.3")
        assert sheet.value("A1") is equal
        book.save(path)
    with xlcraft.open(path) as book:
        assert book.sheets[0].value("A1") is equal


def _totals(quirks: xlcraft.Quirks | None) -> list[list[object]]:
    """A table whose values come first on the columns, its outer field subtotaled by functions."""
    with xlcraft.new(quirks=quirks, on_notice="ignore") as book:
        data = book.sheets[0]
        rows = [["Cat", "Name", "Half", "Amount", "Units"]]
        rows += [[c, n, h, a, u] for a, (c, n, h, u) in enumerate(
            [("x", "a", "H1", 1), ("x", "b", "H2", 2), ("y", "a", "H1", 4), ("y", "b", "H2", 8),
             ("x", "a", "H2", 16)], start=10)]  # fmt: skip
        data.set_values("A1", rows)
        sheet = book.create_sheet("New")
        outer = xlcraft.PivotField("Cat", subtotals=("sum", "max"), subtotals_at="bottom")
        made = sheet.add_pivot_table(
            f"'{data.name}'!A1:E6", "A3", rows=["Name"], columns=[outer, "Half"],
            values=[("Amount", "sum"), ("Units", "sum")], values_position=0,
        )  # fmt: skip
        first = sheet.values("A3:Z12")
        sheet.refresh_pivot(made)
        assert sheet.values("A3:Z12") == first
        return first


def test_pivot_tables():
    """``pivot_wrong_subtotals`` (xlrecalc's capture ``pivot_values_first``)."""
    excel, right = _totals(None), _totals(xlcraft.Quirks(pivot_wrong_subtotals=False))
    assert excel == _totals(xlcraft.Quirks.EXCEL)
    assert excel != right
