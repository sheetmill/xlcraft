"""Frozen panes against Excel's (capture ``freeze_panes``, both platforms) and pandas'.

Each Freeze Panes case made on a sheet scrolled to A1 is made through ``freeze_panes`` on a new
workbook of the capture's platform, and the sheet's view compared with Excel's: its pane and the
selection in each pane. Freeze Top Row and Freeze First Column, on a sheet scrolled to the top, are
``"A2"`` and ``"B1"`` (their pane only: those commands keep the selection where the person had it,
a cell this call has no argument for). ``write_dataframe(freeze_panes=)`` freezes what pandas' own
writer freezes.
"""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest
from capture.freeze_panes import views

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
PATHS = {
    "windows": CAPTURES / "windows" / "freeze_panes.tsv",
    "mac": CAPTURES / "freeze_panes_mac.tsv",
}
# case -> the cell given to freeze_panes (Excel's selection, or the command's equivalent)
CASES = {"at_b2": "B2", "at_a2": "A2", "at_b1": "B1", "at_d5": "D5", "top_row": "A2",
         "first_column": "B1"}  # fmt: skip


def _excel(platform: str, case: str) -> list[str] | None:
    rows = [line.split("\t") for line in PATHS[platform].read_text(encoding="utf-8").splitlines()]
    found = [r[2] for r in rows if r[0] == case and r[1] == "view"]
    return found or None


def _panes(elements: list[str]) -> list[str]:
    """The view's pane and selections (the view's own element aside: the tab's selection)."""
    return [e for e in elements if e.startswith(("<pane", "<selection"))]


@pytest.mark.parametrize("platform", list(PATHS))
@pytest.mark.parametrize("case", list(CASES))
def test_freeze_panes_is_excel_s(tmp_path, case, platform):
    excel = _excel(platform, case)
    if excel is None:
        pytest.skip(f"not captured on {platform}: {case}")
    out = tmp_path / "out.xlsx"
    with xlcraft.new(platform=platform) as book:
        book["Sheet1"].freeze_panes(CASES[case])
        book.save(out, recalculate="off")
    ours = views(out)["Sheet1"]
    if case in ("top_row", "first_column"):  # Excel keeps the person's selection (D5) there
        assert _panes(ours)[0] == _panes(excel)[0]
    else:
        assert _panes(ours) == _panes(excel)
    assert "topLeftCell" not in ours[0]  # scrolled to A1, as Excel's view from the top


def test_unfreeze_and_a1(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        with pytest.raises(ValueError, match="middle"):
            sheet.freeze_panes("A1")
        sheet.freeze_panes("C3")
        sheet.unfreeze_panes()
        book.save(out, recalculate="off")
    assert not [e for e in views(out)["Sheet1"] if e.startswith("<pane")]


@pytest.mark.parametrize(
    ("frozen", "split"), [((1, 1), (1, 1)), ((1, 0), (1, 0)), ((2, 3), (2, 3))]
)
def test_write_dataframe_freezes_what_pandas_freezes(tmp_path, frozen, split):
    pd = pytest.importorskip("pandas")
    frame = pd.DataFrame({"a": [1, 2], "b": [3, 4]})
    reference = tmp_path / "pandas.xlsx"
    frame.to_excel(reference, sheet_name="Data", freeze_panes=frozen, startrow=2)
    expected = openpyxl.load_workbook(reference)["Data"].freeze_panes
    out = tmp_path / "out.xlsx"
    with xlcraft.new() as book:
        book.write_dataframe(frame, "Data", freeze_panes=frozen, startrow=2)
        book.save(out, recalculate="off")
    assert openpyxl.load_workbook(out)["Data"].freeze_panes == expected
    assert expected == f"{chr(65 + split[1])}{split[0] + 1}"


def test_write_dataframe_refuses_what_pandas_refuses():
    pd = pytest.importorskip("pandas")
    with xlcraft.new() as book, pytest.raises(ValueError, match="row, column"):
        book.write_dataframe(pd.DataFrame({"a": [1]}), "Data", freeze_panes=(1,))  # type: ignore[arg-type]
    with xlcraft.new() as book:
        book.write_dataframe(pd.DataFrame({"a": [1]}), "Data", freeze_panes=(0, 0))
