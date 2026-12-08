"""What moves with the rows of ``Sheet.sort_range`` against Excel's (captures ``sort_moves``,
``sort_more`` and ``sort_state``, both platforms).

Each capture's base is built by its own script and sorted through xlcraft as Excel sorted it;
the records its script reads from Excel's workbook are read from xlcraft's and compared: the
rows' values, formulas and fills, the notes', threads' and links' places, the conditional
formats and validations, and the sheet's sort state.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest
from capture import sort_more, sort_moves, sort_state

import xlcraft

CAPTURES = Path(__file__).parent / "captures"


def _recorded(name: str, platform: str) -> list[str]:
    path = (
        CAPTURES
        / ("windows" if platform == "windows" else "")
        / (f"{name}.tsv" if platform == "windows" else f"{name}_mac.tsv")
    )
    return [
        line
        for line in path.read_text(encoding="utf-8").splitlines()
        if not line.startswith("#") and "\tstatus\t" not in line and not line.startswith("status")
    ]


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_what_moves_with_sorted_rows(tmp_path, platform):
    base = tmp_path / "base.xlsx"
    sort_moves.base(base)
    with xlcraft.open(base, platform=platform) as book:
        for name, ref in sort_moves.SHEETS.items():
            book[name].sort_range(ref, ["B"], header=True)
        book.save(tmp_path / "out.xlsx")
    ours = [
        f"{name}\t{line}" for name, lines in sort_moves.places(tmp_path / "out.xlsx").items()
        for line in lines
    ]  # fmt: skip
    assert ours == _recorded("sort_moves", platform)


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_threads_and_links_over_several_cells(tmp_path, platform):
    base = tmp_path / "base.xlsx"
    sort_more.base(base)
    with xlcraft.open(base, platform=platform) as book:
        book["whole"].sort_range("A1:D6", ["B"], header=True)
        book.save(tmp_path / "out.xlsx")
    assert sort_more.places(tmp_path / "out.xlsx") == _recorded("sort_more", platform)


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_the_sort_state_as_excel_writes_it(tmp_path, platform):
    """The key's ``ref`` is the key column's first sorted cell (the form Excel writes for a key
    given so: ``no_header``); the capture's keys given otherwise are compared without it."""
    base = tmp_path / "base.xlsx"
    sort_state.base(base)
    with xlcraft.open(base, platform=platform) as book:
        for name, case in sort_state.CASES.items():
            if case[0] == "keys":
                continue
            ref, given, header, match_case, custom = case
            keys = [
                xlcraft.SortKey(
                    cell[0], descending=descending,
                    custom_list=sort_state.MONTHS.split(",") if custom and k == 0 else None,
                )
                for k, (cell, descending) in enumerate(given)
            ]  # fmt: skip
            book[name].sort_range(ref, keys, header=header, case_sensitive=match_case)
        book.save(tmp_path / "out.xlsx")
    ours = sort_state.states(tmp_path / "out.xlsx")
    excel: dict[str, list[str]] = {}
    for line in _recorded("sort_state", platform):
        name, rest = line.split("\t", 1)
        excel.setdefault(name, []).append(rest)

    def plain(lines: list[str]) -> list[str]:
        out = []
        for line in lines:
            line = re.sub(r' xmlns:xlrd2="[^"]*"', "", line)
            out.append(re.sub(r'(<sortCondition\b[^>]*?) ref="[^"]*"', r"\1", line))
        return out

    for name, case in sort_state.CASES.items():
        if case[0] == "keys":
            continue
        assert plain(ours[name]) == plain(excel[name]), name
        first_row = int(re.findall(r"\d+", case[0])[0]) + (1 if case[2] else 0)
        refs = re.findall(r'<sortCondition\b[^>]*? ref="([^"]*)"', ours[name][0])
        assert refs == [f"{cell[0]}{first_row}" for cell, _ in case[1]], name
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        assert b"<sortState" in z.read("xl/worksheets/sheet1.xml")


def _list(book: xlcraft.Workbook) -> xlcraft.Sheet:
    sheet = book["Sheet1"]
    sheet.set_values("A1", [["Key", "Qty"], ["a", 3], ["b", 1], ["c", 2]])
    return sheet


def test_refusals_come_before_any_change(tmp_path):
    cases = [
        ("merged", lambda s: s.merge_cells("C2:C3"), xlcraft.RefusedError, "sort.merged",
         {"range": "A1:C4"}),
        ("array", lambda s: s.set_array_formula("C2:C3", "=B2:B3*2"), xlcraft.RefusedError,
         "sort.array", {"range": "A1:C4"}),
        ("table", lambda s: s.add_table("A1:B4", name="Items"), xlcraft.UnsupportedError,
         "sort.table", {"range": "A1:B3"}),  # part of the table's body (the whole: table_sort)
        ("table partly", lambda s: s.add_table("A1:B3", name="Items"), xlcraft.UnsupportedError,
         "sort.table_partial", {}),
        ("color", lambda s: None, xlcraft.UnsupportedError, "sort.color_key",
         {"keys": [xlcraft.SortKey("B", by="cell_color")]}),
    ]  # fmt: skip
    for name, prepare, error, code, given in cases:
        with xlcraft.new() as book:
            sheet = _list(book)
            prepare(sheet)
            with pytest.raises(error) as caught:
                sheet.sort_range(given.get("range", "A1:B4"), given.get("keys", ["B"]),
                                 header=True)  # fmt: skip
            assert caught.value.code == code, name
            assert [sheet.value(f"B{r}") for r in (2, 3, 4)] == [3, 1, 2], name


def test_keys_are_columns_of_the_range():
    with xlcraft.new() as book:
        sheet = _list(book)
        with pytest.raises(ValueError, match="outside"):
            sheet.sort_range("A1:B4", ["D"])
        with pytest.raises(ValueError, match="key"):
            sheet.sort_range("A1:B4", [])
        sheet.sort_range("A1:B4", [xlcraft.SortKey(2, descending=True)], header=True)
        assert [sheet.value(f"A{r}") for r in (2, 3, 4)] == ["a", "c", "b"]
