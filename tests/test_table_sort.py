"""``Sheet.sort_range`` inside a table against a person's sort of a table (capture
``table_sort``, Windows: the table's filter button and Data > Sort A to Z; the Mac: the table's
own sort object, ``table_sort_list_mac.tsv``, which writes the button's form).

A sort of a table's whole body writes the table's own sort state, each key the table's column
from its header down as the filter button writes it, and none on the sheet; the rows as Excel
sorts them. Part of a table is refused (Excel sorts the whole table).
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture import table_sort

import xlcraft

CAPTURES = Path(__file__).parent / "captures"


def _excel(case: str, path: Path = CAPTURES / "windows" / "table_sort.tsv") -> list[str]:
    return [
        line.split("\t", 1)[1]
        for line in path.read_text(encoding="utf-8").splitlines()
        if line.startswith(case + "\t") and "\tstatus\t" not in line
    ]


def _plain(lines: list[str], *, key_ref: bool = True) -> list[str]:
    out = []
    for line in lines:
        if line.startswith("table\t"):  # the table's own sort state (the rest is the base's)
            found = re.search(r"<sortState\b.*?</sortState>", line)
            line = "table sortState\t" + (found[0] if found else "absent")
        if not key_ref:
            line = re.sub(r'(<sortCondition\b[^>]*?) ref="[^"]*"', r"\1", line)
        out.append(line)
    return out


@pytest.mark.parametrize("header", [True, False])
@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_a_table_sorted_as_a_person_sorts_it(tmp_path, platform, header):
    base = tmp_path / "base.xlsx"
    table_sort.base(base)
    with xlcraft.open(base, platform=platform) as book:
        for case in ("button", "keys_az"):
            book[case].sort_range("A1:C7" if header else "A2:C7", ["B"], header=header)
        book.save(tmp_path / "out.xlsx")
    ours = table_sort.states(tmp_path / "out.xlsx")
    assert _plain(ours["button"]) == _plain(_excel("button"))
    assert _plain(ours["keys_az"], key_ref=False) == _plain(_excel("keys_az"), key_ref=False)


def test_part_of_a_table_is_refused(tmp_path):
    base = tmp_path / "base.xlsx"
    table_sort.base(base)
    with xlcraft.open(base) as book:
        for ref in ("A2:B7", "A3:C7", "A1:C5"):
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                book["columns"].sort_range(ref, ["B"], header=ref.startswith("A1"))
            assert caught.value.code == "sort.table", ref
        assert book["columns"].value("B2") == 30


def test_a_table_sorted_as_the_mac_sorts_it(tmp_path):
    """The Mac's table sort object, a key on Qty from its header down (``mac-listsort``)."""
    base = tmp_path / "base.xlsx"
    table_sort.base(base)
    with xlcraft.open(base, platform="mac") as book:
        book["keys_az"].sort_range("A1:C7", ["B"], header=True)
        book.save(tmp_path / "out.xlsx")
    ours = table_sort.states(tmp_path / "out.xlsx")["keys_az"]
    assert _plain(ours) == _plain(_excel("keys_az", CAPTURES / "table_sort_list_mac.tsv"))
