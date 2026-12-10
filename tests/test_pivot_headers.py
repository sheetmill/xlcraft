"""Fields headed by numbers, dates and logicals, named as Excel names them (capture
``pivot_headers``, both platforms): by the text the header shows."""

from __future__ import annotations

import ast
import shutil
from pathlib import Path

import pytest
from capture.pivot_headers import BUILT, FORMATS, LAST

import xlcraft
from xlcraft._refs import address

CAPTURES = Path(__file__).parent / "captures"


def _names(platform: str, copy: str) -> list[str]:
    name = "windows/pivot_headers.tsv" if platform == "windows" else "pivot_headers_mac.tsv"
    rows = [x.split("\t") for x in (CAPTURES / name).read_text(encoding="utf-8").splitlines()]
    return [ast.literal_eval(r[4]) for r in rows if r[0] == copy]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("copy", ["again", "formatted"])
def test_fields_are_named_by_the_headers_shown(tmp_path, copy, platform):
    names = _names(platform, copy)
    assert len(names) == 20
    shutil.copyfile(BUILT, tmp_path / "in.xlsx")
    with xlcraft.open(tmp_path / "in.xlsx", platform=platform, on_notice="ignore") as book:
        if copy == "formatted":
            for c, code in FORMATS.items():
                book["Data"].format(address(1, c), number_format=code)
        sheet = book.create_sheet("New")
        for k, name in enumerate(names[1:]):  # each is a field by that name
            sheet.add_pivot_table(
                f"Data!A1:{LAST}3", address(3, 1 + 4 * k), rows=["Item"], values=[(name, "sum")]
            )
        book["Pivot"].refresh_pivot("PT")
        (table,) = [t for t in book.pivot_tables if t.name == "PT"]
        assert [f.name for f in table.rows] == ["Item"]
        assert [f.name for f in book._pivot_state().table("Pivot", "PT").fields] == names
