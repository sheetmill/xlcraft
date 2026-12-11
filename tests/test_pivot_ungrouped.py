"""Grouped pivot tables refreshed after their source no longer fits the grouping, which Excel then
removes without a message (xlio's capture ``pivot_group_changes``, both platforms)."""

from __future__ import annotations

import re
import shutil
import warnings
from pathlib import Path

import pytest
from capture import archives
from capture.pivot_import import driven_records

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "xlio"
FILES = archives.folder(CAPTURES / "files" / "pivot_group_changes")
CASES = sorted(p.stem for p in FILES.glob("*.xlsx"))


def _recorded(platform: str, case: str) -> list[str]:
    name = "windows/pivot_group_changes.tsv" if platform == "windows" else "pivot_group_changes.tsv"
    lines = (CAPTURES / name).read_text(encoding="utf-8").splitlines()
    return [x.split("\t", 1)[1] for x in lines if x.startswith(f"{case}\t")]


def _values(lines: list[str]) -> list[tuple[str, str]]:
    """The cells of the pivot table's sheet: where, and the value."""
    cells = [x.split("\t") for x in lines if x.startswith("cell\t")]
    return sorted((c[1].rpartition("!")[2], c[2]) for c in cells if c[2] != "None")


def _fields(lines: list[str]) -> list[list[str]]:
    """The fields of the cache, and those on each axis of the table."""
    out = []
    for line in lines:
        if "pivotCacheDefinition" in line[:60] and line.startswith("part\t"):
            out.append(re.findall(r'<cacheField name="([^"]*)"', line))
        if "pivotTables/" in line[:40]:
            out += [re.findall(r'<field x="(-?\d+)"/>', m[0])
                    for m in re.finditer(r"<(row|col)Fields.*?</\1Fields>", line)]  # fmt: skip
    return out


def test_every_case():
    assert len(CASES) > 50


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", CASES)
def test_refreshed_as_excel_refreshes_it(tmp_path, case, platform):
    shutil.copyfile(FILES / f"{case}.xlsx", tmp_path / "in.xlsx")
    with (
        warnings.catch_warnings(),
        xlcraft.open(tmp_path / "in.xlsx", platform=platform, author="user") as book,
    ):
        warnings.simplefilter("ignore", xlcraft.EditNoticeWarning)
        if case == "blank_numbers_text":  # Excel then saves a file it may not open
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                book["Pivot"].refresh_pivot("PT")
            assert caught.value.code == "pivot.grouped"
            return
        before = _fields(driven_records((tmp_path / "in.xlsx").read_bytes()))[0]
        book["Pivot"].refresh_pivot("PT")
        notices = [n for n in book.notices if n.code == "pivot.ungrouped"]
        book.save(tmp_path / "out.xlsx", recalculate="off")
    ours, excel = driven_records((tmp_path / "out.xlsx").read_bytes()), _recorded(platform, case)
    assert _values(ours) == _values(excel)
    assert _fields(ours) == _fields(excel)
    removed = len(_fields(ours)[0]) < len(before)
    if removed:
        (notice,) = notices
        assert notice.outcome == "changed"
        assert notice.context["fields"] in ("Date", "Num", "Item", "Amount")
