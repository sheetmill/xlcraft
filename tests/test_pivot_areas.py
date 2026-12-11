"""Pivot tables with report filters, of further shapes, and grouped by ranges, refreshed through
xlcraft against Excel's refreshes (xlio's captures ``pivot_pages``, ``pivot_shapes`` and
``pivot_group``, both platforms; ``pivot_autogroup``, Windows).

Each case's workbook (``tests/captures/xlio/files/<suite>/``: Excel's build with page fields,
xlio's base of a further shape, Excel for Mac's grouping) is opened, the changed source copied
over ``Data`` as the capture's job copies it (``Range.Copy`` of ``Next`` onto ``Data!A1``), and
the table ``PT`` refreshed through :meth:`xlcraft.Sheet.refresh_pivot`: xlrecalc's ``compute``
given the page fields' chosen items and each grouping, xlio writing what it gives. The pivot
parts and sheet ``Pivot``'s cells (each with its format resolved, for ``pivot_shapes``) are
compared with Excel's recordings, normalized as xlio's own chain test normalizes them. The cases
xlio does not write are refused before any change: page fields alone (``pivot.page_fields``),
a field grouped by hand (``pivot.grouped``).
"""

from __future__ import annotations

import shutil
from pathlib import Path

import pytest
import xlio
from capture import archives
from capture.pivot_import import format_records, records

import xlcraft
from tests.test_pivot_options import _plain, _rows

CAPTURES = Path(__file__).parent / "captures" / "xlio"
# each suite's workbooks: Excel's before the refresh, or the base xlio's module built
_BASES = {
    "pivot_pages": "*.before.xlsx", "pivot_shapes": "*.xlsx", "pivot_group": "*.grouped.xlsx",
    "pivot_totals": "*.xlsx", "pivot_fields": "*.xlsx", "pivot_filters": "*.xlsx",
    "pivot_layouts": "*.xlsx", "pivot_page_formats": "*.xlsx", "pivot_values_first": "*.xlsx",
    "pivot_combos": "*.before.xlsx", "pivot_functions": "*.before.xlsx",
    "pivot_values_rows": "*.xlsx", "pivot_col_formats": "*.xlsx",
}  # fmt: skip
# the suites refreshed as they are, no source copied over Data (as pivot_options)
_AS_THEY_ARE = {"pivot_values_rows", "pivot_col_formats"}
# the suites whose record step resolves each cell's format too (xlio's capture/pivot_formats.py)
_FORMATS = {"pivot_shapes", "pivot_layouts", "pivot_page_formats", "pivot_values_first",
            *_AS_THEY_ARE}  # fmt: skip
CASES = [
    (suite, path.name.split(".")[0])
    for suite, pattern in _BASES.items()
    for path in sorted(archives.folder(CAPTURES / "files" / suite).glob(pattern))
]
# xlio's tests/test_pivot_chain.py _REFUSED: grouped by hand; page fields alone
REFUSED = {"empty_pages": "pivot.page_fields"}


def _base(suite: str, case: str) -> Path:
    return archives.folder(CAPTURES / "files" / suite) / _BASES[suite].replace("*", case)


def _recorded(platform: str, suite: str, case: str) -> list[list[str]]:
    if case == "auto":  # xlio's capture pivot_autogroup (Windows): a ticked date field's grouping
        return _rows(platform, "pivot_autogroup", case)
    return _rows(platform, suite, case)


def _records(suite: str, data: bytes) -> list[list[str]]:
    return records(data) + (format_records(data) if suite in _FORMATS else [])


# pivot_autogroup's case is captured on Windows only
RUNS = [(s, c, p) for s, c in CASES for p in ("windows", "mac") if (c, p) != ("auto", "mac")]


@pytest.mark.parametrize(("suite", "case", "platform"), RUNS)
def test_pages_shapes_and_groups_refresh_as_excel_s(tmp_path, suite, case, platform):
    base = tmp_path / "base.xlsx"
    shutil.copyfile(_base(suite, case), base)
    with xlio.open(base) as read:
        (table,) = read["Pivot"].pivot_tables
        assert table.cache.source is not None
        ref = str(table.cache.source.ref)
    with xlcraft.open(base, platform=platform, author="user", on_notice="ignore") as book:
        if suite not in _AS_THEY_ARE:
            book["Next"].copy_range(ref, f"Data!{ref.split(':')[0]}")
        if case in REFUSED:
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                book["Pivot"].refresh_pivot("PT")
            assert caught.value.code == REFUSED[case]
            return
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx", recalculate="off")
    ours = _plain(_records(suite, (tmp_path / "out.xlsx").read_bytes()))
    theirs = _plain(_recorded(platform, suite, case))
    if case == "empty_none":  # the base's cells of its build beside the location (column D)
        ours, theirs = ([x for x in r if not x.startswith("cell\t4,")] for r in (ours, theirs))
    assert ours == theirs


def test_the_comparison_bites(tmp_path):
    """One case's refresh is not another's recording."""
    base = tmp_path / "base.xlsx"
    shutil.copyfile(_base("pivot_pages", "page"), base)
    with xlcraft.open(base, platform="windows", author="user") as book:
        book["Next"].copy_range("A1:E8", "Data!A1")
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx", recalculate="off")
    ours = _plain(records((tmp_path / "out.xlsx").read_bytes()))
    assert ours != _plain(_rows("windows", "pivot_pages", "pages"))
