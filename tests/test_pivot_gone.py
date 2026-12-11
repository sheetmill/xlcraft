"""Pivot tables refreshed where an item they name leaves, where dates and numbers head the columns
and the report filters, and with formats of their own beside the values field on the rows (xlio's
captures ``pivot_items_gone``, ``pivot_label_formats`` and ``pivot_formats_rows``, both
platforms)."""

from __future__ import annotations

import re
import shutil

import pytest
from capture import archives
from capture.pivot_import import GONE, format_records, records

import xlcraft
from tests.test_pivot_options import CAPTURES, _plain, _rows

CASES = [
    (suite, path.stem)
    for suite in GONE
    if suite != "pivot_source_driven"
    for path in sorted(archives.folder(CAPTURES / "files" / suite).glob("*.xlsx"))
]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("suite", "case"), CASES)
def test_refreshed_as_excel_refreshes_it(tmp_path, suite, case, platform):
    base = tmp_path / "base.xlsx"
    shutil.copyfile(archives.folder(CAPTURES / "files" / suite) / f"{case}.xlsx", base)
    with xlcraft.open(base, platform=platform, author="user", on_notice="ignore") as book:
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx", recalculate="off")
    data = (tmp_path / "out.xlsx").read_bytes()
    excel = _rows(platform, suite, case)
    if suite == "pivot_formats_rows":  # cells alone, their borders after their formats
        excel = [r[:-1] if r[0] == "cell" else r for r in excel]
        ours = [r for r in records(data) if r[0] == "part"] + format_records(data)
    else:
        ours = records(data)
    if suite == "pivot_items_gone":  # Excel numbers the base's one custom format anew
        ours = [[re.sub(r'numFmtId="165"|\b165(?=:)', _one, f) for f in r] for r in ours]
    assert _plain(ours) == _plain(excel)


def _one(m: re.Match[str]) -> str:
    return m[0].replace("165", "164")
