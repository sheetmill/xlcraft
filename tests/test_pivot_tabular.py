"""Pivot tables in tabular form refreshed through xlcraft against Excel's refreshes (xlio's
captures ``pivot_tabular`` and ``pivot_tabular_formats``, both platforms).

Each case's base (``tests/captures/xlio/files/<suite>/``, built by xlio's own module) has the
range ``<case>.ref`` copied from ``Next`` over ``Data`` and its table ``PT`` refreshed, as the
capture did in Excel; the pivot parts and sheet ``Pivot``'s cells are read as xlio's record step
reads them and compared with Excel's, normalized as xlio's own test normalizes them (the cache's
id, revision ids, the cache extension the Mac's save drops; the bases' custom number formats
whose codes are built-in ones, which Excel reads as the built-ins). A subtotal of a field of dates
or numbers is labeled with the item's text as its number format shows it (``31-Dec-23 Total``,
xlio's ``PivotRefresh.item_texts``, through xlformat).
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path

import pytest
from capture.pivot_import import records

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "xlio"
SUITES = ("pivot_tabular", "pivot_tabular_formats")
CASES = [
    (suite, path.stem)
    for suite in SUITES
    for path in sorted((CAPTURES / "files" / suite).glob("*.xlsx"))
]
# two row fields beside a column field: refused in every layout (pivot.shape)
REFUSED = {("pivot_tabular", "nest_col")}
# a date item no record holds any more: Excel drops it from the cache and the field, where
# xlrecalc's compute keeps it as missing (as it keeps a text item): xlrecalc's to settle
WAITS = {("pivot_tabular_formats", "date_builtin")}


def _rows(platform: str, suite: str, case: str) -> list[list[str]]:
    path = CAPTURES / ("windows" if platform == "windows" else "") / f"{suite}.tsv"
    return [
        line.split("\t")[1:]
        for line in path.read_text(encoding="utf-8").splitlines()
        if line and not line.startswith(("#", "case\t")) and line.split("\t", 1)[0] == case
    ]


def _normal(rows: list[list[str]]) -> list[str]:
    """As xlio's test_pivot_refresh ``_normal``, ``_for_mac`` and ``_builtin`` read them."""
    out = []
    for row in rows:
        text = re.sub(r'\bcacheId="\d+"', 'cacheId="*"', "\t".join(row))
        text = re.sub(r'\s?xr:uid="\{[^}]*\}"', "", text)
        text = re.sub(r'<ext uri="\{9F748A41[^"]*"[^>]*>.*?</ext>', "", text)
        text = re.sub(r'(<ext uri="\{DA1E1B2C[^"]*"[^>]*>.*?</ext>)(<ext uri="\{F4336242[^"]*"'
                      r"[^>]*>.*?</ext>)", r"\2\1", text)  # fmt: skip
        text = text.replace('numFmtId="164"', 'numFmtId="15"')
        text = text.replace('numFmtId="165"', 'numFmtId="2"')
        text = text.replace("164:d-mmm-yy", "15:").replace("165:0.00", "2:")
        text = re.sub(r'( outline="0")( numFmtId="\d+")', r"\2\1", text)
        out.append(text)
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("suite", "case"), CASES)
def test_tabular_tables_refresh_as_excel_s(tmp_path, suite, case, platform):
    base = tmp_path / "base.xlsx"
    shutil.copyfile(CAPTURES / "files" / suite / f"{case}.xlsx", base)
    ref = (CAPTURES / "files" / suite / f"{case}.ref").read_text().strip()
    with xlcraft.open(base, platform=platform, author="user") as book:
        book["Next"].copy_range(ref, "Data!A1")
        if (suite, case) in REFUSED:
            with pytest.raises(xlcraft.UnsupportedError, match="column fields"):
                book["Pivot"].refresh_pivot("PT")
            return
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx")
    ours = _normal(records((tmp_path / "out.xlsx").read_bytes()))
    excel = _normal(_rows(platform, suite, case))
    if (suite, case) in WAITS:
        assert ours != excel  # remove from WAITS when compute drops the item
        return
    assert ours == excel
