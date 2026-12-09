"""Pivot tables with values shown as, subtotals by function and sorts by value, refreshed through
xlcraft against Excel's refreshes (xlio's capture ``pivot_options``, both platforms).

Each case's base (``tests/captures/xlio/files/pivot_options/``, built by xlio's own module) is
refreshed through ``refresh_pivot``: xlrecalc's ``compute`` with the table's data fields, fields
and values field mapped by xlrecalc's ``FILE_SHOW_AS``, ``FILE_SUBTOTALS`` and
``FILE_DATA_FUNCTIONS``, written by xlio. The pivot parts and sheet ``Pivot``'s cells, each with
its format resolved, are compared with Excel's, normalized as xlio's own test normalizes them
(the cache's id, revision ids, the cache extension the Mac's save drops, what Excel's save
writes anew in a hand-changed definition). The cases xlio does not write yet are refused before
any change: subtotals by two functions or more, below a group or on the innermost field
(``pivot.function``), and two column fields beside two data fields (``pivot.shape``).
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path

import pytest
from capture.pivot_import import format_records, records

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "xlio"
FILES = CAPTURES / "files" / "pivot_options"
CASES = sorted(path.stem for path in FILES.glob("*.xlsx"))
# xlio's tests/test_pivot_refresh.py _OPTIONS_REFUSED: subtotals by function xlio does not write
BY_FUNCTION = {
    "sub_three", "sub_all", "sub_inner", "sub_inner_two", "sub_and_show", "b_sub_sum",
    "b_sub_run_region", "b_sub_of_region_0", "b_sub_parent_row", "c1_sub_inner",
    "c1_sub_inner_two",
}  # fmt: skip


def _rows(platform: str, case: str) -> list[list[str]]:
    path = CAPTURES / ("windows" if platform == "windows" else "") / "pivot_options.tsv"
    return [
        line.split("\t")[1:]
        for line in path.read_text(encoding="utf-8").splitlines()
        if line and not line.startswith(("#", "case\t")) and line.split("\t", 1)[0] == case
    ]


def _field(m: re.Match[str]) -> str:
    attrs = re.findall(r'\s(\w+="[^"]*")', m[1])
    if any(re.match(r"\w+Subtotal=\"1\"", a) for a in attrs):
        attrs = [a for a in attrs if a != 'defaultSubtotal="0"']
    return "<pivotField " + " ".join(sorted(attrs)) + m[2]


def _plain(rows: list[list[str]]) -> list[str]:
    """As xlio's test_pivot_chain reads them: ``_normal``, ``_for_mac``, ``_flipped``,
    ``_resaved`` and ``>`` unescaped."""
    text = "\n".join("\t".join(r) for r in rows)
    text = re.sub(r'\bcacheId="\d+"', 'cacheId="*"', text)
    text = re.sub(r'\s?xr:uid="\{[^}]*\}"', "", text)
    text = re.sub(r'<ext uri="\{9F748A41[^"]*"[^>]*>.*?</ext>', "", text)
    text = re.sub(r'(<ext uri="\{DA1E1B2C[^"]*"[^>]*>.*?</ext>)(<ext uri="\{F4336242[^"]*"'
                  r"[^>]*>.*?</ext>)", r"\2\1", text)  # fmt: skip
    text = text.replace(' dataOnRows="1"', "")
    text = re.sub(r"<formats\b.*?</formats>", "", text)
    text = re.sub(r"<pivotField((?:\s\w+=\"[^\"]*\")*)\s*(/?>)", _field, text)
    return text.replace("&gt;", ">").split("\n")


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", CASES)
def test_options_refresh_as_excel_s(tmp_path, case, platform):
    base = tmp_path / "base.xlsx"
    shutil.copyfile(FILES / f"{case}.xlsx", base)
    refused = (
        "pivot.function"
        if case in BY_FUNCTION
        else "pivot.shape"
        if case.startswith("cc")
        else None
    )  # the cc base: two column fields beside two values
    with xlcraft.open(base, platform=platform, author="user") as book:
        if refused is not None:
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                book["Pivot"].refresh_pivot("PT")
            assert caught.value.code == refused
            return
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx")
    data = (tmp_path / "out.xlsx").read_bytes()
    ours = _plain(records(data) + format_records(data))
    assert ours == _plain(_rows(platform, case))
