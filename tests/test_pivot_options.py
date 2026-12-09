"""Pivot tables with values shown as, subtotals by function and sorts by value, refreshed through
xlcraft against Excel's refreshes (xlio's captures ``pivot_options`` and, in tabular form,
``pivot_tabular_functions``, both platforms).

Each case's base (``tests/captures/xlio/files/pivot_options/``, built by xlio's own module) is
refreshed through ``refresh_pivot``: xlrecalc's ``compute`` with the table's data fields, fields
and values field mapped by xlrecalc's ``FILE_SHOW_AS``, ``FILE_SUBTOTALS`` and
``FILE_DATA_FUNCTIONS``, written by xlio. The pivot parts and sheet ``Pivot``'s cells, each with
its format resolved, are compared with Excel's, normalized as xlio's own test normalizes them
(the cache's id, revision ids, the cache extension the Mac's save drops, what Excel's save
writes anew in a hand-changed definition). The cases xlio does not write yet are refused before
any change: the values field's places xlio does not lay out yet (``pivot.shape``), and a value
shown relative to a column field with subtotals beside two data fields, which xlrecalc does not
compute (``pivot.function``).
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path

import pytest
from capture.pivot_import import format_records, records

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "xlio"
SUITES = ("pivot_options", "pivot_tabular_functions")
CASES = [
    (suite, path.stem)
    for suite in SUITES
    for path in sorted((CAPTURES / "files" / suite).glob("*.xlsx"))
]
# xlio's tests/test_pivot_refresh.py _OPTIONS_REFUSED: the values field's places xlio does not
# lay out yet (pivot.shape)
LAYOUTS = {
    "v_cols_first_inner", "cv_cols_first_inner", "cv_cols_mid_inner", "cv_rows_first_inner",
    "cv_rows_inner", "v_rows_mid_inner", "v_rows_last_outer", "v_rows_mid_outer",
    "v_rows_first_inner",
}  # fmt: skip
# xlio's tests/test_pivot_chain.py _COMPUTE_REFUSES: a value shown relative to a column field with
# subtotals beside two data fields, which xlrecalc's compute refuses (pivot.function)
COMPUTED = {
    "cc_diff_region_prev", "cc_run_region", "cc_of_region_0", "cc_diff_region_0",
    "cc_pdiff_region_next", "cc_rank_region", "cc_parent_region", "cc_run_pct_region",
    "cc_count_run_region",
}  # fmt: skip


def _rows(platform: str, suite: str, case: str) -> list[list[str]]:
    path = CAPTURES / ("windows" if platform == "windows" else "") / f"{suite}.tsv"
    return [
        line.split("\t")[1:]
        for line in path.read_text(encoding="utf-8").splitlines()
        if line and not line.startswith(("#", "case\t")) and line.split("\t", 1)[0] == case
    ]


def _field(m: re.Match[str]) -> str:
    attrs = re.findall(r'\s([\w:]+="[^"]*")', m[2])
    if any(re.match(r"\w+Subtotal=\"1\"", a) for a in attrs):
        attrs = [a for a in attrs if a != 'defaultSubtotal="0"']
    return f"<{m[1]} " + " ".join(sorted(attrs)) + m[3]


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
    text = re.sub(r"<(pivotField|dataField|pivotTableDefinition)((?:\s[\w:]+=\"[^\"]*\")*)\s*(/?>)",
                  _field, text)  # fmt: skip
    return text.replace("&gt;", ">").split("\n")


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("suite", "case"), CASES)
def test_options_refresh_as_excel_s(tmp_path, suite, case, platform):
    base = tmp_path / "base.xlsx"
    shutil.copyfile(CAPTURES / "files" / suite / f"{case}.xlsx", base)
    refused = "pivot.shape" if case in LAYOUTS else "pivot.function" if case in COMPUTED else None
    # values resting on one case are noticed (pivot.unverified): Excel's are the check here
    with xlcraft.open(base, platform=platform, author="user", on_notice="ignore") as book:
        if refused is not None:
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                book["Pivot"].refresh_pivot("PT")
            assert caught.value.code == refused
            return
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx")
    data = (tmp_path / "out.xlsx").read_bytes()
    ours = _plain(records(data) + format_records(data))
    assert ours == _plain(_rows(platform, suite, case))
