"""Pivot tables that slicers and timelines filter, and tables with calculated items, refreshed
through xlcraft against Excel's refreshes (xlio's captures ``pivot_slicers``,
``pivot_slicer_states`` and ``pivot_calc_items``, both platforms).

Each case's workbook gets the source change its capture makes (``Next`` copied over ``Data``) and
:meth:`xlcraft.Sheet.refresh_pivot`; every pivot, slicer and timeline part and every cell of the
``Pivot`` sheets is compared with Excel's, as xlio's own tests compare them: ids, the refresh's
kind (which Excel for Mac does not write) and an escape's form left out.
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path

import pytest
from capture.pivot_import import DRIVEN, driven_records

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "xlio"
CASES = [(suite, path.stem) for suite in DRIVEN
         for path in sorted((CAPTURES / "files" / suite).glob("*.xlsx"))]  # fmt: skip
REFUSED = {
    "page_chosen_gone": "pivot.slicer",  # a chosen page item gone, its slicer's
    "label_other": "pivot.filter",  # a label filter beside a slicer
    # what Excel refuses beside a calculated item
    **dict.fromkeys(("a_fn", "a_show", "a_avg", "a_axpage", "b_avg", "c_subfn"),
                    "pivot.calculated"),
    # formulas not in the form Excel saves
    **dict.fromkeys(("u_rc", "u_rci", "u_q", "u_p1", "u_pm", "u_ops", "a_chain", "a_qnorm"),
                    "pivot.calculated"),
}  # fmt: skip
_MIXED = "xlrecalc keeps an item gone from a field of texts and numbers, which Excel drops"
APART = {
    "texts": _MIXED, "days": _MIXED, "text_gone": _MIXED,
    "numbers": "xlrecalc counts an item gone from the source in a position (Key[1])",
}  # fmt: skip


def _recorded(platform: str, suite: str, case: str) -> list[str]:
    name = f"windows/{suite}.tsv" if platform == "windows" else f"{suite}.tsv"
    return [
        line.split("\t", 1)[1]
        for line in (CAPTURES / name).read_text(encoding="utf-8").splitlines()
        if line.startswith(f"{case}\t")
    ]


def _plain(lines: list[str], case: str) -> list[str]:
    out = []
    for line in lines:
        # a table on another cache, which the refresh leaves: as the two builds left it
        if case in ("two_caches", "another_cache") and (
            re.match(r"cell\t\w+!(?:[89]|\d\d),", line)
            or ("pivotCacheDefinition" in line[:60] and "pivotCacheId=" not in line)
        ):
            continue
        line = re.sub(r'\s?\bxr\d*:uid="\{[^}]*\}"', "", line)
        line = re.sub(r'\b(cacheId|(?:created|refreshed|updated)Version)="\d+"', r'\1="*"', line)
        line = re.sub(r'<ext uri="\{(?:DA1E1B2C|9F748A41)[^"]*".*?</ext>', "", line)
        line = line.replace(' dataOnRows="1"', "")
        if case == "kinds":  # dates among numbers: Excel writes bounds that are times of day
            line = re.sub(r'\s(?:min|max)Date="[^"]*"', "", line)
        line = re.sub(r"<(dataField)((?:\s[\w:]+=\"[^\"]*\")*)\s*(/?>)", _ordered, line)
        # the parts of two caches are numbered in another order
        line = re.sub(r"^(part\t\S+?)\d+\.xml", r"\1.xml", line)
        out.append(line.replace("&gt;", ">"))
    return sorted(out)


def _ordered(m: re.Match[str]) -> str:
    """An element with its attributes in alphabetical order."""
    return f"<{m[1]}" + "".join(sorted(re.findall(r'\s[\w:]+="[^"]*"', m[2]))) + m[3]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("suite", "case"), CASES)
def test_refreshed_as_excel_refreshes_it(tmp_path, suite, case, platform, request):
    if case in APART:
        request.applymarker(pytest.mark.xfail(strict=True, reason=APART[case]))
    base = tmp_path / "base.xlsx"
    shutil.copyfile(CAPTURES / "files" / suite / f"{case}.xlsx", base)
    ref = (CAPTURES / "files" / suite / f"{case}.ref").read_text(encoding="utf-8").strip()
    with xlcraft.open(base, platform=platform, author="user", on_notice="ignore") as book:
        if ref:
            book["Next"].copy_range(ref, "Data!A1")
        sheet = next(s.name for s in book.sheets if s.name.startswith("Pivot"))
        if case in REFUSED:
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                book[sheet].refresh_pivot("PT")
            assert caught.value.code == REFUSED[case]
            return
        book[sheet].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx", recalculate="off")
    ours = driven_records((tmp_path / "out.xlsx").read_bytes())
    assert _plain(ours, case) == _plain(_recorded(platform, suite, case), case)
