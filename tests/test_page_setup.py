"""Page setup, print area and titles against Excel's (capture ``page_setup``, both platforms).

Each object model case is made through xlcraft on a new workbook of the capture's platform and the
sheet's page elements compared with Excel's. What Excel takes from the machine's printer is left
out of the comparison (a known deviation): the printer settings part's ``r:id``, the printer's
resolutions, and its paper size where the case does not set one. The Mac's cases its scripting
dictionary cannot set (paper size, automatic pages tall: skipped steps) are skipped here.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import pytest
from capture.page_setup import setups

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
PATHS = {"windows": CAPTURES / "windows" / "page_setup.tsv", "mac": CAPTURES / "page_setup_mac.tsv"}
H = xlcraft.HeaderFooter
CASES: dict[str, Any] = {
    "om_landscape": {"orientation": "landscape"},
    "keys_landscape": {"orientation": "landscape"},
    "om_a4": {"paper_size": 9},
    "om_zoom": {"scale": 75},
    "om_fit_wide": {"fit_to": (1, 0)},
    "om_margins": {
        "margins": xlcraft.Margins(left=0.5, right=0.5, top=1, bottom=1, header=0.25, footer=0.25)
    },
    "om_center_grid": {
        "center_horizontally": True,
        "center_vertically": True,
        "print_gridlines": True,
        "print_headings": True,
    },
    "om_headers": {"header": H(center="&P of &N"), "footer": H(left="&D", right="&A")},
    "om_print_area": "A1:C7",
    "keys_print_area": "A1:C7",
    "om_titles": ("1:1", "A:A"),
    "om_first_page": {"first_page_number": 3},
    "om_bw_draft_order": {"black_and_white": True, "draft": True, "page_order": "over_then_down"},
    "mac_fit_2x3": {"fit_to": (2, 3)},
}
# the Mac's dictionary has no paper size and no automatic pages tall (skipped steps)
MAC_SKIPPED = {"om_a4", "om_fit_wide"}


def _excel(platform: str, case: str) -> list[str]:
    rows = [ln.split("\t", 1) for ln in PATHS[platform].read_text(encoding="utf-8").splitlines()]
    return [r[1] for r in rows if r[0] == case and not r[1].startswith("status")]


def _comparable(lines: list[str], case: str) -> list[str]:
    out = []
    for line in lines:
        if line.startswith("relationships"):
            continue  # Excel's printer settings part
        line = re.sub(r' r:id="[^"]*"| (?:horizontal|vertical)Dpi="[^"]*"', "", line)
        if case != "om_a4":
            line = re.sub(r' paperSize="\d+"', "", line)
        line = re.sub(r'localSheetId="\d+"', "", line).replace(f"{case}!", "S!").replace("S!", "S!")
        out.append(line)
    return out


@pytest.mark.parametrize("platform", list(PATHS))
@pytest.mark.parametrize("case", list(CASES))
def test_page_setup_is_excel_s(tmp_path, case, platform):
    excel = _excel(platform, case)
    if not excel or (platform == "mac" and case in MAC_SKIPPED):
        pytest.skip(f"not captured on {platform}: {case}")
    out = tmp_path / "out.xlsx"
    with xlcraft.new(platform=platform) as book:
        sheet = book.rename_sheet("Sheet1", "S") or book["S"]
        sheet.set_values("A1", [[f"{c}{r}" for c in "ABC"] for r in range(1, 8)])
        spec = CASES[case]
        if isinstance(spec, str):
            sheet.set_print_area(spec)
        elif isinstance(spec, tuple):
            sheet.set_print_titles(rows=spec[0], columns=spec[1])
        else:
            sheet.set_page_setup(**spec)
        book.save(out, recalculate="off")
    assert _comparable(setups(out)["S"], case) == _comparable(excel, case)


def test_refusals_and_clearing(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        with pytest.raises(ValueError, match="not both"):
            sheet.set_page_setup(scale=50, fit_to=(1, 1))
        with pytest.raises(ValueError, match="10 to 400"):
            sheet.set_page_setup(scale=5)
        sheet.set_print_area("A1:B2")
        sheet.set_print_titles(rows="1:2")
        sheet.set_print_titles(columns="A:A")
        sheet.set_print_area(None)
        sheet.set_print_titles(rows="")
        book.save(out, recalculate="off")
    names = [line for line in setups(out)["Sheet1"] if line.startswith("name")]
    assert names == [
        'name\t<definedName name="_xlnm.Print_Titles" localSheetId="0">Sheet1!$A:$A</definedName>'
    ]
