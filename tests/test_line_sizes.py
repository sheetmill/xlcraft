"""Whole lines cut and pasted with their sizes against Excel's (capture ``line_sizes``).

Each case is made through xlcraft on a new workbook of the capture's platform, as the capture's
job made it in Excel (the cells, the sizes, hiding and formats, then the cut), and the saved
sheet's records compared with Excel's, as ``test_whole_lines`` compares them.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture.line_sizes import CASES
from capture.whole_lines import sheets

import xlcraft
from tests.test_whole_lines import _comparable

CAPTURES = Path(__file__).parent / "captures"
PATHS = {
    "windows": CAPTURES / "windows" / "line_sizes.tsv",
    "mac": CAPTURES / "line_sizes_mac.tsv",
}


def _excel(platform: str, case: str) -> list[str]:
    rows = []
    for line in PATHS[platform].read_text(encoding="utf-8").splitlines():
        name, _, rest = line.partition("\t")
        if name == case and not rest.startswith("status"):
            rows.append(rest)
    return rows


@pytest.mark.parametrize("platform", list(PATHS))
@pytest.mark.parametrize("case", list(CASES))
def test_lines_move_with_their_sizes(tmp_path, case, platform):
    spec = CASES[case]
    out = tmp_path / "out.xlsx"
    with xlcraft.new(platform=platform) as book:
        sheet = book["Sheet1"]
        for ref in spec["cells"]:
            sheet.enter(ref, ref)
        for kind, lines, size in spec.get("sizes", []):
            if kind == "columns":
                sheet.set_column_width(lines, size)
            else:
                sheet.set_row_height(lines, size)
        for kind, lines in spec.get("hidden", []):
            (sheet.hide_columns if kind == "columns" else sheet.hide_rows)(lines)
        if "bold" in spec:
            sheet.format(spec["bold"], font=xlcraft.Font(bold=True))
        source, target = spec["cut"]
        sheet.move_range(source, target)
        book.save(out, recalculate="off")
    ours = _without_empty_rows(_comparable(sheets(out)["Sheet1"], platform))
    assert ours == _comparable(_excel(platform, case), platform)


def _without_empty_rows(records: list[str]) -> list[str]:
    """Without a ``<row>`` holding nothing of its own and no cell.

    Waiting on xlio: its ``reset_rows`` leaves such a row where it was self-closed (it drops
    one written open), which Excel does not write. Remove this filter when xlio's fix lands.
    """
    out = []
    for k, record in enumerate(records):
        following = records[k + 1] if k + 1 < len(records) else "row"
        if re.fullmatch(r'row\t<row r="\d+">\t-', record) and following.startswith("row"):
            continue
        out.append(record)
    return out


def test_lines_moved_onto_themselves_with_sizes_are_refused():
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.enter("B2", "x")
        sheet.set_column_width("B", 20)
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            sheet.move_range("B:C", "C:D")
        assert caught.value.code == "copy.line_sizes"
        assert sheet.value("B2") == "x"
