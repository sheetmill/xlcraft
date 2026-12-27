"""Rows shown below the cells leave form controls and embedded objects where they are."""

import io
import re
import zipfile
from pathlib import Path

import pytest
import xlio

import xlcraft

CAPTURES = Path(__file__).parent / "captures"


def anchors(data: bytes) -> dict[str, list[bytes]]:
    """Each sheet's ``<oleObjects>`` and ``<controls>``, whole."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        found = {
            n: re.findall(
                rb"<(?:controls|oleObjects)>.*?</(?:controls|oleObjects)>", z.read(n), re.S
            )
            for n in z.namelist()
            if n.startswith("xl/worksheets/sheet")
        }
    return {n: c for n, c in found.items() if c}


@pytest.mark.parametrize(
    "base", ["structure_controls_base.xlsx", "windows/structure_controls_base.xlsx"]
)
@pytest.mark.parametrize("last", [1, 20])
def test_rows_shown_below_the_cells_leave_the_controls(
    base: str, last: int, tmp_path: Path
) -> None:
    source = (CAPTURES / base).read_bytes()
    held = anchors(source)
    assert {c[:5] for found in held.values() for c in found} == {b"<oleO", b"<cont"}
    with xlio.open(io.BytesIO(source)) as read:
        ends = {s.name: max((c.row for c in s.cells()), default=0) for s in read.sheets}
    out = tmp_path / "shown.xlsx"
    with xlcraft.open(io.BytesIO(source)) as book:
        for sheet in book.sheets:
            first = ends[sheet.name] + 1
            sheet.show_rows((first, first + last - 1))
        book.save(out)
    kept = anchors(out.read_bytes())
    assert kept.keys() == held.keys()
    for part, controls in held.items():
        for was, now in zip(controls, kept[part], strict=True):
            assert was.count(b"<xdr:row>") == now.count(b"<xdr:row>") == was.count(b"<xdr:col>")
            assert now == was
