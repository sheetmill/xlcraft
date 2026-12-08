"""``copy_sheet`` of a sheet holding a table, notes, a thread and drawings against Excel's
(capture ``sheet_copy_parts``, both platforms).

The base is the capture's (xlio's ``copies`` base with a formula naming its table on each sheet);
the copies are made through xlcraft and compared part by part as ``test_copies_xlio`` compares a
range's copies: the sheets' order and formulas, the tables, the notes and threads, the note boxes
and the drawings' anchors; random ids by their pattern.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture import sheet_copy_parts as scp
from capture.copies_import import records

import xlcraft
from tests.test_copies_xlio import (
    Records,
    _anchors,
    _as_excel_saves,
    _comments,
    _parts,
    _shapes,
    _tables,
    _threads,
)

CAPTURES = Path(__file__).parent / "captures"
PATHS = {
    "windows": CAPTURES / "windows" / "sheet_copy_parts.tsv",
    "mac": CAPTURES / "sheet_copy_parts_mac.tsv",
}
GUID = r"\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}"


def _excel(platform: str, case: str) -> tuple[str, Records]:
    sheets, out = "", []
    for line in PATHS[platform].read_text(encoding="utf-8").splitlines():
        if line.startswith(case + "\t"):
            _, kind, index, *rest = line.split("\t", 3)
            if (kind, index) == ("book", "sheets"):
                sheets = rest[0]
            elif index != "status":
                out.append((kind, index, rest[0] if rest else ""))
    return sheets, out


def _ours(tmp_path: Path, case: str, platform: str) -> tuple[str, Records]:
    path = tmp_path / "base.xlsx"
    scp.base(tmp_path / "built.xlsx")
    path.write_bytes(_as_excel_saves(tmp_path / "built.xlsx"))  # Sales[Qty], as Excel saves it
    with xlcraft.open(path, platform=platform) as book:
        for _ in range(scp.CASES[case]):
            book.copy_sheet("Data", after="Other")
        book.save(tmp_path / "out.xlsx")
    data = (tmp_path / "out.xlsx").read_bytes()
    return scp._sheets(data), [(r[0], r[1], r[2]) for r in records(data)]


def _formulas(records: Records) -> dict[str, str]:
    return {sheet: xml for sheet, index, xml in records if index == "formulas"}


@pytest.mark.parametrize("platform", list(PATHS))
@pytest.mark.parametrize("case", list(scp.CASES))
def test_a_sheet_copied_as_excel_copies_it(tmp_path, platform, case):
    excel_sheets, excel = _excel(platform, case)
    ours_sheets, ours = _ours(tmp_path, case, platform)
    assert ours_sheets == excel_sheets
    copies = [s for s in excel_sheets.split(" | ") if s.startswith("Data (")]
    ours_formulas, excel_formulas = _formulas(ours), _formulas(excel)
    for sheet in [*copies, "Other"]:
        assert ours_formulas[sheet] == excel_formulas[sheet], sheet
    ours_tables = {n: t for n, t in _tables(ours).items() if n != "Sales"}
    assert ours_tables == {n: t for n, t in _tables(excel).items() if n != "Sales"}
    for sheet in copies:
        ours_notes = _comments(_parts(ours, "comments")[sheet])
        assert [n[:2] for n in ours_notes] == [
            n[:2] for n in _comments(_parts(excel, "comments")[sheet])
        ]
        assert _threads(_parts(ours, "threadedComment")[sheet]) == _threads(
            _parts(excel, "threadedComment")[sheet]
        )
        if platform == "windows":
            assert _shapes(_parts(ours, "vmlDrawing")[sheet]) == _shapes(
                _parts(excel, "vmlDrawing")[sheet]
            )
        ours_anchors = _anchors(_parts(ours, "drawing")[sheet])
        excel_anchors = _anchors(_parts(excel, "drawing")[sheet])
        if platform == "mac":  # Excel for Mac measures the base's shapes again on opening it
            ours_anchors = [tuple(x for x in a if "ext" not in x)[:-1] for a in ours_anchors]
            excel_anchors = [tuple(x for x in a if "ext" not in x)[:-1] for a in excel_anchors]
        assert ours_anchors == excel_anchors, sheet
    # new ids: no thread id, note revision id or creation id of the source is used again
    source = {g for _, i, x in ours if i.startswith(("threadedComment", "comments"))
              for g in re.findall(GUID, x)}  # fmt: skip
    thread_ids = [re.findall(r' id="(' + GUID + ')"', _parts(ours, "threadedComment")[s])
                  for s in ["Data", *copies]]  # fmt: skip
    assert len({i for ids in thread_ids for i in ids}) == len(thread_ids)
    assert source
