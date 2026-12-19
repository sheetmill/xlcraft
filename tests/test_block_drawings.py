"""The drawings a block copied, or cut to another sheet, takes along.

xlio's captures ``drawing_move`` (every kind of drawing and anchor, on this repository's
``drawing_cut_base.xlsx``) and ``chart_copy_edges`` (a chart's edges, anchors and parts), copied
unchanged by ``capture/pivot_import.py``; both platforms.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest
from capture.archives import folder

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
BASE = CAPTURES / "drawing_cut_base.xlsx"
PLATFORMS = ["windows", "mac"]
BANDS, BAND = 9, 20
BLOCKS = {"around": "C2:G9", "one_less": "E4:E7", "two_less": "D3:F6", "corner": "D3:D3",
          "middle": "E5:E6"}  # fmt: skip
MOVES = [
    *(f"copy_{b}" for b in BLOCKS), "copy_around_across", "copy_corner_across",
    *(f"cut_{b}_across" for b in BLOCKS),
]  # fmt: skip
# chart_copy_edges' cases whose block is not One!D3:J16, or which do not go to One!P30
EDGES = {
    "absolute": ("copy", "A1:Z60", "AB80"),
    "short_column": ("copy", "D3:I16", "P30"),
    "short_row": ("copy", "D3:J15", "P30"),
    "late_column": ("copy", "E3:J16", "P30"),
    "one_cell_across": ("copy", "D3:J16", "Two!P30"),
    "styled_across": ("copy", "D3:J16", "Two!P30"),
    "styled_cut_across": ("cut", "D3:J16", "Two!P30"),
    "named_across": ("copy", "D3:J16", "Two!P30"),
    "named_cut_across": ("cut", "D3:J16", "Two!P30"),
    "cut_short": ("cut", "D3:I16", "Two!P30"),
}


def _recorded(suite: str, platform: str) -> dict[str, dict[str, str]]:
    """Each case's parts as Excel saved them; a part not recorded whole is empty."""
    place = CAPTURES / "xlio" / ("windows" if platform == "windows" else "")
    out: dict[str, dict[str, str]] = {}
    for line in (place / f"{suite}.tsv").read_text("utf-8").split("\n"):
        row = line.split("\t", 3)
        if len(row) == 4 and row[1] in ("name", "part", "chart"):
            held = out.setdefault(row[0], {})
            held[row[2]] = row[3] or held.get(row[2], "")
    return out


def _parts(path: Path) -> dict[str, str]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n).decode("utf-8", "replace") for n in z.namelist()}


def _frames(parts: dict[str, str], sheet: int) -> list[tuple[object, ...]]:
    """A sheet's drawings in z-order: the anchor's kind, ids, names, places, size and locks."""
    rels = parts.get(f"xl/worksheets/_rels/sheet{sheet}.xml.rels", "")
    found = re.search(r"drawings/(drawing\d+)\.xml", rels)
    if found is None:
        return []
    drawing = parts[f"xl/drawings/{found[1]}.xml"]
    return [
        (
            re.sub(r"\s+", " ", m[0].split(">", 1)[0]),
            re.findall(r'cNvPr id="(\d+)" name="([^"]*)"', m[0]),
            re.findall(r"<xdr:(col|colOff|row|rowOff)>(-?\d+)", m[0]),
            re.findall(r"<xdr:ext [^>]*>", m[0]),
            "graphicFrameLocks/" in m[0],
        )
        for m in re.finditer(r"<xdr:(\w+)Anchor\b.*?</xdr:\1Anchor>", drawing, re.S)
    ]


def _counted(names: object) -> dict[str, int]:
    out: dict[str, int] = {}
    for name in names:  # type: ignore[attr-defined]
        m = re.fullmatch(r"xl/((?:charts|drawings|media)/[a-z]+)\d+\.\w+", name)
        if m is not None:
            out[m[1]] = out.get(m[1], 0) + 1
    return out


def _renumbered(frames: list[tuple[object, ...]], known: int) -> list[tuple[object, ...]]:
    """The drawings past the first ``known`` with their ids counted from the lowest of them.

    The base's group holds ids (50, 51) past the rest's, which Excel does not count.
    """
    ids = [int(i) for f in frames[known:] for i, _ in f[1]]  # type: ignore[attr-defined]
    return [
        *frames[:known],
        *((f[0], [int(i) - min(ids) for i, _ in f[1]], *f[2:])  # type: ignore[attr-defined]
          for f in frames[known:]),
    ]  # fmt: skip


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("case", MOVES)
def test_every_kind_of_drawing_goes_as_excel_takes_it(
    case: str, platform: str, tmp_path: Path
) -> None:
    act, name = case.split("_", 1)
    across = name.endswith("_across")
    excel = _recorded("drawing_move", platform)[case]
    found = re.fullmatch(r"([A-Z])(\d+):([A-Z])(\d+)", BLOCKS[name.removesuffix("_across")])
    assert found is not None
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE, platform=platform) as book:  # type: ignore[arg-type]
        book.create_sheet("Other")
        for k in range(BANDS):
            top, bottom = int(found[2]) + BAND * k, int(found[4]) + BAND * k
            to = f"Other!{found[1]}{top}" if across else f"L{top}"
            goes = book["Data"].copy_range if act == "copy" else book["Data"].move_range
            goes(f"{found[1]}{top}:{found[3]}{bottom}", to)
        book.save(out)
    ours = _parts(out)
    for sheet in (1, 2):
        mine, theirs = _frames(ours, sheet), _frames(excel, sheet)
        if act == "copy" and not across and sheet == 1:
            mine, theirs = _renumbered(mine, BANDS), _renumbered(theirs, BANDS)
        assert mine == theirs
    assert _counted(ours) == _counted(excel)
    goes_along = name.removesuffix("_across") in ("around", "one_less")
    if act == "copy":
        assert (len(_frames(ours, 1)) + len(_frames(ours, 2)) > BANDS) == goes_along
    else:
        assert (len(_frames(ours, 1)) < BANDS) == goes_along


def _edge_cases() -> dict[str, str]:
    held = folder(CAPTURES / "xlio" / "files" / "chart_copy_edges") / "cases.tsv"
    rows = [line.split("\t") for line in held.read_text("utf-8").splitlines()[1:]]
    return {row[0]: row[1] for row in rows}


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("case", sorted(_edge_cases()))
def test_a_chart_goes_with_a_block_near_its_edges(case: str, platform: str, tmp_path: Path) -> None:
    excel = _recorded("chart_copy_edges", platform)[case]
    act, block, to = EDGES.get(case, ("copy", "D3:J16", "P30"))
    if case.startswith("part_"):
        block = case.removeprefix("part_").replace("_", ":")
    base = folder(CAPTURES / "xlio" / "files" / "chart_copy_edges") / _edge_cases()[case]
    out = tmp_path / "out.xlsx"
    with xlcraft.open(io.BytesIO(base.read_bytes()), platform=platform) as book:  # type: ignore[arg-type]
        (book["One"].copy_range if act == "copy" else book["One"].move_range)(block, to)
        book.save(out)
    ours = _parts(out)
    for sheet in (1, 2):
        assert _frames(ours, sheet) == _frames(excel, sheet)
    assert _counted(ours) == _counted(excel)
    assert _read(ours) == _read(excel)


def _read(parts: dict[str, str]) -> list[tuple[str, ...]]:
    """The references of each chart part, whatever its number: a cut's follow the cells."""
    return sorted(
        tuple(re.findall(r"<c:f>([^<]*)</c:f>", xml))
        for name, xml in parts.items()
        if re.fullmatch(r"xl/charts/chart\d+\.xml", name)
    )
