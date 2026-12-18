"""A pivot chart follows its table, renamed or moved (xlio's capture ``pivot_chart_moved``, copied
unchanged by ``capture/pivot_import.py``; both platforms)."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest
from capture.archives import folder

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
BASES = folder(CAPTURES / "xlio" / "files" / "pivot_chart_unlink")
SPACED = "My 'D' 1"
FILES = {"saved": "cached.xlsx", "nested": "nest.xlsx"}
# case: its base, the table's new name, and its new place
CASES: dict[str, tuple[str, str | None, str | None]] = {
    "rename": ("saved", "Renamed", None),
    "rename_nested": ("nested", "Renamed", None),
    "rename_spaced": ("saved", "My 'PT' 1", None),
    "move_within": ("saved", None, "Pivot!A20"),
    "move_next": ("saved", None, "Next!A3"),
    "move_data": ("saved", None, "Data!M3"),
    "move_nested": ("nested", None, "Next!A3"),
    "move_spaced": ("saved", None, "'My ''D'' 1'!A3"),
    "move_rename": ("saved", "Renamed", "Next!A3"),
}


def _read(parts: dict[str, str]) -> list[tuple[str, ...]]:
    """What each chart names and reads, and its caches, the file's name aside."""
    out = []
    for name in sorted(n for n in parts if re.fullmatch(r"xl/charts/chart\d+\.xml", n)):
        source = re.search(r"<c:pivotSource><c:name>\[[^]]*\]([^<]*)", parts[name])
        assert source is not None
        held = re.findall(
            r"<c:f>[^<]*|<c:formatCode>[^<]*|<c:ptCount [^>]*|<c:v>[^<]*", parts[name]
        )
        out.append((source[1], *held))
    return out


def _excel(platform: str, case: str) -> list[tuple[str, ...]]:
    place = CAPTURES / "xlio" / ("windows" if platform == "windows" else "")
    rows = [r.split("\t", 3) for r in
            (place / "pivot_chart_moved.tsv").read_text("utf-8").split("\n")]  # fmt: skip
    return _read({r[2]: r[3] for r in rows if r[:2] == [case, "chart"]})


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", sorted(CASES))
def test_the_charts_follow_their_table(case: str, platform: str, tmp_path: Path) -> None:
    base, name, cell = CASES[case]
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASES / FILES[base], platform=platform) as book:  # type: ignore[arg-type]
        before = [c.pivot_table for c in book.charts]
        book["Next"].clear("A1:H40")  # the cells Excel pastes over unasked
        if case == "move_spaced":
            book.rename_sheet("Next", SPACED)
        if cell is not None:
            book["Pivot"].change_pivot_table("PT", cell=cell)
        if name is not None:
            at = "Pivot" if cell is None else "Next"
            book[at].change_pivot_table("PT", name=name)
        book.save(out)
    with zipfile.ZipFile(out) as z:
        ours = _read({n: z.read(n).decode() for n in z.namelist() if n.startswith("xl/charts/")})
    assert len(before) == len(ours) == 2
    assert ours == _excel(platform, case)


# case: how the block around a pivot chart, without its table, is pasted
_BLOCK = "G13:P30"
PASTED: dict[str, tuple[str, str]] = {
    "copy_chart": ("copy_range", "G40"),
    "copy_chart_across": ("copy_range", "Data!M3"),
    "cut_chart_across": ("move_range", "Data!M3"),
}


def _frames(parts: dict[str, str]) -> list[tuple[str, ...]]:
    """Each drawing part's charts: their names, and the cells of their corners."""
    return sorted(
        (name[1], *re.findall(r"<xdr:(?:col|row)>(\d+)", anchor))
        for part, data in parts.items() if re.fullmatch(r"xl/drawings/drawing\d+\.xml", part)
        for anchor in re.findall(r"<xdr:twoCellAnchor.*?</xdr:twoCellAnchor>", data, re.S)
        if (name := re.search(r'<xdr:cNvPr [^>]*name="([^"]*)"', anchor))
    )  # fmt: skip


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", sorted(PASTED))
def test_a_pivot_chart_goes_with_a_block(case: str, platform: str, tmp_path: Path) -> None:
    """The copy shows the same table, as Excel's does; the table stays where it is."""
    how, to = PASTED[case]
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASES / FILES["saved"], platform=platform) as book:  # type: ignore[arg-type]
        getattr(book["Pivot"], how)(_BLOCK, to)
        assert {c.pivot_table for c in book.charts} == {"Pivot!PT"}
        book.save(out)
    with zipfile.ZipFile(out) as z:
        ours = {n: z.read(n).decode() for n in z.namelist()
                if re.match(r"xl/(charts|drawings)/\w+\.xml", n)}  # fmt: skip
    place = CAPTURES / "xlio" / ("windows" if platform == "windows" else "")
    rows = [r.split("\t", 3) for r in
            (place / "pivot_chart_moved.tsv").read_text("utf-8").split("\n")]  # fmt: skip
    excel = {r[2]: r[3] for r in rows if r[:2] == [case, "part"]}
    assert _read(ours) == _excel(platform, case)
    assert _frames(ours) == _frames(excel)
