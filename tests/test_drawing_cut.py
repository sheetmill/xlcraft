"""The drawings a block cut within its sheet takes along (capture drawing_cut)."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest
from capture.drawing_cut import CASES, OBJECTS, blocks

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
BASE = CAPTURES / "drawing_cut_base.xlsx"


def _anchors(xml: str) -> list[tuple[str, ...]]:
    """Each object in z-order: its name, its anchor's kind, corners and size."""
    out = []
    for kind, given, body in re.findall(r"<xdr:(\w+Anchor)([^>]*)>(.*?)</xdr:\1>", xml, re.S):
        name = re.search(r'cNvPr id="\d+" name="([^"]*)"', body)
        size = re.search(r'<xdr:ext cx="\d+" cy="\d+"', body)
        assert name is not None
        places = re.findall(r"<xdr:(?:col|colOff|row|rowOff)>(-?\d+)", body)
        out.append((name[1], kind, given.strip(), *places, size[0] if size else ""))
    return out


def _excel(platform: str) -> dict[str, list[tuple[str, ...]]]:
    name = "drawing_cut_mac.tsv" if platform == "mac" else "windows/drawing_cut.tsv"
    lines = (CAPTURES / name).read_text("utf-8").splitlines()[2:]
    rows = [line.split("\t", 2) for line in lines]
    assert all(kind == "drawing" for _, kind, _ in rows)
    return {case: _anchors(xml) for case, _, xml in rows}


def _drawing(path: Path) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read("xl/drawings/drawing1.xml").decode()


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(CASES))
def test_a_block_takes_the_drawings_excel_takes(case: str, platform: str, tmp_path: Path) -> None:
    """Pictures, shapes, a text box, a group and a chart, where Excel puts them."""
    excel = _excel(platform)
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE, platform=platform) as book:  # type: ignore[arg-type]
        for block, to in blocks(case):
            book["Data"].move_range(block, to)
        book.save(out)
    assert len(excel[case]) == len(OBJECTS)
    assert _anchors(_drawing(out)) == excel[case]


def test_the_cases_tell_the_rules_apart() -> None:
    """What stays, what goes, and what keeps its size over lines of other sizes."""
    excel = _excel("mac")
    still = {c for c in CASES if excel[c] == excel["none"]}
    assert still == {"none", "two_less", "two_less_start", "corner", "middle", "touching"}
    for case in set(CASES) - still:
        moved = {n[0] for n, o in zip(excel[case], excel["none"], strict=True) if n != o}
        assert moved == {name for name, _, edit_as, _ in OBJECTS if edit_as != "absolute"}


def test_a_drawing_of_another_programs_spelling_goes_too(tmp_path: Path) -> None:
    """Its elements without a prefix: moved the same, the rest of the part as stored."""
    plain, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    with zipfile.ZipFile(BASE) as z, zipfile.ZipFile(plain, "w") as made:
        for n in z.namelist():
            body = z.read(n)
            if n == "xl/drawings/drawing1.xml":
                body = body.replace(b"<xdr:", b"<").replace(b"</xdr:", b"</")
                body = body.replace(b"xmlns:xdr=", b"xmlns=")
            made.writestr(n, body)
    with xlcraft.open(plain) as book:
        book["Data"].move_range("C2:G9", "L2")
        book.save(out)
    before, after = _drawing(plain), _drawing(out)
    first = "<col>3</col><colOff>0</colOff><row>2</row>"
    assert before.count(first) == 1
    assert after == before.replace(first, "<col>12</col><colOff>0</colOff><row>2</row>").replace(
        "<col>6</col><colOff>0</colOff><row>8</row>",
        "<col>15</col><colOff>0</colOff><row>8</row>", 1,
    )  # fmt: skip


@pytest.mark.parametrize("act", ["copy_range", "move_range"])
def test_a_block_takes_drawings_of_another_spelling_to_another_sheet(
    act: str, tmp_path: Path
) -> None:
    plain = tmp_path / "plain.xlsx"
    with zipfile.ZipFile(BASE) as z, zipfile.ZipFile(plain, "w") as made:
        for n in z.namelist():
            body = z.read(n)
            if n == "xl/drawings/drawing1.xml":
                body = body.replace(b"<xdr:", b"<").replace(b"</xdr:", b"</")
                body = body.replace(b"xmlns:xdr=", b"xmlns=")
            made.writestr(n, body)
    names = []
    for source in (BASE, plain):
        out = tmp_path / "out.xlsx"
        with xlcraft.open(source) as book:
            book.create_sheet("Other")
            for k in range(len(OBJECTS)):
                getattr(book["Data"], act)(f"C{2 + 20 * k}:G{9 + 20 * k}", f"Other!L{2 + 20 * k}")
            book.save(out)
        with zipfile.ZipFile(out) as z:
            drawing = z.read("xl/drawings/drawing2.xml").decode()
        names.append(re.findall(r'cNvPr id="(\d+)" name="([^"]*)"', drawing))
    assert names[0] == names[1]
    assert len(names[0]) > 4


def test_a_block_with_a_pivot_chart_is_refused() -> None:
    with xlcraft.open(CAPTURES / "pivot_chart_shapes_excel_mac.xlsx") as book:
        chart = next(c for c in book.charts if c.pivot_table is not None)
        assert chart.anchor is not None
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            book[chart.sheet].copy_range(chart.anchor, "AA100")
        assert caught.value.code == "copy.drawing"


def test_a_form_control_is_not_left_behind() -> None:
    """A sheet with controls, whose places other parts hold too, refuses the cut."""
    with xlcraft.open(CAPTURES / "structure_controls_base.xlsx") as book:
        for sheet in book.sheets:
            with pytest.raises(xlcraft.UnsupportedError, match="nothing was changed"):
                sheet.move_range("A1:Z60", "AB100")
