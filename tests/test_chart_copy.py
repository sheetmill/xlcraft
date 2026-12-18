"""Charts copied with their sheet, and moved with a block of cells (capture chart_copy)."""

from __future__ import annotations

import re
import zipfile
from collections.abc import Callable
from pathlib import Path

import pytest

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
BASE = CAPTURES / "chart_copy_base.xlsx"
WRITTEN: dict[str, Callable[[xlcraft.Workbook], object]] = {
    "none": lambda book: None,
    "sheet_data": lambda book: book.copy_sheet("Data", after="Other"),
    "sheet_other": lambda book: book.copy_sheet("Other", after="Other"),
    "sheet_twice": lambda book: [book.copy_sheet("Data", after="Other") for _ in range(2)],
    "copy_data": lambda book: book["Data"].copy_range("A1:C8", "A60"),
    "cut_both": lambda book: book["Data"].move_range("A1:M18", "A60"),
    "cut_chart": lambda book: book["Data"].move_range("E1:M18", "P1"),
}
# a block copied, or cut to another sheet, with a drawing in it: not written yet
REFUSED: dict[str, Callable[[xlcraft.Workbook], object]] = {
    "copy_both": lambda book: book["Data"].copy_range("A1:M18", "A60"),
    "copy_chart": lambda book: book["Data"].copy_range("E1:M18", "P1"),
    "copy_corner": lambda book: book["Data"].copy_range("E1:G6", "P1"),
    "copy_both_across": lambda book: book["Data"].copy_range("A1:M18", "Other!P30"),
    "copy_chart_across": lambda book: book["Data"].copy_range("E1:M18", "Other!P30"),
    "copy_far_across": lambda book: book["Data"].copy_range("E19:M36", "Other!P30"),
    "cut_both_across": lambda book: book["Data"].move_range("A1:M18", "Other!P30"),
    "cut_chart_across": lambda book: book["Data"].move_range("E1:M18", "Other!P30"),
}
Charts = dict[str, list[tuple[str, str]]]


def _plain(xml: str) -> str:
    """A part without what each save numbers anew, and what Excel's save adds to this base."""
    xml = re.sub(r"\s*[\r\n]+\s*", " ", xml).strip()
    xml = re.sub(r'(uniqueId val|creationId [^>]*?\bid)="[^"]*"', r"\1", xml)
    xml = re.sub(r'(<c:chart [^>]*?)r:id="[^"]*"', r"\1", xml)
    # the text properties Excel's save drops beside a typed title's own
    return re.sub(r"(</c:rich></c:tx>.*?)<c:txPr>.*?</c:txPr>(</c:title>)", r"\1\2", xml, count=1)


def _shown(sheets: list[str], parts: dict[str, str]) -> Charts:
    """Each sheet's charts in z-order: the anchor, and the chart part it shows."""

    def related(part: str) -> dict[str, str]:
        folder, _, name = part.rpartition("/")
        rels = parts.get(f"{folder}/_rels/{name}.rels", "")
        out = {}
        for rel in re.findall(r"<Relationship [^>]*>", rels):
            rid, target = re.search(r'Id="([^"]+)"', rel), re.search(r'Target="([^"]+)"', rel)
            assert rid is not None
            assert target is not None
            out[rid[1]] = re.sub(r"^(?:\.\./|/xl/)", "xl/", target[1])
        return out

    out: Charts = {}
    for sheet, part in (s.split("=") for s in sheets):
        charts = []
        for drawing in related(part).values():
            if "drawings/drawing" not in drawing:
                continue
            frames = related(drawing)
            for anchor in re.findall(
                r"<xdr:twoCellAnchor.*?</xdr:twoCellAnchor>", parts[drawing], re.S
            ):
                rid = re.search(r'<c:chart [^>]*r:id="([^"]+)"', anchor)
                assert rid is not None
                charts.append((_plain(anchor), _plain(parts[frames[rid[1]]])))
        out[sheet] = charts
    return out


def _excel(platform: str, case: str) -> Charts:
    """A case as Excel saved it: its sheets are numbered in the order of their tabs."""
    name = "chart_copy_mac.tsv" if platform == "mac" else "windows/chart_copy.tsv"
    parts, sheets = {}, []
    for line in (CAPTURES / name).read_text("utf-8").splitlines()[2:]:
        held, kind, part, value = line.split("\t", 3)
        if held == case and kind == "sheets":
            sheets = re.split(r" (?=\w)", value)
        elif held == case:
            parts[part] = value
    return _shown([f"{s}=xl/worksheets/sheet{k}.xml" for k, s in enumerate(sheets, 1)], parts)


def _ours(path: Path) -> Charts:
    import xlio

    with xlio.open(path) as book:
        sheets = [f"{s.name}={s.part}" for s in book.sheets]
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n).decode() for n in z.namelist() if re.match(r"xl/(?!media)", n)}
    return _shown(sheets, parts)


def test_every_recorded_case_is_written_or_refused() -> None:
    from capture.chart_copy import CASES

    assert set(CASES) == {*WRITTEN, *REFUSED}


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", sorted(WRITTEN))
def test_charts_go_where_excel_takes_them(case: str, platform: str, tmp_path: Path) -> None:
    """Every chart of every sheet, its anchor and its part, as Excel saves them."""
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE, platform=platform) as book:  # type: ignore[arg-type]
        WRITTEN[case](book)
        book.save(out)
    ours, excel = _ours(out), _excel(platform, case)
    assert list(ours) == list(excel)
    for sheet, charts in excel.items():
        assert [c[0] for c in ours[sheet]] == [c[0] for c in charts], sheet
        assert [c[1] for c in ours[sheet]] == [c[1] for c in charts], sheet
    assert sum(len(charts) for charts in excel.values()) >= 4
    if case not in ("none", "copy_data"):
        assert excel != _excel(platform, "none")


@pytest.mark.parametrize("case", sorted(REFUSED))
def test_a_block_xlio_is_to_copy_is_refused(case: str, tmp_path: Path) -> None:
    with xlcraft.open(BASE) as book:
        before = book.charts
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            REFUSED[case](book)
        assert caught.value.code == "copy.drawing"
        assert book.charts == before


def test_a_chart_the_block_holds_in_part_stays() -> None:
    """Excel takes a chart along only with a block that holds all of it."""
    with xlcraft.open(BASE) as book:
        book["Data"].move_range("E1:G6", "P1")
        assert next(c.anchor for c in book.charts if c.name == "Own") == "E2:L16"


def test_a_chart_moved_over_lines_of_other_sizes_is_refused() -> None:
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        sheet.set_row_height(62, 40)
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            sheet.move_range("A1:M18", "A60")
        assert caught.value.code == "copy.drawing"
        assert next(c.anchor for c in book.charts if c.name == "Own") == "E2:L16"


def test_a_copied_chart_has_its_own_style_and_ids(tmp_path: Path) -> None:
    """Style and colors parts are copied, not shared; a change to the copy leaves the original."""
    styled, out = tmp_path / "styled.xlsx", tmp_path / "out.xlsx"
    kinds = "http://schemas.microsoft.com/office/2011/relationships/"
    rels = (
        '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006'
        f'/relationships"><Relationship Id="rId2" Type="{kinds}chartColorStyle" '
        f'Target="colors1.xml"/><Relationship Id="rId1" Type="{kinds}chartStyle" '
        'Target="style1.xml"/></Relationships>'
    )
    types = "".join(
        f'<Override PartName="/xl/charts/{n}1.xml" '
        f'ContentType="application/vnd.ms-office.{t}+xml"/>'
        for n, t in (("style", "chartstyle"), ("colors", "chartcolorstyle"))
    )
    with zipfile.ZipFile(BASE) as z, zipfile.ZipFile(styled, "w") as made:
        for n in z.namelist():
            body = z.read(n)
            if n == "[Content_Types].xml":
                body = body.replace(b"</Types>", types.encode() + b"</Types>")
            made.writestr(n, body)
        made.writestr("xl/charts/_rels/chart1.xml.rels", rels)
        made.writestr("xl/charts/style1.xml", "<a/>")
        made.writestr("xl/charts/colors1.xml", "<b/>")
    with xlcraft.open(styled) as book:
        book.copy_sheet("Data", after="Other")
        book["Data (2)"].change_chart("Own", legend=None)
        assert [c.legend for c in book.charts if c.name == "Own"] == ["bottom", None]
        book.save(out)
    with zipfile.ZipFile(out) as z:
        assert z.read("xl/charts/style2.xml") == b"<a/>"
        assert z.read("xl/charts/colors2.xml") == b"<b/>"
        charts = [n for n in z.namelist() if re.fullmatch(r"xl/charts/chart\d\.xml", n)]
        ids = [i for n in charts for i in re.findall(rb'uniqueId val="([^"]+)"', z.read(n))]
    copied = [i for i in ids if not re.match(rb"\{0000", i)]
    assert len(copied) == len(set(copied)) > 0
