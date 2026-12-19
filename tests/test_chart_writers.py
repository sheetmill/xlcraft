"""Charts openpyxl and XlsxWriter write, edited (``capture/chart_writers.py``)."""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

import pytest
from capture.chart_writers import CHANGES, KINDS, WHOLE, WRITERS, base_name, operate

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
OPERATIONS = [(n, "") for n in WHOLE] + [(n, k) for n, (_, kinds) in CHANGES.items() for k in kinds]
# how Excel writes it is not recorded (``chart.feature``)
REFUSED = {("xlsxwriter", "markers_off", "scatter"), ("xlsxwriter", "labels", "pie"),
           ("openpyxl", "labels", "pie")}  # fmt: skip


def _parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def _made(source: Path, name: str, kind: str, out: Path) -> str:
    """Make one operation and save; the code it was refused with, if it was."""
    with xlcraft.open(source, on_notice="ignore") as book:
        before = book.charts
        (code,) = operate(book, name, kind or None).values()
        if code:
            assert book.charts == before
        else:
            book.save(out)
    return code


def _elements(data: bytes) -> Any:
    """A part's elements, however its names are prefixed and its tags spaced."""

    def of(e: ET.Element) -> Any:
        random = e.tag.endswith(("uniqueId", "creationId"))
        held = {} if random else dict(sorted(e.attrib.items()))
        return e.tag, held, (e.text or "").strip(), [of(c) for c in e]

    return of(ET.fromstring(data))


def test_every_chart_is_read() -> None:
    for writer in WRITERS:
        with xlcraft.open(CAPTURES / base_name(writer)) as book:
            charts = book.charts
        assert [c.kind for c in charts] == [*KINDS[:-1], "column", "column"]
        assert all(c.modeled for c in charts)
        combo = charts[5]
        assert [(s.kind, s.secondary) for s in combo.series] == [("column", False), ("line", True)]
        assert combo.secondary_axis is not None
        assert combo.secondary_axis.title == "Second"
        assert {s.values for s in charts[0].series} == {
            "xlsxwriter": {"Data!$B$2:$B$8", "Data!$C$2:$C$8"},
            "openpyxl": {"'Data'!$B$2:$B$8", "'Data'!$C$2:$C$8"},
        }[writer]


@pytest.mark.parametrize("writer", WRITERS)
@pytest.mark.parametrize(("name", "kind"), OPERATIONS)
def test_each_operation_is_made_or_refused(
    writer: str, name: str, kind: str, tmp_path: Path
) -> None:
    out = tmp_path / "out.xlsx"
    code = _made(CAPTURES / base_name(writer), name, kind, out)
    if (writer, name, kind) in REFUSED:
        assert code == "chart.feature"
        return
    assert code == ""
    parts = _parts(out)
    for part, data in parts.items():
        if part.endswith((".xml", ".rels")):
            ET.fromstring(data)
    for part, data in parts.items():
        if re.fullmatch(r"xl/charts/chart\d+\.xml", part):
            for number in ("idx", "order"):
                found = re.findall(
                    rb"<(?:c:)?ser>\s*(?:<(?:c:)?idx [^>]*>\s*)?<(?:c:)?" + number.encode()
                    + rb' val="(\d+)"', data,
                )  # fmt: skip
                assert len(found) == len(set(found)), part


def _tightened(source: Path, target: Path) -> Path:
    """openpyxl's file with its charts' and drawings' names prefixed and tags closed as Excel's."""
    spaces = "http://schemas.openxmlformats.org/drawingml/2006/"
    named = {"charts/chart": ("chart", "c"), "drawings/drawing": ("spreadsheetDrawing", "xdr")}
    with zipfile.ZipFile(target, "w") as z:
        for part, data in _parts(source).items():
            for start, (space, prefix) in named.items():
                if re.fullmatch(rf"xl/{start}\d+\.xml", part):
                    text = data.decode().replace(" />", "/>")
                    text = text.replace(
                        f'xmlns="{spaces}{space}"', f'xmlns:{prefix}="{spaces}{space}"'
                    )
                    text = re.sub(r"<(/?)(?![\w.-]+:|\?|!)([A-Za-z])", rf"<\1{prefix}:\2", text)
                    data = text.encode()
            z.writestr(part, data)
    return target


@pytest.mark.parametrize(("name", "kind"), OPERATIONS)
def test_the_spelling_of_a_part_changes_no_result(name: str, kind: str, tmp_path: Path) -> None:
    """openpyxl's file and the same with Excel's prefixes: the same elements after each edit."""
    own, like_excel = tmp_path / "own.xlsx", tmp_path / "like_excel.xlsx"
    base = CAPTURES / base_name("openpyxl")
    if ("openpyxl", name, kind) in REFUSED:
        return
    assert _made(base, name, kind, own) == ""
    assert _made(_tightened(base, tmp_path / "tight.xlsx"), name, kind, like_excel) == ""
    ours, theirs = _parts(own), _parts(like_excel)
    assert set(ours) == set(theirs)
    for part in ours:
        if re.fullmatch(r"xl/(charts|drawings)/\w+\d+\.xml", part):
            assert _elements(ours[part]) == _elements(theirs[part]), part


def test_text_labels_given_as_numbers_are_cached_as_text(tmp_path: Path) -> None:
    """openpyxl's categories are a ``numRef`` over texts, which Excel makes a ``strRef``."""
    with xlcraft.open(CAPTURES / base_name("openpyxl")) as book:
        book["Data"].insert_rows(4, 1)
        book.save(tmp_path / "out.xlsx")
    with xlcraft.open(tmp_path / "out.xlsx") as book:
        (series, _) = book.charts[0].series
    assert series.cached_categories == (
        "North", "South", None, "East", "West", "Central", "Coast", "Hills",
    )  # fmt: skip
    chart = _parts(tmp_path / "out.xlsx")["xl/charts/chart1.xml"].decode()
    assert re.search(r"<cat>\s*<strRef>", chart)


def test_a_picture_goes_beside_openpyxl_s_charts(tmp_path: Path) -> None:
    from tests.test_pictures import _png

    with xlcraft.open(CAPTURES / base_name("openpyxl")) as book:
        book["Data"].insert_picture("T40", _png(4, 4))
        book.save(tmp_path / "out.xlsx")
    with xlcraft.open(tmp_path / "out.xlsx") as book:
        assert len(book.charts) == 7
    assert "xl/media/image1.png" in _parts(tmp_path / "out.xlsx")


@pytest.mark.parametrize("writer", WRITERS)
def test_a_title_removed_leaves_no_automatic_one(writer: str, tmp_path: Path) -> None:
    """Excel gives a chart of one series an automatic title unless the file says it is deleted."""
    out = tmp_path / "out.xlsx"
    assert _made(CAPTURES / base_name(writer), "title_none", "pie", out) == ""
    assert re.search(rb'autoTitleDeleted val="1"', _parts(out)["xl/charts/chart4.xml"])


@pytest.mark.parametrize("recording", ["chart_writers_mac.tsv", "windows/chart_writers.tsv"])
def test_excel_opens_every_file_made(recording: str) -> None:
    """Excel opened each (on Windows with repairs refused), and its save holds series."""
    rows = [r.split("\t") for r in
            (CAPTURES / recording).read_text("utf-8").splitlines()[2:]]  # fmt: skip
    made = {(w, n) for w in WRITERS for n in (*WHOLE, *CHANGES)}
    assert {(r[0], r[1]) for r in rows} == made
    assert {r[2] for r in rows} == {"opened"}
    assert all(int(r[3]) > 0 for r in rows)
