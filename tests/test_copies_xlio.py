"""Copies of tables, notes, threads and drawings against Excel's (xlio's captures ``copies``,
``note_copy``; ``capture/copies_import.py``).

Each case's copy, as Excel made it on both platforms (by keys and by the object model, which
agree), is made by ``copy_range`` on the same base and compared part by part, as xlio's own
test compares its writers: the tables copied, the notes, threads and their boxes, the drawings'
anchors, ids, names and images, and every sheet's formulas. Random ids are compared by their
pattern, not their value; the boxes Excel measures again on opening the base are left out.
"""

from __future__ import annotations

import io
import re
import shutil
import zipfile
from pathlib import Path

import pytest
from capture import copies_import as ci

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "xlio"
FILES = CAPTURES / "files" / "copies"
SOURCES = ("E2", "E4")
Records = list[tuple[str, str, str]]


def _recording(platform: str, suite: str) -> dict[str, Records]:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    out: dict[str, Records] = {}
    for line in (folder / f"{suite}.tsv").read_text(encoding="utf-8").splitlines():
        if line and not line.startswith(("#", "case\t")):
            case, kind, index, xml = line.split("\t", 3)
            out.setdefault(case, []).append((kind, index, xml))
    return out


def _records(data: bytes) -> Records:
    return [(r[0], r[1], r[2]) for r in ci.records(data)]


def _as_excel_saves(path: Path) -> bytes:
    """The base with its totals row's formula as Excel saves it, ``SUBTOTAL(109,Sales[Qty])``
    (XlsxWriter writes ``[Qty]``, which xlrecalc's loader does not read twice on one sheet yet:
    :func:`test_a_bare_totals_reference_copied_on_its_sheet`)."""
    out = io.BytesIO()
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename.startswith("xl/worksheets/"):
                body = body.replace(b"SUBTOTAL(109,[Qty])", b"SUBTOTAL(109,Sales[Qty])")
            dst.writestr(info, body)
    return out.getvalue()


def _ours(tmp_path: Path, name: str, platform: str) -> Records:
    source, dest = ci.COPIES[name]
    if "!" not in dest:
        dest = f"Data!{dest}"
    dests = [dest, f"Data!{ci.TWICE_AT}"] if name == "table twice" else [dest]
    path = tmp_path / "base.xlsx"
    path.write_bytes(_as_excel_saves(FILES / "copies_base.xlsx"))
    with xlcraft.open(path, platform=platform) as book:
        for d in dests:
            book["Data"].copy_range(source, d)
        book.save(tmp_path / "out.xlsx")
    return _records((tmp_path / "out.xlsx").read_bytes())


def _parts(records: Records, kind: str) -> dict[str, str]:
    """Sheet name -> the part of ``kind`` (``table``, ``comments``, ...) beside it, joined."""
    out: dict[str, str] = {}
    for sheet, index, xml in records:
        if index.split()[0] == kind and not index.startswith("drawing rels"):
            out[sheet] = out.get(sheet, "") + xml
    return out


def _tables(records: Records) -> dict[str, str]:
    out = {}
    for _, index, xml in records:
        if index.startswith("table "):
            name = re.search(r' name="([^"]*)"', xml)
            assert name is not None
            plain = re.sub(r'\s(?:xr|xr3):uid="[^"]*"', "", xml)
            out[name[1]] = re.sub(r'\sdataDxfId="\d+"', "", plain)
    return out


def _dxf_count(records: Records) -> int:
    xml = next(x for _, i, x in records if i == "dxfs")
    return len(re.findall(r"<dxf>", xml))


def _comments(xml: str) -> list[tuple[str, str, str]]:
    """(cell, author, text) of each note, a thread's placeholder author as ``tc``."""
    authors = re.findall(r"<author>(.*?)</author>", xml)
    out = []
    for m in re.finditer(r'<comment ref="([^"]*)" authorId="(\d+)"[^>]*>(.*?)</comment>', xml):
        author = authors[int(m[2])]
        text = "".join(re.findall(r"<t(?:\s[^>]*)?>(.*?)</t>", m[3]))
        out.append((m[1], "tc" if author.startswith("tc=") else author, text))
    return out


def _threads(xml: str) -> list[tuple[str, str]]:
    return [(m[1], m[2]) for m in re.finditer(
        r'<threadedComment ref="([^"]*)" dT="[^"]*" personId="[^"]*" id="[^"]*">'
        r"<text>(.*?)</text>", xml)]  # fmt: skip


def _shapes(xml: str) -> list[tuple[str, str, str]]:
    """(anchor, row, column) of each note box."""
    out = []
    for s in re.findall(r"<v:shape .*?</v:shape>", xml, re.S):
        anchor = re.search(r"<x:Anchor>(.*?)</x:Anchor>", s, re.S)
        row = re.search(r"<x:Row>(\d+)", s)
        col = re.search(r"<x:Column>(\d+)", s)
        assert anchor is not None
        assert row is not None
        assert col is not None
        out.append((re.sub(r"\s+|\\r\\n", "", anchor[1]), row[1], col[1]))
    return out


def _anchors(xml: str) -> list[tuple[str, ...]]:
    out = []
    for a in re.findall(r"<xdr:(?:two|one)CellAnchor.*?</xdr:(?:two|one)CellAnchor>", xml):
        kind = a[5 : a.index(">")]
        markers = " ".join(re.findall(r"<xdr:(?:col|colOff|row|rowOff)>(\d+)", a))
        ext = re.findall(r'<xdr:ext cx="\d+" cy="\d+"/>', a)
        cnv = re.search(r'<xdr:cNvPr id="(\d+)" name="([^"]*)"', a)
        assert cnv is not None
        off = re.search(r"<a:off [^>]*/>", a)
        out.append((kind, markers, *ext, cnv[1], cnv[2], off[0] if off else ""))
    return out


def _formulas(records: Records) -> dict[str, str]:
    return {sheet: xml for sheet, index, xml in records if index == "formulas"}


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("name", list(ci.COPIES))
def test_copies_as_excel_pastes_them(tmp_path, platform, name):
    captured = _recording(platform, "copies")
    excel = captured[f"{name} by keys"]
    assert [(k, i) for k, i, _ in captured[f"{name} by object"]] == [(k, i) for k, i, _ in excel]
    ours = _ours(tmp_path, name, platform)
    base = _records((FILES / "copies_base.xlsx").read_bytes())
    # cells: every sheet's formulas
    assert _formulas(ours) == _formulas(excel)
    # tables: the copies as Excel's, a new differential format for each
    assert _tables(ours) == {n: t for n, t in _tables(excel).items() if n != "Sales"} | {
        "Sales": _tables(ours)["Sales"]
    }
    assert _dxf_count(ours) - _dxf_count(base) == _dxf_count(excel) - 1
    # notes and threads: the copies (not the sources, which Excel reads and measures again),
    # each with its source's text
    for sheet in ("Data", "Other"):
        ours_notes = _comments(_parts(ours, "comments").get(sheet, ""))
        excel_notes = _comments(_parts(excel, "comments").get(sheet, ""))
        assert [n[:2] for n in ours_notes] == [n[:2] for n in excel_notes], sheet
        for notes, own in ((ours_notes, ours), (excel_notes, excel)):
            sources = {n[1]: n[2] for n in _comments(_parts(own, "comments")["Data"])
                       if n[0] in SOURCES}  # fmt: skip
            assert all(n[2] == sources[n[1]] for n in notes), sheet
        ours_threads = _threads(_parts(ours, "threadedComment").get(sheet, ""))
        assert ours_threads == _threads(_parts(excel, "threadedComment").get(sheet, "")), sheet
        if platform == "windows":
            ours_shapes = _shapes(_parts(ours, "vmlDrawing").get(sheet, ""))
            excel_shapes = _shapes(_parts(excel, "vmlDrawing").get(sheet, ""))
            skip = 2 if sheet == "Data" else 0  # the sources' boxes, which Excel measures again
            assert ours_shapes[skip:] == excel_shapes[skip:], sheet
    # drawings
    for sheet in ("Data", "Other"):
        ours_anchors = _anchors(_parts(ours, "drawing").get(sheet, ""))
        excel_anchors = _anchors(_parts(excel, "drawing").get(sheet, ""))
        if platform == "mac":  # Excel for Mac measures the base's shapes again on opening it
            ours_anchors = [tuple(x for x in a if "ext" not in x)[:-1] for a in ours_anchors]
            excel_anchors = [tuple(x for x in a if "ext" not in x)[:-1] for a in excel_anchors]
        assert ours_anchors == excel_anchors, sheet


def _with_sizes(data: bytes, sizes: dict[tuple[str, str], tuple[str, str]]) -> bytes:
    """``data`` with each source note's box given a size, by (row, column) as VML numbers them."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename.endswith(".vml"):

                def one(m: re.Match[bytes]) -> bytes:
                    row = re.search(rb"<x:Row>(\d+)", m[0])
                    col = re.search(rb"<x:Column>(\d+)", m[0])
                    assert row is not None
                    assert col is not None
                    w, h = sizes[row[1].decode(), col[1].decode()]
                    shape = re.sub(rb"width:[\d.]+(?:pt|in)", b"width:" + w.encode() + b"pt", m[0])
                    return re.sub(
                        rb"height:[\d.]+(?:pt|in)", b"height:" + h.encode() + b"pt", shape
                    )

                body = re.sub(rb"<v:shape .*?</v:shape>", one, body, flags=re.S)
            dst.writestr(info, body)
    return out.getvalue()


def _boxes(records: Records, sheet: str) -> list[tuple[str, ...]]:
    """(row, column, anchor, left, top, width, height) of each note box on ``sheet``."""
    out = []
    xml = _parts(records, "vmlDrawing").get(sheet, "")
    for shape in re.findall(r"<v:shape .*?</v:shape>", xml, re.S):
        anchor = re.search(r"<x:Anchor>(.*?)</x:Anchor>", shape, re.S)
        row = re.search(r"<x:Row>(\d+)", shape)
        col = re.search(r"<x:Column>(\d+)", shape)
        assert anchor is not None
        assert row is not None
        assert col is not None
        style = {
            k: str(float(v) * (72 if u == "in" else 1))
            for k, v, u in re.findall(
                r"(margin-left|margin-top|width|height):([\d.]+)(pt|in)", shape
            )
        }
        sizes = (str(float(style.get(k, "0"))) for k in ("margin-left", "margin-top", "width",
                                                         "height"))  # fmt: skip
        out.append((row[1], col[1], re.sub(r"\s|\\r\\n", "", anchor[1]), *sizes))
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(ci.NOTE_COPY))
def test_a_copied_note_box_as_excel_places_it(tmp_path, platform, case):
    """At the default place for its new cell, the source's size kept (capture ``note_copy``)."""
    excel = _recording(platform, "note_copy")[case]
    sources = {(b[0], b[1]): (b[5].removesuffix(".0"), b[6].removesuffix(".0"))
               for b in _boxes(excel, "Data") if b[1] == "1"}  # fmt: skip
    base = (FILES / "note_copy_base.xlsx").read_bytes()
    path = tmp_path / "base.xlsx"
    path.write_bytes(_with_sizes(base, sources))  # the sources' sizes as Excel measured them
    with xlcraft.open(path, platform=platform) as book:
        book["Data"].copy_range(ci.NOTE_COPY_AREA, ci.NOTE_COPY[case])
        book.save(tmp_path / "out.xlsx")
    ours = _records((tmp_path / "out.xlsx").read_bytes())
    dest_sheet = ci.NOTE_COPY[case].partition("!")[0]
    copied = [b for b in _boxes(ours, dest_sheet) if b[1] != "1"]
    assert copied == [b for b in _boxes(excel, dest_sheet) if b[1] != "1"]
    assert _comments(_parts(ours, "comments")[dest_sheet]) == _comments(
        _parts(excel, "comments")[dest_sheet]
    )


def test_a_copied_thread_box_on_the_mac(tmp_path):
    """Excel for Mac's placeholder size, 104 by 69 points (capture ``copies``, K4)."""
    excel = _recording("mac", "copies")["notes same by keys"]
    (box,) = [b for b in _boxes(excel, "Data") if (b[0], b[1]) == ("3", "10")]
    path = tmp_path / "base.xlsx"
    shutil.copyfile(FILES / "copies_base.xlsx", path)
    with xlcraft.open(path, platform="mac") as book:
        book["Data"].copy_range("E4", "K4")
        book.save(tmp_path / "out.xlsx")
    ours = _records((tmp_path / "out.xlsx").read_bytes())
    (copied,) = [b for b in _boxes(ours, "Data") if (b[0], b[1]) == ("3", "10")]
    assert copied == box


def test_a_copy_over_a_note_writes_it_over(tmp_path):
    """The destination's note and thread go, the source's come (a note written over goes)."""
    path = tmp_path / "base.xlsx"
    shutil.copyfile(FILES / "copies_base.xlsx", path)
    with xlcraft.open(path) as book:
        book["Data"].copy_range("E2", "E4")  # E2's note onto E4's thread
        book.save(tmp_path / "out.xlsx")
    ours = _records((tmp_path / "out.xlsx").read_bytes())
    notes = _comments(_parts(ours, "comments")["Data"])
    assert [n[:2] for n in notes] == [("E2", "Ann"), ("E4", "Ann")]
    assert _threads(_parts(ours, "threadedComment").get("Data", "")) == []
    assert [n[2] for n in notes] == ["a note", "a note"]


@pytest.mark.xfail(strict=True, reason="xlrecalc's loader: one bare [Qty] per sheet (reported)")
def test_a_bare_totals_reference_copied_on_its_sheet(tmp_path):
    """A table whose totals row reads ``[Qty]`` (XlsxWriter's form), copied on its sheet."""
    path = tmp_path / "base.xlsx"
    shutil.copyfile(FILES / "copies_base.xlsx", path)
    with xlcraft.open(path) as book:
        book["Data"].copy_range("A1:C6", "A13")
        book.save(tmp_path / "out.xlsx")
    formulas = _formulas(_records((tmp_path / "out.xlsx").read_bytes()))["Data"]
    assert "B18=SUBTOTAL(109,[Qty])" in formulas
