"""What an edit keeps: every part it does not change as stored, and the rest of a part it does.

Run over every workbook in ``tests/captures`` (most saved by Excel, on both platforms, holding
charts, drawings, pictures, pivot tables and caches, tables, notes, form controls, an embedded
workbook and a calculation chain): a save with no edit, and four edits of one cell.
"""

from __future__ import annotations

import re
import struct
import zipfile
from collections.abc import Callable
from pathlib import Path

import pytest
from capture import archives

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
WORKBOOKS = sorted(CAPTURES.rglob("*.xlsx")) + [
    book
    for archive in archives.all_archives()
    for book in sorted(
        archives.folder(archive.with_name(archive.name.removesuffix(archives.SUFFIX))).glob(
            "*.xlsx"
        )
    )
    # made by xlcraft 0.1.0, not by Excel: its #SPILL! points to a second copy of the error
    if book.name != "spillbody.xlsx"
]

# The parts a save changes with no edit: the document's modified time, as Excel's save does.
ALWAYS = {"docProps/core.xml"}

EDITS: dict[str, tuple[Callable[[xlcraft.Sheet], None], set[str]]] = {
    "number": (lambda s: s.set("Z200", 7), set()),
    "text": (
        lambda s: s.set("Z200", "a new text"),
        # a workbook without shared strings gains the part, its relationship and content type
        {"xl/sharedStrings.xml", "xl/_rels/workbook.xml.rels", "[Content_Types].xml"},
    ),
    "format": (lambda s: s.format("Z200", font=xlcraft.Font(bold=True)), {"xl/styles.xml"}),
    "formula": (lambda s: s.set_formula("Z200", "=1+1"), set()),
}


def _stored(path: Path) -> dict[str, tuple[int, bytes]]:
    """Each part's compression and its bytes as stored in the zip."""
    out = {}
    with zipfile.ZipFile(path) as z, path.open("rb") as f:
        for info in z.infolist():
            f.seek(info.header_offset)
            name_length, extra_length = struct.unpack("<HH", f.read(30)[26:30])
            f.seek(info.header_offset + 30 + name_length + extra_length)
            out[info.filename] = (info.compress_type, f.read(info.compress_size))
    return out


def _part(path: Path, name: str) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read(name).decode("utf-8")


def _renamed(old: str, new: str, file: str) -> bool:
    """Whether a pivot chart differs by the saved file's name in its source, and that alone."""
    name = re.compile(r"(<c:pivotSource>\s*<c:name>)\[[^\]]*\]")
    return name.search(new) is not None and name.sub(rf"\1[{file}]", old) == new


def _without_values(xml: str) -> str:
    """A sheet without its formulas' cached values and their types, which recalculation writes."""
    xml = re.sub(r'(<c\b[^>]*?)\s+t="[^"]*"([^>]*>\s*<f\b)', r"\1\2", xml)
    return re.sub(r"(</f>|<f [^>]*/>|<f/>)\s*(<v>[^<]*</v>|<v\s*/>)", r"\1", xml)


def _without_cell(xml: str, ref: str, row: int) -> str:
    """A sheet without the edited cell, the hints an edit keeps current and an emptied row."""
    xml = re.sub(rf'<c r="{ref}"[^>]*?(/>|>.*?</c>)', "", xml, flags=re.S)
    xml = re.sub(r' spans="[^"]*"', "", xml)
    xml = re.sub(r"<dimension [^>]*/>", "", xml)
    xml = re.sub(rf'<row r="{row}"[^>]*?(/>|>\s*</row>)', "", xml)
    return xml.replace("<sheetData></sheetData>", "<sheetData/>")


@pytest.mark.parametrize("path", WORKBOOKS, ids=lambda p: p.stem)
def test_a_save_without_edits_keeps_every_part_as_stored(tmp_path, path):
    out = tmp_path / "saved.xlsx"
    with xlcraft.open(path, on_notice="ignore") as book:
        book.save(out)
    before, after = _stored(path), _stored(out)
    assert set(after) == set(before)
    for name in before:
        if name in ALWAYS or before[name] == after[name]:
            continue
        if name.startswith("xl/charts/"):
            assert _renamed(_part(path, name), _part(out, name), out.name), name
            continue
        # a formula whose cached value is missing gets one (a workbook written by a script)
        assert name.startswith("xl/worksheets/"), name
        assert _without_values(_part(path, name)) == _without_values(_part(out, name)), name


def _without_mark(cache):
    text = re.sub(r'<ext uri="\{F4336242[^>]*>.*?</ext>', "", cache, flags=re.S)
    return re.sub(r"<extLst\b[^>]*>\s*</extLst>", "", text)


@pytest.mark.parametrize("kind", EDITS)
@pytest.mark.parametrize("path", WORKBOOKS, ids=lambda p: p.stem)
def test_a_cell_edit_changes_only_what_it_concerns(tmp_path, path, kind):
    edit, also = EDITS[kind]
    out = tmp_path / "edited.xlsx"
    with xlcraft.open(path, on_notice="ignore") as book:
        sheet = book.sheets[0]
        edited = book._pkg.sheet(sheet.name).part
        edit(sheet)
        book.save(out)
    before, after = _stored(path), _stored(out)
    assert set(before) <= set(after)
    assert set(after) - set(before) <= also
    for name in before:
        if before[name] == after[name] or name in ALWAYS | also:
            continue
        old, new = _part(path, name), _part(out, name)
        if name == edited:
            old, new = _without_cell(old, "Z200", 200), _without_cell(new, "Z200", 200)
        if name.startswith("xl/pivotCache/pivotCacheDefinition"):
            # the file says its source is as the cache holds it, and it is not: the mark goes
            assert "dataSourceClean>1<" in old, name
            assert _without_mark(old) == _without_mark(new), name
            continue
        if name.startswith("xl/charts/"):
            assert _renamed(old, new, out.name), name
            continue
        assert name.startswith("xl/worksheets/"), name
        assert _without_values(old) == _without_values(new), name
