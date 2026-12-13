"""Pivot tables whose source renamed a header or gained a column, refreshed through xlcraft
against Excel's refreshes (xlio's capture ``pivot_source_change``, both platforms).

Each case's base (``tests/captures/xlio/files/pivot_source_change/<case>.xlsx``, built by xlio's
own module) is changed as the capture's job changed it, through xlcraft: ``Next`` (holding the
renamed headers) copied over ``Data``, or a column inserted into ``Data`` and written; then
``PT`` is refreshed through :meth:`xlcraft.Sheet.refresh_pivot` (the cache's fields rebuilt as
Excel rebuilds them: matched by name whatever the case, a field gone leaving the table, a new
column a field on no axis) and the pivot parts and cells, each cell's format resolved, are
compared with Excel's recordings, read as ``test_pivot_options`` reads them.
"""

from __future__ import annotations

import re
import shutil
import zipfile
from pathlib import Path
from typing import Any

import pytest
import xlio
from capture import archives
from capture.pivot_import import format_records, records

import xlcraft
from tests._onto import onto
from tests.test_pivot_options import CAPTURES, _plain, _rows

SUITE = "pivot_source_change"
_COLOR = ["Red", "Green", "Blue", "Red", "Green", "Blue", "Red", "Green"]
# xlio's capture/pivot_source_change.py CASES: the source range before the change, and the
# change (headers renamed through Next, or a column inserted with its header and values)
CASES: dict[str, tuple[str, Any]] = {
    "ren_row": ("A1:D9", "renamed"),
    "ren_col": ("A1:D9", "renamed"),
    "ren_data": ("A1:D9", "renamed"),
    "ren_unused": ("A1:D9", "renamed"),
    "ren_swap": ("A1:D9", "renamed"),
    "ren_inner": ("A1:D9", "renamed"),
    "ren_case": ("A1:D9", "renamed"),
    "ins_mid": ("A1:D9", ("C", "Color", _COLOR)),
    "ins_first": ("A1:D9", ("A", "Color", _COLOR)),
    "ins_named": ("A1:D9", ("C", "Units", _COLOR)),
    "fmt_ren_row": ("A1:D19", "renamed"),
    "fmt_ren_inner": ("A1:D19", "renamed"),
    "fmt_ins": ("A1:D19", ("B", "Color", _COLOR * 2 + _COLOR[:2])),
}


def test_every_case_is_here():
    assert sorted(CASES) == sorted(
        p.stem for p in archives.folder(CAPTURES / "files" / SUITE).glob("*.xlsx")
    )


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(CASES))
def test_a_source_changed_refreshes_as_excel_s(tmp_path, case, platform):
    base = tmp_path / "base.xlsx"
    shutil.copyfile(archives.folder(CAPTURES / "files" / SUITE) / f"{case}.xlsx", base)
    ref, change = CASES[case]
    last = int(ref.split(":")[1][1:])
    with xlcraft.open(base, platform=platform, author="user", on_notice="ignore") as book:
        if change == "renamed":
            book["Next"].copy_range(ref, onto(ref))
        else:
            letter, header, values = change
            book["Data"].insert_columns(letter)
            book["Data"].set_values(f"{letter}1", [[header], *[[v] for v in values[: last - 1]]])
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "out.xlsx")
    data = (tmp_path / "out.xlsx").read_bytes()
    assert _plain(records(data) + format_records(data)) == _plain(_rows(platform, SUITE, case))


def _source(book: xlcraft.Workbook, path: Path) -> str | None:
    book.save(path, recalculate="off")
    with xlio.open(path) as read:
        source = read["Pivot"].pivot_tables[0].cache.source
        assert source is not None
        return source.ref


def test_a_line_inserted_in_the_source_grows_it_at_once(tmp_path):
    """At the insert, not at the refresh, which then reads the new column and row."""
    path = archives.folder(CAPTURES / "files" / SUITE) / "ins_mid.xlsx"
    out = tmp_path / "out.xlsx"
    with xlcraft.open(path, platform="windows", on_notice="ignore") as book:
        data, pivot = book["Data"], book["Pivot"]
        assert _source(book, out) == "A1:D9"
        data.insert_columns("C")
        assert _source(book, out) == "A1:E9"
        data.insert_rows(5)
        assert _source(book, out) == "A1:E10"
        data.set_values("C1", [["Color"], *[["Red"]] * 9])
        data.set_values("A5", [["East", "Apples", "Red", 1000, 1]])
        before = max(v for row in pivot.values("A1:H20") for v in row if isinstance(v, float))
        pivot.refresh_pivot("PT")
        after = max(v for row in pivot.values("A1:H20") for v in row if isinstance(v, float))
        assert after == before + 1000
        book.save(out)
    with xlio.open(out) as read:
        fields = read["Pivot"].pivot_tables[0].cache.fields
        assert "Color" in [f.name for f in fields]


def _rewritten(source: Path, target: Path, part: str, old: bytes, new: bytes) -> Path:
    with zipfile.ZipFile(source) as z, zipfile.ZipFile(target, "w") as made:
        for info in z.infolist():
            body = z.read(info)
            if info.filename.startswith(part):
                assert old in body
                body = body.replace(old, new)
            made.writestr(info, body)
    return target


def test_refusals_have_a_code(tmp_path):
    """A value that counts the groups made by hand; a cache spelled as another program writes it."""
    grouped = archives.folder(CAPTURES / "files" / "pivot_group") / "discrete.grouped.xlsx"
    table = "xl/pivotTables/pivotTable"
    with xlio.open(grouped) as book:
        (held,) = [t for s in book for t in s.pivot_tables]
        (added,) = [k for k, f in enumerate(held.cache.fields) if not f.database_field]
        value = held.data_fields[0].field
    over = _rewritten(grouped, tmp_path / "over.xlsx", table, b'fld="%d"' % value,
                      b'fld="%d"' % added)  # fmt: skip
    foreign = tmp_path / "foreign.xlsx"
    with zipfile.ZipFile(grouped) as z, zipfile.ZipFile(foreign, "w") as made:
        for info in z.infolist():
            body = z.read(info)
            if info.filename.startswith("xl/pivotCache/pivotCacheDefinition"):
                body = re.sub(rb"<(/?)(\w+)(?=[\s/>])", rb"<\1x:\2", body)
                body = body.replace(b" xmlns=", b" xmlns:x=", 1)
            made.writestr(info, body)
    for path, code in ((over, "pivot.function"), (foreign, "pivot.source")):
        with xlcraft.open(path, on_notice="ignore") as book:
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                book["Pivot"].refresh_pivot("PT")
            book.save(tmp_path / "out.xlsx")  # the workbook is as it was
        assert caught.value.code == code
