"""A shared reading gives what a reading of its own gives (``xlcraft._reading``)."""

from __future__ import annotations

from pathlib import Path

import pytest
import xlio
from capture import archives

from xlcraft import _reading

CAPTURES = Path(__file__).parent / "captures"
# the workbooks at the top of the captures, and every twentieth of the archived ones
BOOKS = (
    sorted(CAPTURES.glob("*.xlsx"))
    + [
        book
        for archive in archives.all_archives()
        for book in sorted(
            archives.folder(archive.with_name(archive.name.removesuffix(archives.SUFFIX))).glob(
                "*.xlsx"
            )
        )
    ][::20]
)
REFS = [None, "A1", "B2:D10", "D10:B2", "C3", "a1:c3", "A1:XFD1048576", "$A$1:B2", "Z200"]


@pytest.fixture(autouse=True)
def _cleared():
    _reading.clear()
    yield
    _reading.clear()


@pytest.mark.parametrize("kept", [_reading._CELLS_KEPT, 0])
@pytest.mark.parametrize("path", BOOKS, ids=lambda p: p.stem)
def test_cells_are_xlios_cells(path, kept, monkeypatch):
    monkeypatch.setattr(_reading, "_CELLS_KEPT", kept)
    data = path.read_bytes()
    with xlio.open(path) as own:
        names = [s.name for s in own if s.kind == "worksheet"]
        for name in names:
            for ref in REFS:
                book = _reading.book(data)
                assert list(_reading.cells(book, name, ref)) == list(own.sheet(name).cells(ref))


def test_a_reading_is_shared_by_equal_bytes_and_limits():
    data = BOOKS[0].read_bytes()
    first = _reading.book(data)
    assert _reading.book(bytes(bytearray(data))) is first
    assert _reading.book(data, xlio.ReadLimits()) is not first


def test_readings_kept_are_the_last_few():
    datas = [p.read_bytes() for p in BOOKS[: _reading._KEPT + 1]]
    first = _reading.book(datas[0])
    for data in datas[1:]:
        _reading.book(data)
    assert _reading.book(datas[0]) is not first
