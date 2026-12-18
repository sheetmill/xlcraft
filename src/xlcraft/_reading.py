"""One reading of a package's bytes, shared by the steps of an edit that read the same bytes.

An edit's steps each read the package as written so far (the formats of a range, the layout of a
sheet, the pivot tables and their sources): the same bytes, read again by each. A reading here is
kept for bytes equal to those of the last few readings, per thread, so the steps share its parsed
parts, and a sheet's cells, streamed once, serve every later read of them. Nothing in a reading
changes as it is read: what it gives is what a reading of its own would give. A reading is never
closed by a step; it goes when newer ones replace it, or at :func:`clear`.
"""

from __future__ import annotations

import contextlib
import io
import itertools
import re
import threading
from collections import OrderedDict
from collections.abc import Iterable, Iterator
from dataclasses import dataclass, field

import xlio

_KEPT = 4  # an edit's package as written, as saved, as opened, and one more
_CELLS_KEPT = 200_000  # cells kept a reading, its sheets' together; past them a sheet is not kept
_A1 = re.compile(r"([A-Z]{1,3})([1-9][0-9]{0,6})")
_MAX_ROW, _MAX_COLUMN = 1_048_576, 16_384


@dataclass
class _Reading:
    book: xlio.Workbook
    cells: dict[str, list[xlio.Cell]] = field(default_factory=dict)
    held: int = 0  # cells kept, every sheet's


class _Kept(threading.local):
    def __init__(self) -> None:
        self.readings: OrderedDict[tuple[bytes, xlio.ReadLimits | None], _Reading] = OrderedDict()


_kept = _Kept()


def book(data: bytes, limits: xlio.ReadLimits | None = None) -> xlio.Workbook:
    """The reading of ``data``, a package's bytes, as ``xlio.open`` reads it with ``limits``."""
    key = (data, limits)
    readings = _kept.readings
    found = readings.get(key)
    if found is None:
        found = _Reading(xlio.open(io.BytesIO(data), limits=limits))
        readings[key] = found
        while len(readings) > _KEPT:  # not closed: a step may still be reading it
            readings.popitem(last=False)
    else:
        readings.move_to_end(key)
    return found.book


@contextlib.contextmanager
def shared(data: bytes, limits: xlio.ReadLimits | None = None) -> Iterator[xlio.Workbook]:
    """:func:`book`, for a ``with`` block that leaves it open for the next step."""
    yield book(data, limits)


def cells(book: xlio.Workbook, sheet: str, ref: str | None = None) -> Iterable[xlio.Cell]:
    """``book.sheet(sheet).cells(ref)``, from the sheet's cells streamed once a reading.

    The cells are kept where ``book`` is a reading of :func:`book` with xlio's default limits.
    Under those limits ``cells(ref)`` is the whole sheet's stream with the cells outside ``ref``
    left out, and the whole sheet's is checked against no limit: the same cells, in the same order.
    A ``ref`` other than one cell or a range in plain A1 form, uppercase, is streamed as asked; a
    sheet whose cells would take the reading past ``_CELLS_KEPT`` is read whole and not kept.
    """
    reading = next(
        (r for (_, limits), r in _kept.readings.items() if r.book is book and limits is None), None
    )
    box = None if ref is None else _box(ref)
    if reading is None or (ref is not None and box is None):
        return book.sheet(sheet).cells(ref)
    held = reading.cells.get(sheet)
    if held is None:
        room = _CELLS_KEPT - reading.held
        stream = book.sheet(sheet).cells()
        held = list(itertools.islice(stream, room + 1))
        if len(held) > room:  # streamed on, not held whole
            rest = itertools.chain(held, stream)
            if box is None:
                return rest
            r1, c1, r2, c2 = box
            return (c for c in rest if r1 <= c.row <= r2 and c1 <= c.column <= c2)
        reading.cells[sheet] = held
        reading.held += len(held)
    if box is None:
        return held
    r1, c1, r2, c2 = box
    return [c for c in held if r1 <= c.row <= r2 and c1 <= c.column <= c2]


def _box(ref: str) -> tuple[int, int, int, int] | None:
    """``ref``'s rows and columns, ordered, where it is one cell or a range in plain A1 form."""
    points = []
    for end in ref.split(":"):
        m = _A1.fullmatch(end)
        if m is None:
            return None
        column = 0
        for ch in m[1]:
            column = column * 26 + ord(ch) - 64
        row = int(m[2])
        if not (row <= _MAX_ROW and column <= _MAX_COLUMN):
            return None
        points.append((row, column))
    if len(points) > 2:
        return None
    (ra, ca), (rb, cb) = points[0], points[-1]
    return min(ra, rb), min(ca, cb), max(ra, rb), max(ca, cb)


def clear() -> None:
    """Let go of this thread's readings (a workbook closed)."""
    _kept.readings.clear()
