"""The cells of a sheet that belong together: arrays, spills and pivot tables (private module).

Excel lets no one change part of an array formula entered with Ctrl+Shift+Enter, nor a pivot
table's cells; a value in a formula's spilled cells makes the formula ``#SPILL!``, and emptying one
does nothing (capture ``overwrites``, both platforms).
"""

from __future__ import annotations

import bisect
import re
from collections.abc import Iterable, Iterator
from html import unescape

import xlio

from xlcraft._refs import area

Box = tuple[int, int, int, int]


def meets(a: Box, b: Box) -> bool:
    return a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]


def within(a: Box, b: Box) -> bool:
    """Whether ``b`` holds all of ``a``."""
    return b[0] <= a[0] and a[2] <= b[2] and b[1] <= a[1] and a[3] <= b[3]


class Boxes:
    """Ranges of a sheet none of which overlap, found by a cell or an area."""

    def __init__(self, boxes: Iterable[Box]) -> None:
        self._boxes: dict[Box, None] = {}
        self._rows: dict[int, list[tuple[int, Box]]] = {}  # by column: the first row and the box
        for box in sorted(boxes):
            self._boxes[box] = None
            for column in range(box[1], box[3] + 1):
                self._rows.setdefault(column, []).append((box[0], box))

    def __bool__(self) -> bool:
        return bool(self._boxes)

    def __iter__(self) -> Iterator[Box]:
        return iter(tuple(self._boxes))

    def at(self, row: int, column: int) -> Box | None:
        """The range that holds the cell."""
        held = self._rows.get(column)
        if not held:
            return None
        k = bisect.bisect(held, row, key=lambda entry: entry[0]) - 1
        box = held[k][1] if k >= 0 else None
        return box if box is not None and row <= box[2] and box in self._boxes else None

    def meeting(self, area: Box) -> list[Box]:
        """The ranges that share a cell with ``area``."""
        if not self._boxes:
            return []
        if area[:2] == area[2:]:
            found = self.at(*area[:2])
            return [] if found is None else [found]
        return [box for box in self._boxes if meets(box, area)]

    def drop(self, box: Box) -> None:
        self._boxes.pop(box, None)


class Held:
    """A sheet's arrays and spills, as its part holds them, and its pivot tables' cells.

    ``pivots``: the pivot tables' parts.
    """

    def __init__(self, sheet: xlio.Sheet, pivots: Iterable[bytes]) -> None:
        arrays, spills = [], []
        self.formulas: dict[Box, str] = {}  # the spills'
        for f in sheet.formulas():
            if f.formula.kind != "array" or f.formula.ref is None:
                continue
            box = area(f.formula.ref)
            if box[:2] == box[2:]:
                continue  # in a cell of its own, as any formula
            if f.cm is None:
                arrays.append(box)
            elif box[:2] == (f.row, f.column):
                spills.append(box)
                self.formulas[box] = f.formula.text or ""
        self.arrays = Boxes(arrays)
        self.spills = Boxes(spills)
        # the header cells of the sheet's tables: the table and the column's place in it
        self.headers: dict[tuple[int, int], tuple[str, int]] = {}
        self.columns: dict[str, list[str]] = {}  # each table's column names
        for found in sheet.tables:
            if found.header_row_count:
                r1, c1, _, c2 = area(found.ref)
                self.columns[found.display_name] = [c.name for c in found.columns]
                for c in range(c1, c2 + 1):
                    self.headers[r1, c] = (found.display_name, c - c1)
        self.pivots: list[tuple[str, Box]] = []
        for xml in pivots:
            name, boxes = pivot_boxes(xml)
            self.pivots += [(name, box) for box in boxes]

    def named_in(self, box: Box) -> list[str]:
        """The tables that have a header cell in ``box``."""
        if box[:2] == box[2:]:
            found = self.headers.get(box[:2])
            return [] if found is None else [found[0]]
        return sorted({t for at, (t, _) in self.headers.items() if meets((*at, *at), box)})


def pivot_boxes(xml: bytes) -> tuple[str, list[Box]]:
    """A pivot table's name and cells: its body, and each report filter's name and choice above."""
    root = _TABLE.search(xml)
    location = _LOCATION.search(xml)
    if root is None or location is None:
        return "", []
    body = area(_attr(location[1], "ref") or "A1")
    boxes = [body]
    fields = _PAGES.search(xml)
    count = len(_PAGE.findall(fields[0])) if fields is not None else 0
    down = int(_attr(location[1], "rowPageCount") or 0) or count
    across = int(_attr(location[1], "colPageCount") or 0) or 1
    top = body[0] - 1 - down  # an empty row parts them from the body
    for k in range(count):
        over = _attr(root[1], "pageOverThenDown") in ("1", "true")
        row, column = divmod(k, across) if over else divmod(k, down)[::-1]
        at = (top + row, body[1] + 3 * column)  # and an empty column from each other
        boxes.append((*at, at[0], at[1] + 1))
    return _attr(root[1], "name") or "", boxes


_TABLE = re.compile(rb"<(?:\w+:)?pivotTableDefinition\b([^>]*)>")
_LOCATION = re.compile(rb"<(?:\w+:)?location\b([^>]*)>")
_PAGES = re.compile(rb"<(?:\w+:)?pageFields\b.*?</(?:\w+:)?pageFields>", re.S)
_PAGE = re.compile(rb"<(?:\w+:)?pageField\b")


def _attr(attrs: bytes, name: str) -> str | None:
    m = re.search(rf"""\s{name}\s*=\s*(?:"([^"]*)"|'([^']*)')""", attrs.decode())
    return None if m is None else unescape(m[1] if m[1] is not None else m[2])
