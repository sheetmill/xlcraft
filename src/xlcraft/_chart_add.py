"""Charts made as Insert > Chart makes them, on xlio's chart templates (private module).

The data rule (capture ``chart_data_rule``, both platforms alike): the series run down the
columns where the range has more rows than columns, else along the rows. Of the range's first row
(series by columns; the first column of series by rows), the cells past the first name the series
where they are all texts, or where the top-left cell is blank; the first column (the first row)
below the names gives the categories where its cells are texts or dates, or where the top-left
cell is blank, and is one more series where they are numbers. A scatter chart takes that first
line as its x values whatever it holds, whenever two lines or more are left. Insert > Chart gives
each chart an automatic title and, with two series or more, a legend at the bottom; its size is
5 by 3 inches (360 by 216 points; xlio's capture ``chart_template``, both platforms). Bar, line and
pie charts take the column chart's series every time (capture ``chart_data_rule_more``, both
platforms), a pie its legend with one series too.
"""

from __future__ import annotations

from dataclasses import dataclass, fields
from typing import Any

import xlformat
import xlio

from xlcraft import _chart_caches
from xlcraft._chart_view import ChartAxis
from xlcraft._errors import UnsupportedError
from xlcraft._refs import PlatformName, address, area

KINDS = {
    "column": ("barChart", "col"),
    "bar": ("barChart", "bar"),
    "line": ("lineChart", "col"),
    "pie": ("pieChart", "col"),
    "scatter": ("scatterChart", "col"),
}
GROUPINGS = {"clustered": "clustered", "stacked": "stacked", "percent_stacked": "percentStacked",
             "standard": "standard"}  # fmt: skip
WIDTH, HEIGHT = 360.0, 216.0  # Insert > Chart's 5 by 3 inches, in points


@dataclass(frozen=True, slots=True)
class Planned:
    """One series as the data rule gives it: references with their sheet, or ``None``."""

    name: str | None
    categories: str | None  # a scatter chart's x values
    values: str
    numbers: bool = False  # categories of dates or numbers alone, written as numbers


def _kind_of(value: Any, code: str) -> str:
    """``blank``, ``text``, ``date`` or ``number``: what the rule reads of a cell."""
    if value is None or value == "":
        return "blank"
    if isinstance(value, str):
        return "text"
    if isinstance(value, float | int) and not isinstance(value, bool):
        return "date" if xlformat.NumberFormat.parse(code).is_date else "number"
    return "text"  # a logical or an error is no number for the rule (not captured)


def plan(
    data: bytes, sheet: str, ref: str, kind: str, series_in: str | None = None
) -> list[Planned]:  # fmt: skip
    """The series Insert > Chart makes of ``ref`` on ``sheet`` (module doc).

    ``series_in``: ``"rows"`` or ``"columns"`` over the rule's choice.
    """
    cells = _chart_caches.Cells(data)
    grid = cells.area(sheet, ref)
    assert grid is not None
    kinds = [[_kind_of(c.value, c.format) for c in row] for row in grid]
    r1, c1, r2, c2 = area(ref.replace("$", ""))
    rows, columns = r2 - r1 + 1, c2 - c1 + 1
    by_columns = rows > columns if series_in is None else series_in == "columns"
    # lines along which the series run: (cells' kinds, a function from position to address)
    count, length = (columns, rows) if by_columns else (rows, columns)

    def at(line: int, k: int) -> tuple[int, int]:
        return (r1 + k, c1 + line) if by_columns else (r1 + line, c1 + k)

    def kind_at(line: int, k: int) -> str:
        r, c = at(line, k)
        return kinds[r - r1][c - c1]

    corner = kind_at(0, 0) == "blank"
    heads = [kind_at(line, 0) for line in range(1, count)]
    named = corner or (bool(heads) and all(h == "text" for h in heads))
    start = 1 if named else 0
    first = [kind_at(0, k) for k in range(start, length)]
    if kind == "scatter":
        categorized = count > 1
    else:
        categorized = corner or (
            count > 1 and bool(first) and all(f in ("text", "date") for f in first)
        )
    named_sheet = _chart_caches._sheet(sheet)

    def place(r: int, c: int) -> str:
        return f"${address(1, c)[:-1]}${r}"

    def span(line: int, top: int) -> str | None:
        if top >= length:
            return None
        a, b = at(line, top), at(line, length - 1)
        return f"{named_sheet}!{place(*a)}" + ("" if a == b else f":{place(*b)}")

    def cell(line: int) -> str:
        return f"{named_sheet}!{place(*at(line, 0))}"

    out = []
    for line in range(1 if categorized else 0, count):
        values = span(line, start)
        if values is None:
            continue
        numbers = all(f in ("date", "number", "blank") for f in first) and any(
            f != "blank" for f in first
        )
        out.append(Planned(
            cell(line) if named else None, span(0, start) if categorized else None, values,
            numbers,
        ))  # fmt: skip
    return out


def box_of(layout: Any, row: int, column: int, width: float, height: float) -> xlio.edit.DrawingBox:
    """Where Insert > Chart puts a chart of ``width`` by ``height`` points at the cell.

    A two-cell anchor from the cell's top-left corner (xlio's capture ``chart_template``).
    """
    from xlcraft._layout import picture_box

    found = picture_box(layout, row, column, round(width * 12700), round(height * 12700))
    anchor = xlio.Anchor("twoCell", from_=found.anchor.from_, to=found.anchor.to)
    return xlio.edit.DrawingBox(anchor, found.left, found.top, found.width, found.height)


def caches(
    data: bytes, kind: str, planned: list[Planned], platform: PlatformName
) -> list[tuple[Any, Any, Any]]:  # fmt: skip
    """Each series' name, categories and values caches, as the cache writer computes them."""
    cells = _chart_caches.Cells(data, None, platform)
    out = []
    for p in planned:
        name = None
        if p.name is not None:
            name = _chart_caches.compute(
                xlio.ChartData("", "strRef"), p.name, cells, visible_only=True, name=True
            )
        categories = None
        if p.categories is not None:
            typed = "numRef" if kind == "scatter" or p.numbers else "strRef"
            categories = _chart_caches.compute(
                xlio.ChartData("", typed), p.categories, cells, visible_only=True,
                x_values=kind == "scatter",
            )  # fmt: skip
        values = _chart_caches.compute(
            xlio.ChartData("", "numRef"), p.values, cells, visible_only=True
        )
        out.append((name, categories, values))
    return out


# what xlio's set_axis writes of an axis (xlio's capture chart_features); the rest is refused
_AXIS_WRITTEN = ("deleted", "major_gridlines", "minor_gridlines", "kind")


def axes_of(kind: str, **given: ChartAxis | None) -> list[tuple[str, dict[str, Any]]]:
    """Each axis given, at its place in the kind's template, with the settings xlio writes.

    Raises:
        ValueError: An axis the kind has not.
        UnsupportedError: ``chart.feature``: a setting whose form no capture records yet.
    """
    places = {
        "scatter": {"x_axis": "chart/plotArea/valAx", "y_axis": "chart/plotArea/valAx[1]"},
        "pie": {},
    }.get(kind, {"category_axis": "chart/plotArea/catAx", "value_axis": "chart/plotArea/valAx"})
    out = []
    for argument, axis in given.items():
        if axis is None:
            continue
        if argument not in places:
            raise ValueError(f"a {kind} chart has no {argument}")
        settings = {f.name: getattr(axis, f.name) for f in fields(axis)}
        unrecorded = [k for k, v in settings.items() if v is not None and k not in _AXIS_WRITTEN]
        if axis.kind == "date" or (axis.kind is not None and argument != "category_axis"):
            unrecorded.append(f"kind={axis.kind!r}")
        if unrecorded:
            raise UnsupportedError(
                "chart.feature", f"an axis's {', '.join(unrecorded)}: how Excel writes it is not "
                "recorded yet: nothing was changed",
            )  # fmt: skip
        out.append((places[argument], {k: settings[k] for k in _AXIS_WRITTEN
                                       if settings[k] is not None}))  # fmt: skip
    return out
