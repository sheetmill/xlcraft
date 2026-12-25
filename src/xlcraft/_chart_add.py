"""Charts made as Insert > Chart makes them, on xlio's chart templates (private module).

The data rule (captures ``chart_data_rule``, ``chart_label_blanks`` and its ``_more`` and
``_corners``, both platforms alike): how many of the range's first rows hold names and how many of
its first columns hold labels (:func:`_heads`), the direction of the series (:func:`_laid_out`),
and for a scatter chart one line more as its x values. Insert > Chart gives
each chart an automatic title and, with two series or more, a legend at the bottom; its size is
5 by 3 inches (360 by 216 points; xlio's capture ``chart_template``, both platforms). Bar, line and
pie charts take the column chart's series every time (capture ``chart_data_rule_more``, both
platforms), a pie its legend with one series too.
"""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field, fields
from typing import Any

import xlformat
import xlio

from xlcraft import _chart_caches, _chart_extras, _reading
from xlcraft._chart_extras import ErrorBars, Gradient, Trendline
from xlcraft._chart_view import ChartAxis
from xlcraft._errors import UnsupportedError
from xlcraft._pivot_spec import UNCHANGED, Unchanged
from xlcraft._refs import address, area, cell_position
from xlcraft._styles import Color
from xlcraft._viewer import Viewer

KINDS = {
    "column": ("barChart", "col"),
    "bar": ("barChart", "bar"),
    "line": ("lineChart", "col"),
    "pie": ("pieChart", "col"),
    "scatter": ("scatterChart", "col"),
    "area": ("areaChart", "col"),
    "doughnut": ("doughnutChart", "col"),
    "radar": ("radarChart", "col"),
    "stock": ("stockChart", "col"),
}
# The kinds whose settings are those a capture records alone: for the rest of each, no recording
# shows Excel's form
RECORDED_KINDS = ("area", "doughnut", "radar", "stock")
# their axes' settings recorded by xlio's captures chart_kind_changes and chart_kind_labels, by
# argument
RECORDED_AXES = {"value_axis": ("major_gridlines",)}
# and by capture chart_axis_more, both platforms: a radar chart's axes deleted, either or both,
# and an area or stock chart's date axis given a number format
RECORDED_AXES_BY_KIND = {
    "radar": {"category_axis": ("deleted",), "value_axis": ("deleted",)},
    "area": {"category_axis": ("number_format",)},
    "stock": {"category_axis": ("number_format",)},
}


def recorded_axes(kind: str, argument: str) -> tuple[str, ...]:
    """The settings of an area, doughnut, radar or stock chart's axis that a capture records."""
    return RECORDED_AXES.get(argument, ()) + RECORDED_AXES_BY_KIND.get(kind, {}).get(argument, ())


# the category axis Insert > Chart builds of the categories (xlio's chart_insert_axis)
INSERTED_AXES = dict.fromkeys(("column", "bar", "line", "area", "radar"), "chart/plotArea/catAx")
INSERTED_AXES["stock"] = "chart/plotArea/dateAx"
HOLE = 75  # a doughnut's hole as Excel for Windows' Insert > Chart makes it (xlio's chart_kinds)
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
    text: str | None = None  # a name given as a text
    color: Color | Gradient | None = None  # its own


def _kind_of(value: Any, code: str) -> str:
    """``blank``, ``text``, ``date`` or ``number``: what the rule reads of a cell.

    A formula's empty text is a text; a logical or an error counts with the numbers, as no label
    (capture ``chart_label_blanks``, ``logical_labels``, and ``_more``, ``label_error_last``).
    """
    if value is None:
        return "blank"
    if isinstance(value, str):
        return "text"
    if isinstance(value, float | int) and not isinstance(value, bool):
        return "date" if xlformat.NumberFormat.parse(code).is_date else "number"
    return "number"


def _heads(kinds: list[list[str]]) -> tuple[int, int, bool]:
    """How many first rows hold names, how many first columns labels; whether the corner is blank.

    The last row decides the labels, the last column the names: they reach to its last text or
    date. So a blank first or middle label is a label without a text, and a blank last one makes
    the column a series. With a blank corner, the blank cells beside it decide: the labels' columns
    are those blank along the first row, the names' rows those blank across them, each one where
    all are. A row and a column are left for the values.
    """
    rows, columns = len(kinds), len(kinds[0])

    def run(flags: list[bool]) -> int:
        return flags.index(False) if False in flags else len(flags)

    def last(line: list[str]) -> int:
        return max((k for k, kind in enumerate(line, 1) if kind in ("text", "date")), default=0)

    corner = kinds[0][0] == "blank"
    if corner:
        across = run([kind == "blank" for kind in kinds[0]])
        across = 1 if across == columns else across
        down = run([all(kind == "blank" for kind in row[:across]) for row in kinds])
        down = 1 if down == rows else down
    else:
        across, down = last(kinds[-1]), last([row[-1] for row in kinds])
    return min(down, rows - 1), min(across, columns - 1), corner


def _laid_out(
    kinds: list[list[str]], kind: str, series_in: str | None, held: str | None
) -> tuple[int, int, bool]:
    """:func:`_heads` for a chart of ``kind``, and whether its series run down the columns.

    They do where more rows than columns are left for the values. A blank corner's rows of names
    count there up to its width alone (capture ``chart_label_blanks_corners``: five rows and four
    columns, with two rows of names beside one column of labels, run down the columns). ``held``:
    the direction of the chart given the range, which it keeps as by Select Data.

    A scatter chart takes one line more as its x values, where the range's first cell along them
    is no text or date and the corner is not blank.
    """
    rows, columns = len(kinds), len(kinds[0])
    down, across, corner = _heads(kinds)
    way = series_in if series_in is not None else held
    left = rows - (min(down, across) if corner else down)
    by_columns = left > columns - across if way is None else way == "columns"
    if kind == "scatter" and not corner:
        if by_columns and across < columns - 1 and kinds[down][0] in ("number", "blank"):
            across += 1
        elif not by_columns and down < rows - 1 and kinds[0][across] in ("number", "blank"):
            down += 1
    return down, across, by_columns


def plan(
    data: bytes, sheet: str, ref: str, kind: str, series_in: str | None = None,
    held: str | None = None,
) -> list[Planned]:  # fmt: skip
    """The series Insert > Chart makes of ``ref`` on ``sheet`` (module doc); none of blank cells.

    ``series_in``: ``"rows"`` or ``"columns"`` over the rule's choice; ``held``, the direction of
    the series of the chart given the range.
    """
    cells = _chart_caches.Cells(data)
    grid = cells.area(sheet, ref)
    assert grid is not None
    kinds = [[_kind_of(c.value, c.format) for c in row] for row in grid]
    if all(kind == "blank" for row in kinds for kind in row):
        return []
    r1, c1, r2, c2 = area(ref.replace("$", ""))
    down, across, by_columns = _laid_out(kinds, kind, series_in, held)
    named_sheet = _chart_caches._sheet(sheet)

    def span(top: int, left: int, bottom: int, right: int) -> str:
        a, b = (f"${address(1, c)[:-1]}${r}" for r, c in ((top, left), (bottom, right)))
        return f"{named_sheet}!{a}" + ("" if a == b else f":{b}")

    first_row, first_column = r1 + down, c1 + across  # the values' first
    names = span(r1, first_column, first_row - 1, c2) if down else None
    labels = span(first_row, c1, r2, first_column - 1) if across else None
    heads = (
        [k for row in kinds[down:] for k in row[:across]] if by_columns
        else [k for row in kinds[:down] for k in row[across:]]
    )  # fmt: skip
    numbers = all(k != "text" for k in heads)
    if by_columns:
        return [
            Planned(
                span(r1, c, first_row - 1, c) if down else None, labels,
                span(first_row, c, r2, c), numbers,
            )
            for c in range(first_column, c2 + 1)
        ]  # fmt: skip
    return [
        Planned(
            span(r, c1, r, first_column - 1) if across else None, names,
            span(r, first_column, r, c2), numbers,
        )
        for r in range(first_row, r2 + 1)
    ]  # fmt: skip


def one_column(reference: str) -> bool | None:
    """Whether a reference to one area reads down a column; ``None`` for one cell or several."""
    areas = _chart_caches._areas(reference)
    if areas is None or len(areas) != 1:
        return None
    r1, c1, r2, c2 = area(areas[0][1].replace("$", ""))
    return None if (r1, c1) == (r2, c2) else r1 != r2


def typed(cache: Any) -> str:
    """The kind of reference that holds a category or x value cache."""
    if isinstance(cache, xlio.MultiLevelStrCache):
        return "multiLvlStrRef"
    return "strRef" if isinstance(cache, xlio.StrCache) else "numRef"


def box_of(layout: Any, row: int, column: int, width: float, height: float) -> xlio.edit.DrawingBox:
    """Where Insert > Chart puts a chart of ``width`` by ``height`` points at the cell.

    A two-cell anchor from the cell's top-left corner (xlio's capture ``chart_template``).
    """
    from xlcraft._layout import picture_box

    found = picture_box(layout, row, column, round(width * 12700), round(height * 12700))
    anchor = xlio.Anchor("twoCell", from_=found.anchor.from_, to=found.anchor.to)
    return xlio.edit.DrawingBox(anchor, found.left, found.top, found.width, found.height)


def caches(
    data: bytes, kind: str, planned: list[Planned], viewer: Viewer
) -> list[tuple[Any, Any, Any]]:  # fmt: skip
    """Each series' name, categories and values caches, as the cache writer computes them."""
    cells = _chart_caches.Cells(data, None, viewer)
    out = []
    for p in planned:
        name = None
        if p.name is not None:
            name = _chart_caches.name_inserted(p.name, cells)
        categories = None
        if p.categories is not None:
            several = not _chart_caches.one_line(p.categories)
            held = (
                "multiLvlStrRef" if several
                else "numRef" if kind == "scatter" or p.numbers or _numbers(cells, p.categories)
                else "strRef"
            )  # fmt: skip
            categories = _chart_caches.compute(
                xlio.ChartData("", held), p.categories, cells, visible_only=True,
                x_values=kind == "scatter", points_down=one_column(p.values),
            )  # fmt: skip
        values = _chart_caches.compute(
            xlio.ChartData("", "numRef"), p.values, cells, visible_only=True
        )
        out.append((name, categories, values))
    return out


# what xlio's set_axis writes of an axis (xlio's capture chart_features); the rest is refused
_AXIS_WRITTEN = ("deleted", "major_gridlines", "minor_gridlines", "kind", "min", "max",
                 "major_unit", "minor_unit", "reversed", "number_format")  # fmt: skip
_AXIS_SCALE = ("min", "max", "major_unit", "minor_unit", "number_format")  # a value axis's


def check_axis(argument: str, settings: Mapping[str, Any], *, date: bool = False) -> None:
    """Refuse a setting ``set_axis`` has no recorded form for, of those to be written.

    ``argument``: the axis by its argument's name; a value ``None``: Excel's automatic one again.
    ``date``: the axis is a date axis, which takes a number format of its own (capture
    ``chart_axis_more``, both platforms).

    Raises:
        ValueError: A kind for an axis that is no category axis, or an unknown one.
        UnsupportedError: ``chart.feature``.
    """
    category = argument == "category_axis"
    kind = settings.get("kind")
    if kind is not None and not category:
        raise ValueError(f"the {argument} is no category axis: kind={kind!r}")
    if kind not in (None, "auto", "text", "date"):
        raise ValueError(f"an axis's kind is auto, text or date: {kind!r}")
    unrecorded = []
    for name, value in settings.items():
        if name == "title":  # a text added (``val_title``); not read from a cell
            fine = isinstance(value, str) and value != "auto" and named_cell(value) is None
        elif name == "reversed":  # a scatter chart's axes are not recorded
            fine = argument == "category_axis" or (
                bool(value) and argument in ("value_axis", "secondary_axis")
            )
        elif name == "deleted":
            fine = bool(value)
        elif name == "log_base":  # a base, or ``auto`` for none (``val_log``)
            fine = argument == "value_axis"
        else:
            fine = name in _AXIS_WRITTEN and value is not None
            dated = date and name == "number_format"
            fine = fine and not (category and name in _AXIS_SCALE and not dated)
        if not fine:
            unrecorded.append(f"{name}={value!r}")
    if unrecorded:
        raise UnsupportedError(
            "chart.feature", f"the {argument}'s {', '.join(unrecorded)}: how Excel writes it is "
            "not recorded yet: nothing was changed",
        )  # fmt: skip


def set_axis(edited: xlio.edit.Chart, where: str, settings: Mapping[str, Any]) -> None:
    """Give the axis at ``where`` the settings :func:`check_axis` passed, its title apart."""
    others = {k: v for k, v in settings.items() if k != "title"}
    if others:
        edited.set_axis(where, **others)
    if "title" in settings:
        edited.set_title(where, text=settings["title"])


def axes_of(
    kind: str, *, secondary: bool = False, **given: ChartAxis | None
) -> list[tuple[str, dict[str, Any]]]:
    """Each axis given, at its place in the kind's template, with the settings xlio writes.

    ``secondary``: the chart has a series on a secondary axis, the second value axis.

    Raises:
        ValueError: An axis the kind has not.
        UnsupportedError: ``chart.feature``: a setting whose form no capture records yet.
    """
    places = {
        "scatter": {"x_axis": "chart/plotArea/valAx", "y_axis": "chart/plotArea/valAx[1]"},
        "pie": {},
        "doughnut": {},
    }.get(kind, {"category_axis": "chart/plotArea/catAx", "value_axis": "chart/plotArea/valAx"})
    if secondary:
        places = {**places, "secondary_axis": "chart/plotArea/valAx[1]"}
    out = []
    for argument, axis in given.items():
        if axis is None:
            continue
        if argument not in places:
            raise ValueError(f"a {kind} chart has no {argument}")
        settings = {f.name: getattr(axis, f.name) for f in fields(axis)}
        # what a new chart has already: nothing to write
        settings = {
            k: v for k, v in settings.items()
            if v is not None and v is not UNCHANGED and not (k in ("reversed", "deleted") and not v)
        }  # fmt: skip
        if argument == "category_axis" and "number_format" in settings:
            # Insert > Chart builds its axis of the categories as the chart is written, over a
            # format given here: Excel's order is the insert, then the format
            raise UnsupportedError(
                "chart.feature", "a category axis's number format on a chart being added: give it "
                "with Sheet.change_chart once the chart is added (a date axis's): nothing was "
                "changed",
            )  # fmt: skip
        if kind in RECORDED_KINDS:
            unrecorded = [f"{k}={v!r}" for k, v in settings.items()
                          if k not in recorded_axes(kind, argument)]  # fmt: skip
            if unrecorded:
                raise UnsupportedError(
                    "chart.feature", f"a {kind} chart's {argument}'s {', '.join(unrecorded)}: how "
                    "Excel writes it is not recorded yet: nothing was changed",
                )  # fmt: skip
        check_axis(argument, settings)
        if argument == "secondary_axis" and {"major_gridlines", "minor_gridlines"} & {
            k for k, v in settings.items() if v
        }:
            raise UnsupportedError(
                "chart.feature", "gridlines of a secondary axis: how Excel writes them is not "
                "recorded yet: nothing was changed",
            )  # fmt: skip
        out.append((places[argument], settings))
    return out


def check_vary_colors(vary: bool | None, kind: str, count: int, sheet: str) -> None:
    """Refuse a chart's colors varied by point but where Excel's form is recorded.

    One series of a column or bar chart (xlio's capture ``chart_features``, ``vary_colors``).
    """
    if vary is not None and not (vary and kind in ("column", "bar") and count == 1):
        raise UnsupportedError(
            "chart.feature", f"vary_colors={vary!r} on a {kind} chart of {count} series: how Excel "
            "writes it is not recorded yet: nothing was changed", sheet=sheet,
        )  # fmt: skip


@dataclass(frozen=True, slots=True, kw_only=True)
class DataLabels:
    """A chart's data labels, for a new chart or one the sheet holds.

    Attributes:
        value: Each point's value shown (``True``), or no labels (``False``).
        category: The category's name shown.
        series_name: The series' name shown.
        percent: A pie's percentages shown.
        position: Where the labels go: ``"center"``, ``"inside_end"``, ``"inside_base"``,
            ``"outside_end"``, ``"best_fit"``, ``"left"``, ``"right"``, ``"above"`` or
            ``"below"``. Those written: the first four for a column or bar chart, ``"center"``
            and ``"right"`` for a line or scatter chart, ``"center"`` and ``"outside_end"`` for a
            pie chart; another is refused (``chart.feature``).
        number_format: Their own number format.

    A field ``None`` is Excel's default when adding, and a reset to it in
    :meth:`xlcraft.Sheet.change_chart`, where a field left out (:data:`xlcraft.UNCHANGED`) stays
    as the chart has it.
    """

    value: bool | Unchanged | None = UNCHANGED
    category: bool | Unchanged | None = UNCHANGED
    series_name: bool | Unchanged | None = UNCHANGED
    percent: bool | Unchanged | None = UNCHANGED
    position: str | Unchanged | None = UNCHANGED
    number_format: str | Unchanged | None = UNCHANGED


POSITIONS = {"center": "ctr", "inside_end": "inEnd", "inside_base": "inBase",
              "outside_end": "outEnd", "best_fit": "bestFit", "left": "l", "right": "r",
              "above": "t", "below": "b"}  # fmt: skip
POSITIONS_BY_KIND = {  # those Excel was recorded writing (xlio's capture chart_features)
    "column": ("center", "inside_end", "inside_base", "outside_end"),
    "bar": ("center", "inside_end", "inside_base", "outside_end"),
    "line": ("center", "right"), "scatter": ("center", "right"), "pie": ("center", "outside_end"),
    # Excel's own place alone, its Show item (xlio's chart_kind_labels); a doughnut's not recorded
    "area": (None,), "radar": (None,), "stock": (None,), "doughnut": (),
}  # fmt: skip


def check_position(labels: DataLabels) -> None:
    """``ValueError`` for a position that is none of Excel's nine."""
    at = labels.position
    if not (at is None or isinstance(at, Unchanged) or at in POSITIONS):
        raise ValueError(f"a position is one of {', '.join(POSITIONS)}: {at!r}")


def labels_of(kind: str, labels: DataLabels | None) -> dict[str, Any] | None:
    """``set_data_labels``' arguments for a new chart's ``labels`` (xlio's ``chart_features``).

    Raises:
        ValueError: A position that is none of Excel's nine, or one for labels not shown.
        UnsupportedError: ``chart.feature``: a setting whose form no capture records yet.
    """
    if labels is None:
        return None
    check_position(labels)
    given = {f.name: getattr(labels, f.name) for f in fields(labels)}
    labels = DataLabels(**{k: None if isinstance(v, Unchanged) else v for k, v in given.items()})
    unrecorded = [k for k in ("category", "series_name", "percent", "number_format")
                  if getattr(labels, k) is not None]  # fmt: skip
    if labels.value and labels.position not in POSITIONS_BY_KIND[kind]:
        unrecorded.append(f"position={labels.position!r} on a {kind} chart")
    if unrecorded:
        raise UnsupportedError(
            "chart.feature", f"data labels' {', '.join(unrecorded)}: how Excel writes them is "
            "not recorded yet: nothing was changed",
        )  # fmt: skip
    if not labels.value:
        if labels.position is not None:
            raise ValueError("a position for labels not shown")
        return None if labels.value is None else {"show_val": False}
    if labels.position is None and kind in RECORDED_KINDS:
        return {"show_val": True}  # at Excel's own place
    return {"show_val": True, "position": POSITIONS[str(labels.position)]}


@dataclass(frozen=True, slots=True, kw_only=True)
class ChartSeries:
    """A chart's series, given by its references, for a new chart or to add to one.

    Attributes:
        values: The values' range (a scatter chart's y values), with its sheet or on the chart's.
        categories: The categories' range (column, bar, line, pie).
        x_values: A scatter chart's x values' range.
        name: Its name: a reference to a cell, written with ``=`` and its sheet
            (``"=Data!B1"``), or a text. ``=`` only where a value could be either: the ranges
            above go without.
        kind: ``"line"`` for a line series in a column chart (a combination, as Insert > Combo
            makes it on Windows); ``None``: the chart's kind.
        secondary: With ``kind="line"``, plotted on a secondary value axis.
        color: Its color: the fill of a column or bar series, ``"RRGGBB"``, a theme color without a
            tint or a :class:`Gradient`; the line of a line or scatter series and its markers'
            fill and border, whichever it shows, a color alone. ``None``: Excel's automatic one,
            by its place. ``"other"``, which :class:`ChartSeriesView` may read, is refused
            (``chart.feature``).
        trendlines: Its trendlines (:class:`Trendline`): a column, bar, line or scatter series',
            not a stacked chart's.
        error_bars: Error bars (:class:`ErrorBars`) as Excel's Error Bars menu gives them: along
            the value axis, and on a scatter chart along the x axis too. Not with either of the
            next two.
        y_error_bars: Error bars along the value axis, on every kind that has them (a bar chart
            draws them horizontally, as its value axis runs).
        x_error_bars: Error bars along a scatter chart's x axis.
    """

    values: str = field(kw_only=False)
    categories: str | None = None
    x_values: str | None = None
    name: str | None = None
    kind: str | None = None
    secondary: bool = False
    color: Color | Gradient | None = None
    trendlines: Sequence[Trendline] = ()
    error_bars: ErrorBars | None = None
    y_error_bars: ErrorBars | None = None
    x_error_bars: ErrorBars | None = None


_REF = re.compile(
    r"(?:(?:'(?:[^']|'')+'|[^'!(),\s]+)!)?\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?"
)


# what names a sheet's cells, or cells that are gone, in some form: several areas, ``#REF!``
_NAMES = re.compile(r"\(?(?:'(?:[^']|'')+'|[^'!(),\s]+)!\S.*|#REF!", re.S)


def named_cell(text: str) -> str | None:
    """The reference a title or a name is (``"=Data!B1"``), without its ``=``; ``None``: a text.

    Raises:
        ValueError: ``=`` and a reference without its sheet, or one no title or name is written
            with (``"=Data!#REF!"``).
    """
    if not text.startswith("="):
        return None
    ref = text[1:]
    if _REF.fullmatch(ref):
        if "!" not in ref:
            raise ValueError(f"name the sheet of the cell: '=Data!{ref}', not {text!r}")
        return ref
    if _NAMES.fullmatch(ref):
        raise ValueError(f"a reference to a cell is written '=Data!B1', not {text!r}")
    return None


def title_cell(title: str, sheet: str, data: bytes) -> str | None:
    """The absolute reference of a title that is one; ``None`` for a text.

    Raises:
        ValueError: As :func:`named_cell`, or a reference to several cells.
        KeyError: A reference that names no sheet of the workbook ``data``.
    """
    ref = named_cell(title)
    if ref is not None and ":" in ref:
        raise ValueError(f"a title reads one cell: {title!r}")
    # absolute, as Excel stores a title's reference (capture chart_change, title_reference)
    return None if ref is None else absolute(ref, sheet, data)


def check_spelled(text: str | None) -> None:
    """Refuse a range spelled as a formula, which would name a sheet ``=Data``.

    Raises:
        ValueError: A text that is ``=`` and a reference.
    """
    if text is not None and text.startswith("=") and _REF.fullmatch(text[1:]):
        raise ValueError(f"a range is given without =: {text[1:]!r}, not {text!r}")


def absolute(ref: str, sheet: str, data: bytes) -> str:
    """A range as a chart's reference: its sheet named as Excel names it, every part absolute.

    Raises:
        ValueError: No range.
        KeyError: It names no sheet of the workbook ``data``.
        UnsupportedError: ``chart.feature``: a range of several rows and columns.
    """
    check_spelled(ref)
    if not _REF.fullmatch(ref):
        raise ValueError(f"not a range: {ref!r}")
    at, _, cells = ref.rpartition("!")
    if at:
        sheet = at[1:-1].replace("''", "'") if at[0] == "'" else at
        with _reading.shared(data) as book:
            names = {s.name.casefold(): s.name for s in book.sheets}
        if sheet.casefold() not in names:
            raise KeyError(f"no sheet named {sheet!r}")
        sheet = names[sheet.casefold()]
    named = _chart_caches._sheet(sheet)

    def place(cell: str) -> str:
        r, c = cell_position(cell.replace("$", "").upper())
        return f"${address(1, c)[:-1]}${r}"

    r1, c1, r2, c2 = area(cells.replace("$", "").upper())
    if r1 != r2 and c1 != c2:
        raise UnsupportedError(
            "chart.feature", f"a series reading several rows and columns ({ref!r}): xlcraft does "
            "not write this yet: nothing was changed", sheet=sheet,
        )  # fmt: skip
    return f"{named}!" + ":".join(place(c) for c in cells.split(":"))


def given(kind: str, series: Sequence[ChartSeries], sheet: str, data: bytes) -> list[Planned]:
    """The series given, as the data rule's are (references absolute, with their sheets).

    Raises:
        ValueError: No series; a reference that is not a range; categories on a scatter
            chart or x values on another; a kind or secondary axis for a series of a chart
            other than a column chart, or other than a line.
        KeyError: A reference that names no sheet.
    """
    if not series:
        raise ValueError("no series")
    out = []
    for s in series:
        if kind == "scatter" and s.categories is not None:
            raise ValueError("a scatter chart's series take x_values, not categories")
        if kind != "scatter" and s.x_values is not None:
            raise ValueError(f"a {kind} chart's series take categories, not x_values")
        if (s.kind is not None or s.secondary) and (kind != "column" or s.kind != "line"):
            raise ValueError("a series of another kind: a line in a column chart alone")
        if s.color is not None:
            _chart_extras.check_colored(s.kind or kind, s.color, sheet)
        categories = s.x_values if kind == "scatter" else s.categories
        cell = None if s.name is None else named_cell(s.name)
        name = None if cell is None else absolute(cell, sheet, data)
        out.append(Planned(
            name, None if categories is None else absolute(categories, sheet, data),
            absolute(s.values, sheet, data), text=None if name else s.name, color=s.color,
        ))  # fmt: skip
    return out


def _numbers(cells: _chart_caches.Cells, reference: str) -> bool:
    """Whether a reference's cells are dates or numbers alone, some of them filled."""
    at, _, ref = reference.rpartition("!")
    grid = cells.area(at.strip("'").replace("''", "'"), ref)
    if grid is None:
        return False
    found = [_kind_of(c.value, c.format) for row in grid for c in row]
    return any(f != "blank" for f in found) and all(f in ("date", "number", "blank") for f in found)
