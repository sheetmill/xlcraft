"""Read-only views of a workbook's charts (private module).

Each chart a sheet's drawing shows (a chart sheet's too) is read through xlio's chart model: its
kind, series, references and caches, title, legend and axes. A chart is *modelled* where xlcraft
reads and writes every element it holds: a chart of the five kinds (column, bar, line, pie,
scatter) and the base features (formatting kept as stored; titles, legend, axes, gridlines, units,
number formats, data labels, markers, smoothing, gap and overlap, varied colors, per-point
formatting). Every other chart is still kept and has its references and caches written as Excel
writes them; ``reasons`` says what keeps it out.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from collections.abc import Iterable, Iterator
from dataclasses import dataclass, replace
from typing import Any, Literal

import xlio

from xlcraft import _chart_extras, _reading
from xlcraft._chart_extras import ErrorBars, Gradient, Trendline
from xlcraft._layout import Layout, drawn_box, picture_box
from xlcraft._pivot_spec import UNCHANGED, Unchanged
from xlcraft._refs import PlatformName, address
from xlcraft._styles import Color

__all__ = ["ChartAxis", "ChartSeriesView", "ChartView", "reasons_of", "views"]

AxisKind = Literal["auto", "text", "date"]
_C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_LEGEND = {"r": "right", "l": "left", "t": "top", "b": "bottom", "tr": "top_right"}
_GROUPING = {"percentStacked": "percent_stacked"}
_FIVE = frozenset({"column", "bar", "line", "pie", "scatter"})
_ROOM = 1 << 24  # the points left out of caches that a workbook's views may hold, in all
# Elements outside the base features, by the name ``reasons`` gives them (``feature:<name>``)
_FEATURES = {
    "dTable": "data_table",
    "hiLowLines": "high_low_lines",
    "upDownBars": "up_down_bars",
    "dropLines": "drop_lines",
    "serLines": "series_lines",
    "view3D": "view_3d",
    "floor": "view_3d",
    "sideWall": "view_3d",
    "backWall": "view_3d",
    "dispUnits": "display_units",
}
# Elements the model does not read that are within the base: formatting and settings kept as
# stored, and the base features the view reads from them
_KNOWN = frozenset({
    # formatting, kept as stored
    "spPr", "txPr", "layout", "extLst", "AlternateContent", "roundedCorners", "date1904",
    "lang", "clrMapOvr", "printSettings", "protection", "externalData", "overlay", "userShapes",
    "trendlineLbl", "legendEntry", "showDLblsOverMax", "invertIfNegative", "explosion", "bandFmts",
    "pivotFmts",
    # axes
    "majorGridlines", "minorGridlines", "majorUnit", "minorUnit", "title", "majorTickMark",
    "minorTickMark", "tickLblPos", "crosses", "crossesAt", "crossBetween", "auto", "lblAlgn",
    "lblOffset", "noMultiLvlLbl", "tickLblSkip", "tickMarkSkip", "baseTimeUnit",
    "majorTimeUnit", "minorTimeUnit",
    # groups and series
    "dLbls", "dLbl", "dPt", "marker", "smooth", "scatterStyle", "firstSliceAng", "holeSize",
    # of kinds outside the five, which ``kind`` reports
    "shape", "gapDepth", "wireframe", "bubble3D", "bubbleScale", "showNegBubbles", "radarStyle",
    "ofPieType", "splitType", "splitPos", "custSplit", "secondPieSize",
})  # fmt: skip


@dataclass(frozen=True, slots=True)
class ChartAxis:
    """An axis of a chart, as :class:`xlcraft.ChartView` reads it.

    A view gives every field, each of ``major_gridlines``, ``minor_gridlines``, ``deleted`` and
    ``reversed`` as ``True`` or ``False``. Given as an argument, a field left out
    (:data:`xlcraft.UNCHANGED`) stays as the chart has it, and ``None`` is Excel's default: what a
    new chart has when adding one, and a reset to it in :meth:`xlcraft.Sheet.change_chart`.

    Attributes:
        title: Its title: a text, a reference to a cell (``"Data!$B$1"``), ``"auto"`` for a
            title without text of its own, or ``None`` for none.
        min: The fixed minimum, or ``None`` for Excel's automatic one.
        max: The fixed maximum, likewise.
        major_unit: The fixed major unit, likewise.
        minor_unit: The fixed minor unit, likewise.
        number_format: Its own number format, or ``None`` where it shows its cells' format.
        kind: A category axis's kind: ``"auto"`` (Excel's choice from the data), ``"text"`` or
            ``"date"``; ``None`` for a value axis.
        major_gridlines: Major gridlines shown.
        minor_gridlines: Minor gridlines shown.
        deleted: The axis is deleted (not drawn). Where the file does not say, as Excel takes
            it: shown in XlsxWriter's files and Excel 2007's, and hidden in openpyxl's of
            today where the script did not set the axis's ``delete``.
        reversed: Its values in reverse order.
        log_base: The base of a logarithmic scale, or ``None``.
    """

    title: str | Unchanged | None = UNCHANGED
    min: float | Unchanged | None = UNCHANGED
    max: float | Unchanged | None = UNCHANGED
    major_unit: float | Unchanged | None = UNCHANGED
    minor_unit: float | Unchanged | None = UNCHANGED
    number_format: str | Unchanged | None = UNCHANGED
    kind: AxisKind | Unchanged | None = UNCHANGED
    major_gridlines: bool | Unchanged | None = UNCHANGED
    minor_gridlines: bool | Unchanged | None = UNCHANGED
    deleted: bool | Unchanged | None = UNCHANGED
    reversed: bool | Unchanged | None = UNCHANGED
    log_base: float | Unchanged | None = UNCHANGED


@dataclass(frozen=True, slots=True)
class ChartSeriesView:
    """A series of a chart, as :class:`xlcraft.ChartView` reads it.

    Attributes:
        position: Its place in plot order, from 1 (``c:order``), across the chart's groups.
        kind: Its group's kind, in the words of :class:`ChartView`'s ``kind``.
        secondary: It is plotted on the secondary axes.
        name: Its name: a reference (``"Data!$B$1"``) or a text; ``None`` for none.
        values: The reference of its values (a scatter's y values), as stored; ``None`` for
            values given in the file (literals) or none.
        categories: The reference of its categories, likewise.
        x_values: A scatter's x values, likewise.
        cached_name: Its name as the file caches it, or its text.
        cached_values: Its values as the file caches them, by point: a number, a text (``#N/A``),
            or ``None`` for a point the cache leaves out (a blank or hidden cell).
        cached_categories: Its categories likewise (a scatter's x values); of labels on several
            levels, the innermost.
        trendlines: Its trendlines (:class:`Trendline`).
        y_error_bars: Its error bars along the value axis (:class:`ErrorBars`), or ``None``; a bar
            chart draws them horizontally, as its value axis runs.
        x_error_bars: A scatter series' error bars along the x axis, likewise.
        color: Its own fill: ``"RRGGBB"``, a :class:`ThemeColor` or a :class:`Gradient`; ``None``
            for Excel's automatic color, and nothing else. ``"other"`` is a fill these do not
            describe (a tint, a pattern, a picture, no fill), or a line or scatter series' own
            line or marker color. It is only read: as an argument it is refused
            (``chart.feature``), and leaving ``color`` out keeps the fill as stored.
    """

    position: int
    kind: str
    secondary: bool
    name: str | None
    values: str | None
    categories: str | None
    x_values: str | None
    cached_name: str | None
    cached_values: tuple[float | str | None, ...]
    cached_categories: tuple[str | float | None, ...]
    trendlines: tuple[Trendline, ...] = ()
    y_error_bars: ErrorBars | None = None
    x_error_bars: ErrorBars | None = None
    color: Color | Gradient | None = None


@dataclass(frozen=True, slots=True)
class ChartView:
    """A chart, as :attr:`xlcraft.Workbook.charts` reads it.

    Attributes:
        sheet: The sheet that shows it: a worksheet, or a chart sheet.
        name: The drawing object's name (``"Chart 3"``); ``None`` for a chart sheet's chart.
        anchor: The cells its corners lie in (``"E2:L17"``); ``None`` on a chart sheet.
        position: Its place in z-order among the sheet's charts, from 1 (the back first).
        kind: Its first group's kind: ``"column"``, ``"bar"``, ``"line"``, ``"pie"`` or
            ``"scatter"``; another kind by Excel's element name without ``Chart`` (``"area"``,
            ``"doughnut"``, ``"bar3D"``); ``None`` for a chart of Excel 2016's newer kinds
            (a waterfall, a histogram, a map...).
        grouping: Its first group's grouping: ``"standard"``, ``"clustered"``, ``"stacked"`` or
            ``"percent_stacked"``; ``None`` for a kind without one (pie, scatter).
        title: Its title: a text, a reference to a cell (``"Data!$B$1"``), ``"auto"`` for a
            title without text of its own (Excel's automatic one), or ``None`` for none.
        legend: Where its legend is: ``"right"``, ``"left"``, ``"top"``, ``"bottom"`` or
            ``"top_right"``; ``None`` for none.
        series: Its series, in plot order.
        pivot_table: For a pivot chart, its pivot table (``"Sheet!PivotTable1"``); else ``None``.
        category_axis: Its category axis, or ``None`` (a pie, a scatter).
        value_axis: Its value axis, or ``None``.
        secondary_axis: The secondary value axis some of its series are plotted on, or ``None``.
        x_axis: A scatter's x axis, or ``None``.
        y_axis: A scatter's y axis, or ``None``.
        modelled: xlcraft reads and changes every element it holds (module doc).
        reasons: Why it is not modelled, each once: ``"kind"`` (a kind outside the five),
            ``"chartex"`` (one of Excel 2016's newer kinds), ``"pivot_chart"``,
            ``"combination"`` (a pie beside other groups, or two groups of one kind on the
            same axes), ``"feature:<name>"`` (an element outside the base features:
            ``"feature:effects"``, ``"feature:data_table"``, ``"feature:view_3d"``, ...), or
            ``"unparsed"`` (an element xlcraft does not read).
    """

    sheet: str
    name: str | None
    anchor: str | None
    position: int
    kind: str | None
    grouping: str | None
    title: str | None
    legend: str | None
    series: tuple[ChartSeriesView, ...]
    pivot_table: str | None
    category_axis: ChartAxis | None
    value_axis: ChartAxis | None
    secondary_axis: ChartAxis | None
    x_axis: ChartAxis | None
    y_axis: ChartAxis | None
    modelled: bool
    reasons: tuple[str, ...]


def kind_of(group: xlio.ChartGroup) -> str:
    """A chart group's kind: one of the five, else Excel's element name without ``Chart``."""
    if group.type == "barChart":
        return "bar" if group.bar_dir == "bar" else "column"
    return group.type.removesuffix("Chart")


def _unparsed(chart: xlio.Chart, where: str) -> Iterator[ET.Element]:
    """The elements the model does not read directly under the element at ``where``."""
    prefix = f"chartSpace/{where}/"
    for u in chart.unparsed:
        if u.path.startswith(prefix) and "/" not in u.path[len(prefix) :]:
            yield u.element


def labels_of(chart: xlio.Chart, where: str) -> dict[str, Any] | None:
    """The data labels of the series at ``where``, by :class:`DataLabels`' fields.

    ``None`` for a series without labels. ``own``: a point has labels of its own.
    """
    held = next((e for e in _unparsed(chart, where) if _local(e.tag) == "dLbls"), None)

    def at(name: str) -> str | None:
        e = None if held is None else held.find(f"{_C}{name}")
        return None if e is None else e.get("val", "1")

    if held is None or at("delete") in ("1", "true"):
        return None
    number = held.find(f"{_C}numFmt")
    linked = number is None or number.get("sourceLinked") in ("1", "true")
    shown = {
        "value": "showVal", "category": "showCatName", "series_name": "showSerName",
        "percent": "showPercent",
    }  # fmt: skip
    return {
        **{field: at(name) in ("1", "true") for field, name in shown.items()},
        "position": at("dLblPos"),
        "number_format": None if linked or number is None else number.get("formatCode"),
        "own": held.find(f"{_C}dLbl") is not None,
    }


def formatted(chart: xlio.Chart, where: str) -> bool:
    """Whether the series at ``where`` has formatting of its own."""
    held = {_local(e.tag) for e in _unparsed(chart, where)}
    return not held.isdisjoint({"spPr", "marker", "dPt", "dLbls", "pictureOptions"})


def _local(tag: str) -> str:
    return tag.rpartition("}")[2]


def _rich(element: ET.Element) -> str:
    """The text of a rich-text body (``c:rich``): its paragraphs by line breaks."""
    return "\n".join(
        "".join(t.text or "" for t in p.iter(f"{_A}t")) for p in element.iter(f"{_A}p")
    )


def _title_of(element: ET.Element | None) -> str | None:
    """A ``c:title`` element as a title: a text, a reference, ``"auto"``; ``None`` for none."""
    if element is None:
        return None
    tx = element.find(f"{_C}tx")
    if tx is None:
        return "auto"
    ref = tx.find(f"{_C}strRef/{_C}f")
    if ref is not None:
        return ref.text or ""
    rich = tx.find(f"{_C}rich")
    return _rich(rich) if rich is not None else "auto"


def _chart_title(chart: xlio.Chart, part: bytes | None) -> str | None:
    title = chart.title
    if title is None:
        return None
    if title.tx is not None and title.tx.reference is not None:
        return title.tx.reference
    if not title.rich or part is None:
        return "auto"
    root = ET.fromstring(part)
    found = root.find(f"{_C}chart/{_C}title")
    return _title_of(found)


_MAIN = re.compile(r"main\+xml$")  # the content type of every kind of workbook part
_LAST_EDITED = re.compile(rb'<(?:\w+:)?fileVersion\b[^>]*\blastEdited="4"')
_EXCEL = re.compile(rb"<(?:\w+:)?Application>Microsoft Excel</")
_VERSION = re.compile(rb"<(?:\w+:)?AppVersion>(\d{1,4})\.")
_APP = "docProps/app.xml"


def _by_excel_2007(book: xlio.Workbook) -> bool:
    """Whether Excel takes the workbook for one Excel 2007 saved (capture ``chart_defaults``).

    By the workbook part's ``lastEdited`` 4, or by ``docProps/app.xml``, which names Microsoft
    Excel and a version up to 12. XlsxWriter's files say both. openpyxl's name Excel and
    openpyxl's own version up to a release, and openpyxl itself later: these Excel does not take
    so.
    """
    for name in book.parts:
        if _MAIN.search(book.parts.content_type(name) or ""):
            with book.parts.open(name) as part:
                if _LAST_EDITED.search(part.read(4096)):
                    return True
            break
    if _APP not in book.parts:
        return False
    app = book.parts.read(_APP)
    version = _VERSION.search(app)
    return _EXCEL.search(app) is not None and version is not None and int(version[1]) <= 12


def settled(chart: xlio.Chart, book: xlio.Workbook, known: list[bool] | None = None) -> xlio.Chart:
    """The chart with the flags its part leaves out as Excel takes them.

    An axis without ``delete`` and a group without ``varyColors`` (the file's are ``None``):
    off in a workbook Excel 2007 saved, on in any other, as the schema's default has it (capture
    ``chart_defaults``, both platforms). ``known`` keeps the answer for the book's other charts.
    """
    if all(a.delete is not None for a in chart.axes) and all(
        g.vary_colors is not None for g in chart.groups
    ):
        return chart
    known = [] if known is None else known
    if not known:
        known.append(not _by_excel_2007(book))
    (on,) = known
    return replace(
        chart,
        axes=tuple(a if a.delete is not None else replace(a, delete=on) for a in chart.axes),
        groups=tuple(
            g if g.vary_colors is not None else replace(g, vary_colors=on) for g in chart.groups
        ),
    )


def axis_of(chart: xlio.Chart, axis: xlio.ChartAxis) -> ChartAxis:
    """An axis as a view gives it, every field read."""
    held = {_local(e.tag): e for e in _unparsed(chart, axis.where)}

    def unit(name: str) -> float | None:
        e = held.get(name)
        try:
            return float(e.get("val", "")) if e is not None else None
        except ValueError:
            return None

    kind: AxisKind | None = None
    if axis.type == "dateAx":
        kind = "date"
    elif axis.type == "catAx":
        auto = held.get("auto")
        kind = "text" if auto is not None and auto.get("val", "1") in ("0", "false") else "auto"
    return ChartAxis(
        title=_title_of(held.get("title")),
        min=axis.min,
        max=axis.max,
        major_unit=unit("majorUnit"),
        minor_unit=unit("minorUnit"),
        number_format=axis.num_fmt if axis.num_fmt is not None and axis.source_linked is False
        else None,
        kind=kind,
        major_gridlines="majorGridlines" in held,
        minor_gridlines="minorGridlines" in held,
        deleted=bool(axis.delete),
        reversed=axis.orientation == "maxMin",
        log_base=axis.log_base,
    )  # fmt: skip


def _axes(chart: xlio.Chart) -> tuple[ChartAxis | None, ...]:
    """The category, value, x and y axes of the chart's first group."""
    if not chart.groups:
        return (None,) * 4
    by_id = {a.ax_id: a for a in chart.axes if a.ax_id is not None}
    held = [by_id[i] for i in chart.groups[0].ax_ids if i in by_id]
    if chart.groups[0].type in ("scatterChart", "bubbleChart"):
        values = [a for a in held if a.type == "valAx"]
        across = [a for a in values if a.ax_pos in ("b", "t")]
        x = across[0] if across else values[0] if values else None
        y = next((a for a in values if a is not x), None)
        return None, None, *(None if a is None else axis_of(chart, a) for a in (x, y))
    category = next((a for a in held if a.type in ("catAx", "dateAx")), None)
    value = next((a for a in held if a.type == "valAx"), None)
    return *(None if a is None else axis_of(chart, a) for a in (category, value)), None, None


def secondary_of(chart: xlio.Chart) -> xlio.ChartAxis | None:
    """The value axis of the chart's groups that are not on its first group's axes."""
    if not chart.groups or chart.groups[0].type in ("scatterChart", "bubbleChart"):
        return None
    others = {i for g in chart.groups[1:] for i in g.ax_ids} - set(chart.groups[0].ax_ids)
    found = [a for a in chart.axes if a.ax_id in others and a.type == "valAx"]
    return found[0] if len(found) == 1 else None


class _Room:
    """How many points a workbook's views may hold that its caches leave out.

    A cache's ``ptCount`` is the file's word, which a crafted file may make huge: the points it
    leaves out are given as ``None`` up to ``_ROOM`` in all; past it, a cache is read as long as
    its last point.
    """

    def __init__(self, limit: int) -> None:
        self.left = limit

    def take(self, wanted: int) -> bool:
        if wanted > self.left:
            return False
        self.left -= wanted
        return True


def _cached(
    cache: xlio.NumCache | xlio.StrCache | xlio.MultiLevelStrCache | None, room: _Room
) -> tuple[float | str | None, ...]:
    if cache is None:
        return ()
    points = tuple(_points(cache))
    held = max((p.idx + 1 for p in points), default=0)
    count = held if cache.count is None else cache.count
    if count > held and not room.take(count - held):
        count = held
    out: list[float | str | None] = [None] * max(count, 0)
    for p in points:
        if 0 <= p.idx < len(out):
            number = isinstance(cache, xlio.NumCache) and p.value is not None
            out[p.idx] = p.value if number else p.text
    return tuple(out)


def _reference(data: xlio.ChartData | None) -> str | None:
    return None if data is None else data.reference


_LINED = ("lineChart", "scatterChart", "radarChart", "stockChart")  # series drawn as lines
_FILLS = {"solidFill", "gradFill", "pattFill", "blipFill", "noFill"}


def _colored_lines(chart: xlio.Chart) -> set[str]:
    """The series drawn as lines whose line or markers have a color of their own, by place."""
    if not any(g.type in _LINED for g in chart.groups):
        return set()
    out = set()
    for u in chart.unparsed:
        series, _, name = u.path.removeprefix("chartSpace/").rpartition("/")
        if name in ("spPr", "marker") and any(_local(e.tag) in _FILLS for e in u.element.iter()):
            out.add(series)
    return out


def _series(chart: xlio.Chart, room: _Room) -> tuple[ChartSeriesView, ...]:
    first = chart.groups[0].ax_ids if chart.groups else ()
    colored = _colored_lines(chart)
    held = [
        (s.order if s.order is not None else n, n, g, s)
        for n, (g, s) in enumerate((g, s) for g in chart.groups for s in g.series)
    ]  # fmt: skip
    out = []
    for position, (_, _, group, s) in enumerate(sorted(held, key=lambda h: h[:2]), start=1):
        scatter = group.type in ("scatterChart", "bubbleChart")
        name = s.tx
        cached_name = None
        if name is not None:
            if name.type == "v":
                cached_name = name.text
            elif name.cache is not None:
                texts = [p.text for p in _points(name.cache)]
                cached_name = " ".join(texts) if texts else None
        values = s.y_val if scatter else s.val
        categories = s.x_val if scatter else s.cat
        out.append(ChartSeriesView(
            position=position,
            kind=kind_of(group),
            secondary=bool(group.ax_ids) and bool(first) and group.ax_ids != first,
            name=None if name is None else name.reference if name.reference is not None
            else name.text,
            values=_reference(values),
            categories=None if scatter else _reference(s.cat),
            x_values=_reference(s.x_val) if scatter else None,
            cached_name=cached_name,
            cached_values=_cached(values.cache, room) if values is not None else (),
            cached_categories=(
                _cached(categories.cache, room) if categories is not None else ()
            ),
            trendlines=_chart_extras.trendlines(s),
            y_error_bars=_chart_extras.error_bars(s)[1],
            x_error_bars=_chart_extras.error_bars(s)[0],
            color=_chart_extras.OTHER if group.type in _LINED and s.where in colored
            else _chart_extras.color_of(s),
        ))  # fmt: skip
    return tuple(out)


def _points(cache: xlio.NumCache | xlio.StrCache | xlio.MultiLevelStrCache) -> Iterable[
    xlio.CachePoint
]:  # fmt: skip
    if isinstance(cache, xlio.MultiLevelStrCache):
        return cache.levels[0] if cache.levels else ()
    return cache.points


def reasons_of(chart: xlio.Chart) -> tuple[str, ...]:
    """Why a chart is not modelled (:attr:`ChartView.reasons`); empty for one that is."""
    if chart.chartex:
        return ("chartex",)
    out: list[str] = []
    kinds = [kind_of(g) for g in chart.groups]
    if not kinds or any(k not in _FIVE for k in kinds):
        out.append("kind")
    if chart.pivot_source is not None:
        out.append("pivot_chart")
    axes = [g.ax_ids for g in chart.groups]
    if len(kinds) > 1 and (
        "pie" in kinds
        or any(
            kinds[i] == kinds[j] and axes[i] == axes[j]
            for i in range(len(kinds)) for j in range(i)
        )
    ):  # fmt: skip
        out.append("combination")
    features: set[str] = set()
    unparsed = False
    for u in chart.unparsed:
        name = _local(u.element.tag)
        if name in _FEATURES:
            features.add(_FEATURES[name])
        elif name not in _KNOWN:
            unparsed = True
        for e in u.element.iter():
            inner = _local(e.tag)
            if inner in _FEATURES and inner != name:
                features.add(_FEATURES[inner])
            elif inner == "effectLst" and len(e):
                features.add("effects")
            elif inner == "showBubbleSize" and e.get("val", "1") in ("1", "true"):
                features.add("bubble_size_labels")
    out += [f"feature:{f}" for f in sorted(features)]
    if unparsed:
        out.append("unparsed")
    return tuple(out)


def _anchor(
    chart: xlio.Chart, layouts: dict[str, Layout], data: bytes, sheet: str, platform: PlatformName
) -> str | None:
    frame = chart.frame
    if frame is None:
        return None
    anchor = frame.anchor
    if anchor.from_ is None or anchor.to is None:
        if sheet not in layouts:
            layouts[sheet] = Layout(data, sheet, platform)
        box = drawn_box(layouts[sheet], anchor)
        if box is None:
            return None
        left, top, width, height = box
        anchor = picture_box(layouts[sheet], 1, 1, width, height, (left, top)).anchor
    assert anchor.from_ is not None
    assert anchor.to is not None
    start = address(anchor.from_.row + 1, anchor.from_.column + 1)
    end = address(anchor.to.row + 1, anchor.to.column + 1)
    return start if start == end else f"{start}:{end}"


def view_of(
    chart: xlio.Chart,
    sheet: xlio.Sheet,
    position: int,
    book: xlio.Workbook,
    layouts: dict[str, Layout],
    data: bytes,
    platform: PlatformName,
    room: _Room,
) -> ChartView:
    """The view of one chart ``sheet`` shows, ``position`` its place in z-order."""
    reasons = reasons_of(chart)
    on_chart_sheet = sheet.kind == "chartsheet"
    first = chart.groups[0] if chart.groups else None
    grouping = None
    if first is not None and first.grouping is not None:
        grouping = _GROUPING.get(first.grouping, first.grouping)
    rich = chart.title is not None and chart.title.rich
    axes = _axes(chart)
    second = secondary_of(chart)
    return ChartView(
        sheet=sheet.name,
        name=None if on_chart_sheet or chart.frame is None else chart.frame.name,
        anchor=None if on_chart_sheet else _anchor(chart, layouts, data, sheet.name, platform),
        position=position,
        kind=None if chart.chartex or first is None else kind_of(first),
        grouping=grouping,
        title=_chart_title(chart, book.parts.read(chart.part) if rich else None),
        legend=_LEGEND.get(chart.legend_pos or "r", chart.legend_pos) if chart.legend else None,
        series=_series(chart, room),
        pivot_table=None if chart.pivot_source is None
        else chart.pivot_source.rpartition("]")[2],
        category_axis=axes[0],
        value_axis=axes[1],
        secondary_axis=None if second is None else axis_of(chart, second),
        x_axis=axes[2],
        y_axis=axes[3],
        modelled=not reasons,
        reasons=reasons,
    )  # fmt: skip


def views(data: bytes, platform: PlatformName) -> tuple[ChartView, ...]:
    """The workbook's charts, sheet by sheet, each sheet's in z-order."""
    out: list[ChartView] = []
    layouts: dict[str, Layout] = {}
    room = _Room(_ROOM)
    on: list[bool] = []  # what a flag the file leaves out is
    with _reading.shared(data) as book:
        seen: set[str] = set()
        for sheet in book:
            held = [c for c in sheet.charts if c.part not in seen]
            seen.update(c.part for c in held)
            # a frame's fallback chart is what older Excel shows instead of its other branch's
            chosen = {id(c.frame) for c in held if c.frame is not None and c.branch == "Choice"}
            frames: dict[int, int] = {}
            for chart in held:
                key = id(chart.frame) if chart.frame is not None else id(chart)
                if chart.branch == "Fallback" and key in chosen:
                    continue
                position = frames.setdefault(key, len(frames) + 1)
                out.append(view_of(
                    settled(chart, book, on), sheet, position, book, layouts, data, platform, room
                ))  # fmt: skip
    return tuple(out)
