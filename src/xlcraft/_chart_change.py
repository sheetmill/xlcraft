"""Changes to a chart a sheet holds, through xlio's setters (private module).

What Excel writes for each change is the capture ``chart_change`` (on charts with formatting of
their own): the element the setting lives in changes, the rest of the part stays. A change Excel
was not recorded making, or whose recorded form xlio does not write, is refused with
``chart.feature`` before anything changes.
"""

from __future__ import annotations

import dataclasses
import io
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable
from dataclasses import fields
from typing import Any

import xlio

from xlcraft import _chart_add, _chart_extras, _reading
from xlcraft._chart_extras import Gradient
from xlcraft._chart_view import (
    ChartAxis,
    ChartView,
    axis_of,
    labels_of,
    secondary_of,
    views,
)
from xlcraft._errors import RefusedError, UnsupportedError
from xlcraft._pivot_spec import UNCHANGED, Unchanged
from xlcraft._refs import PlatformName, area
from xlcraft._styles import Color

LEGENDS = {"right": "r", "left": "l", "top": "t", "bottom": "b", "top_right": "tr", None: None}


def feature(message: str, sheet: str) -> UnsupportedError:
    """The refusal of a change xlcraft has no recorded form for, or does not write yet."""
    return UnsupportedError(
        "chart.feature", f"{message}: xlcraft does not write this yet: nothing was changed",
        sheet=sheet,
    )  # fmt: skip


def find(
    data: bytes, sheet: str, name: str | ChartView, platform: PlatformName, *, changed: bool = True
) -> tuple[xlio.Chart, ChartView]:
    """The sheet's chart ``name`` names (case aside), or a view of :attr:`Workbook.charts`.

    Raises:
        KeyError: No such chart on the sheet, or no longer where a view of one of two charts
            with its name shows it.
        ValueError: A view of another sheet's chart.
        UnsupportedError: ``chart.name_ambiguous``: two charts of the sheet have the name;
            ``chart.not_modeled``: a chart outside the model.
    """
    held = [v for v in views(data, platform) if v.sheet == sheet]
    if isinstance(name, ChartView):
        if name.sheet != sheet:
            raise ValueError(f"a chart of the sheet {name.sheet!r}, not of {sheet!r}")
        found = [v for v in held if (v.position, v.name, v.kind) ==
                 (name.position, name.name, name.kind)]  # fmt: skip
        called = name.name
        if len([v for v in held if (v.name or "").casefold() == (called or "").casefold()]) > 1:
            # a view taken before another of the name was deleted or moved names no other
            found = [v for v in found if v.anchor == name.anchor]
    else:
        found = [v for v in held if (v.name or "").casefold() == name.casefold()]
        called = name
    if not found:
        raise KeyError(f"no chart named {called!r} on the sheet {sheet!r}")
    if len(found) > 1:
        raise UnsupportedError(
            "chart.name_ambiguous", f"{len(found)} charts of the sheet are named {called!r}, at "
            f"{', '.join(str(v.anchor) for v in found)}: give the chart itself, from "
            "Workbook.charts: nothing was changed", sheet=sheet,
        )  # fmt: skip
    (view,) = found
    if changed and not view.modeled:
        raise UnsupportedError(
            "chart.not_modeled", f"the chart {called!r} holds what xlcraft does not change "
            f"({', '.join(view.reasons)}): nothing was changed", sheet=sheet,
        )  # fmt: skip
    with _reading.shared(data) as book:
        return _at(book.sheet(sheet), view.position), view


def _at(sheet: xlio.Sheet, position: int) -> xlio.Chart:
    """The sheet's chart at ``position`` in z-order, as the views number them."""
    frames: list[int] = []
    for chart in sheet.charts:
        key = id(chart.frame) if chart.frame is not None else id(chart)
        if key not in frames:
            frames.append(key)
        if frames.index(key) == position - 1:
            return chart
    raise KeyError(position)  # pragma: no cover - the views number the same charts


# the settings of an axis Excel works out where the axis has none of its own
_AUTOMATIC = ("min", "max", "major_unit", "minor_unit", "log_base")


def axis_settings(
    chart: xlio.Chart, kind: str, sheet: str, **given: ChartAxis | Unchanged
) -> list[tuple[str, dict[str, Any]]]:  # fmt: skip
    """Each axis given, at its place in the chart, with what ``set_axis`` is to write.

    An omitted field stays; a ``None`` resets to Excel's default, which is written where the
    chart differs from it and Excel's form is recorded.
    """
    by_id = {a.ax_id: a for a in chart.axes if a.ax_id is not None}
    held = [by_id[i] for i in chart.groups[0].ax_ids if i in by_id]
    places: dict[str, xlio.ChartAxis] = {}
    if kind == "scatter":
        across = next((a for a in held if a.ax_pos in ("b", "t")), held[0] if held else None)
        if across is not None:
            places["x_axis"] = across
        up = next((a for a in held if a is not across), None)
        if up is not None:
            places["y_axis"] = up
    elif kind != "pie":
        for a in held:
            places["value_axis" if a.type == "valAx" else "category_axis"] = a
        second = secondary_of(chart)
        if second is not None:
            places["secondary_axis"] = second
    out = []
    for argument, axis in given.items():
        if isinstance(axis, Unchanged):
            continue
        if argument not in places:
            raise ValueError(f"the chart has no {argument}")
        at = places[argument]
        now = axis_of(chart, at)
        wanted: dict[str, Any] = {}
        for f in fields(axis):
            value = getattr(axis, f.name)
            if isinstance(value, Unchanged):
                continue
            if value is None:  # Excel's default
                value = {"kind": "auto" if argument == "category_axis" else None,
                         "deleted": False, "reversed": False, "minor_gridlines": False,
                         "major_gridlines": argument not in ("category_axis", "secondary_axis"),
                         }.get(f.name)  # fmt: skip
            if value != getattr(now, f.name):
                wanted[f.name] = "auto" if value is None and f.name in _AUTOMATIC else value
        shown = {k: v for k, v in wanted.items() if k != "deleted" or v}
        # xlio says which axis can be shown again
        _chart_add.check_axis(argument, shown, date=at.type == "dateAx")
        if "title" in wanted and now.title is not None:
            raise feature(f"the {argument}'s title changed or removed", sheet)
        if "kind" in wanted and now.kind == "date":
            raise feature("a date axis made another kind", sheet)
        if wanted:
            out.append((at.where, wanted))
    return out


def written(
    package: xlio.edit.Package,
    data: bytes,
    reopen: Callable[[bytes], object],
    change: Callable[[xlio.edit.Chart], None],
    part: str,
    sheet: str,
) -> None:
    """Make ``change`` to the chart ``part`` and write it, or leave the package as ``data``."""
    saved(package, data, reopen, lambda p: change(p.chart(part)), sheet, part)


def saved(
    package: xlio.edit.Package,
    data: bytes,
    reopen: Callable[[bytes], object],
    change: Callable[[xlio.edit.Package], None],
    sheet: str,
    part: str | None = None,
) -> None:
    """Make ``change`` to the package and write it, or leave the package as ``data`` holds it.

    xlio checks what a part can take as it writes it: what it refuses there is refused here,
    with the package as it was.
    """
    buffer = io.BytesIO()
    try:
        change(package)
        package.save_to(buffer)
        if part is not None:
            with zipfile.ZipFile(buffer) as z:  # an element added to a part spelled otherwise
                ET.fromstring(z.read(part.lstrip("/")))
    except (KeyError, ValueError, ET.ParseError) as exc:
        reopen(data)
        said = str(exc.args[0] if exc.args else exc)
        raise feature(f"this change of this chart ({said})", sheet) from exc
    except BaseException:
        reopen(data)
        raise
    reopen(buffer.getvalue())


_LOOKS = ("markers", "color", *_chart_extras.EXTRAS)


def series_at(chart: xlio.Chart, position: int) -> tuple[xlio.ChartGroup, xlio.ChartSeries]:
    """The series at ``position`` in plot order, from 1, across the chart's groups."""
    held = [(g, s) for g in chart.groups for s in g.series]
    if not 1 <= position <= len(held):
        raise IndexError(f"the chart has {len(held)} series: no series {position}")
    order = [(n if s.order is None else s.order, n) for n, (_, s) in enumerate(held)]
    return held[sorted(order)[position - 1][1]]


def settings(
    chart: xlio.Chart,
    view: ChartView,
    given: dict[str, Any],
    snapshot: bytes,
    set_title: Callable[[xlio.edit.Chart, str], None],
) -> list[Callable[[xlio.edit.Chart], None]]:
    """The setter calls that give ``chart`` the settings of ``given`` that it has not.

    ``given``: :meth:`xlcraft.Sheet.change_chart`'s arguments, those left out aside.
    """
    out: list[Callable[[xlio.edit.Chart], None]] = []
    kind, sheet = str(view.kind), view.sheet
    group = chart.groups[0]
    mixed = len(chart.groups) > 1
    if kind in _chart_add.RECORDED_KINDS:
        given = _recorded_kind(chart, group, kind, view, given)
        if "data_labels" in given:
            shown = given.pop("data_labels")
            out.append(lambda c: c.set_data_labels(group.where, show_val=shown))

    if "title" in given and given["title"] != view.title:
        title = given["title"]
        if title is None:
            out.append(lambda c: c.set_title())
        elif title == "auto":
            raise feature("a title made automatic again", sheet)
        else:
            _chart_add.title_cell(title, sheet, snapshot)  # refused here, before the write
            out.append(lambda c: set_title(c, title))
    if "legend" in given:
        if given["legend"] not in LEGENDS:
            raise ValueError(
                "legend is right, left, top, bottom, top_right or None: " + repr(given["legend"])
            )
        if given["legend"] != view.legend:
            position: Any = LEGENDS[given["legend"]]
            out.append(lambda c: c.set_legend(position))

    of_group = ("grouping", "gap_width", "overlap", "vary_colors", "markers", "smooth",
                "data_labels")  # fmt: skip
    one = {k: v for k, v in given.items() if k in of_group}
    bars = [g for g in chart.groups if g.type == "barChart"]
    if one and mixed and not (set(one) == {"gap_width"} and bars == [group]):
        raise feature(f"a combination's {', '.join(one)}", sheet)
    out += _group(chart, group, kind, view, one)
    axes = {k: v for k, v in given.items() if k.endswith("_axis")}
    for where, values in axis_settings(chart, kind, sheet, **axes):
        out.append(lambda c, w=where, v=values: _chart_add.set_axis(c, w, v))  # type: ignore[misc]
    return out


def _recorded_kind(
    chart: xlio.Chart, group: xlio.ChartGroup, kind: str, view: ChartView, given: dict[str, Any]
) -> dict[str, Any]:
    """Refuse a change of an area, doughnut, radar or stock chart that xlio has no record of.

    Recorded (xlio's captures ``chart_kind_changes`` and ``chart_kind_labels``, both
    platforms): the title, the legend, the value axis's major gridlines, and data labels shown
    at Excel's own place (but on a doughnut) or removed; a radar chart's axes deleted (capture
    ``chart_axis_more``). ``given`` comes back with data labels as whether they are shown, or
    without them where the chart has what is asked.
    """
    out = dict(given)
    axes = ("category_axis", "value_axis")
    unrecorded = [k for k in given if k not in ("title", "legend", *axes, "data_labels")]
    for argument in axes:
        axis = given.get(argument)
        if axis is None:
            continue
        allowed = _chart_add.recorded_axes(kind, argument)
        now = getattr(view, argument)
        for f in fields(axis):
            value = getattr(axis, f.name)
            # an axis shown again is not recorded; one shown already stays so
            stays = f.name == "deleted" and not value and not (now is not None and now.deleted)
            recorded = f.name in allowed and (f.name != "deleted" or bool(value) or stays)
            if value is UNCHANGED or recorded:
                continue
            unrecorded.append(f"{argument}.{f.name}={value!r}")
    if "data_labels" in given:
        labels = given["data_labels"]
        shown: bool | None = False
        if labels is not None:
            other = [f.name for f in fields(labels) if f.name != "value"
                     and getattr(labels, f.name) not in (None, UNCHANGED)]  # fmt: skip
            unrecorded += [f"data_labels.{n}" for n in other]
            shown = bool(labels.value) if labels.value is not UNCHANGED else None
        if shown and kind == "doughnut":
            unrecorded.append("data labels shown")
        held = any(labels_of(chart, s.where) is not None for s in group.series)
        if shown is None or shown == held:
            del out["data_labels"]
        else:
            out["data_labels"] = shown
    if unrecorded:
        raise feature(f"a {kind} chart's {', '.join(unrecorded)}", view.sheet)
    return out


def _group(
    chart: xlio.Chart, group: xlio.ChartGroup, kind: str, view: ChartView, given: dict[str, Any]
) -> list[Callable[[xlio.edit.Chart], None]]:
    """The calls for the settings of a chart's one group and its series."""
    out: list[Callable[[xlio.edit.Chart], None]] = []
    bars = kind in ("column", "bar")
    values: dict[str, Any] = {}
    for name in ("gap_width", "overlap"):
        if name in given:
            if not bars:
                raise ValueError(f"a {kind} chart has no gap width or overlap")
            if given[name] is None:
                raise feature(f"{name} made Excel's default again", view.sheet)
            if given[name] != getattr(group, name):
                values[name] = given[name]
    if "grouping" in given and given["grouping"] != view.grouping:
        wanted = given["grouping"]
        if kind in ("pie", "scatter"):
            raise ValueError(f"a {kind} chart has no grouping: {wanted!r}")
        allowed = ("clustered" if bars else "standard", "stacked", "percent_stacked")
        if wanted not in allowed:
            raise ValueError(f"grouping is one of {', '.join(allowed)}: {wanted!r}")
        if not bars or view.grouping != "clustered":
            raise feature(f"a {view.grouping} {kind} chart made {wanted}", view.sheet)
        values["grouping"] = _chart_add.GROUPINGS[wanted]
        values.setdefault("overlap", 100)  # the gap width stays (capture chart_change)
    if values:
        out.append(lambda c: c.set_group(group.where, **values))
    vary = given.get("vary_colors", UNCHANGED)
    if vary is not UNCHANGED and (vary is None or vary != bool(group.vary_colors)):
        _chart_add.check_vary_colors(bool(vary), kind, len(group.series), view.sheet)
        out.append(lambda c: c.set_group(group.where, vary_colors=True))
    if "markers" in given:
        out += [m for s in group.series for m in markers(kind, s, given["markers"], view.sheet)]
    if "smooth" in given:
        if kind != "scatter":
            raise ValueError("smooth is a scatter chart's")
        if given["smooth"] is not True:
            raise feature(f"smooth={given['smooth']!r} of a chart the sheet holds", view.sheet)
        out += [
            lambda c, w=s.where: c.set_series(w, smooth=True)  # type: ignore[misc]
            for s in group.series
        ]
    if "data_labels" in given:
        labels = _labels(chart, group, kind, given["data_labels"], view.sheet)
        if labels is not None:
            out.append(lambda c: c.set_data_labels(group.where, **labels))
    return out


def _labels(
    chart: xlio.Chart,
    group: xlio.ChartGroup,
    kind: str,
    labels: _chart_add.DataLabels | None,
    sheet: str,
) -> dict[str, Any] | None:
    """``set_data_labels``' arguments for the change; ``None``: the chart has what is asked.

    ``labels``: ``None`` for none; a field left out stays, ``None`` is Excel's default (not
    shown, no position or number format of its own). Values shown at a position, labels of
    values moved, and labels removed are recorded (capture ``chart_change``); the rest is refused.
    """
    held = [labels_of(chart, s.where) for s in group.series]
    if labels is None:
        return {"show_val": False} if any(h is not None for h in held) else None
    _chart_add.check_position(labels)
    asked: dict[str, Any] = {}
    for f in fields(labels):
        value = getattr(labels, f.name)
        if isinstance(value, Unchanged):
            continue
        if f.name == "position":
            value = None if value is None else _chart_add.POSITIONS[value]
        elif f.name != "number_format":
            value = bool(value)
        asked[f.name] = value
    bare: dict[str, Any] = dict.fromkeys(("value", "category", "series_name", "percent"), False)
    bare |= dict.fromkeys(("position", "number_format"))
    differing = [{k for k, v in asked.items() if v != (h or bare)[k]} for h in held]
    if not any(differing):
        return None
    others = any(h is not None and (h["own"] or h["category"] or h["series_name"] or h["percent"])
                 for h in held)  # fmt: skip
    if asked.get("value") is False and not others and all(d <= {"value"} for d in differing):
        return {"show_val": False}
    position = asked.get("position")
    shown = [h is not None and h["value"] for h in held]
    if (
        not others
        and all(d <= {"value", "position"} for d in differing)
        and (all(shown) or (asked.get("value") and all(h is None for h in held)))
        and position
        in {_chart_add.POSITIONS[p] for p in _chart_add.POSITIONS_BY_KIND[kind] if p is not None}
    ):
        return {"show_val": True, "position": position}
    raise feature("data labels changed", sheet)


def markers(
    kind: str, series: xlio.ChartSeries, shown: bool | None, sheet: str
) -> list[Callable[[xlio.edit.Chart], None]]:
    """The call that shows a line series' markers, or hides a line or scatter series'."""
    if kind not in ("line", "scatter"):
        raise ValueError(f"a {kind} chart has no markers")
    if shown is None or (shown and kind != "line"):
        raise feature(f"markers={shown!r} of a {kind} chart the sheet holds", sheet)
    return [lambda c: c.set_series(series.where, marker="circle" if shown else "none")]


def same_reference(one: str | None, other: str | None) -> bool:
    """Whether two references name the same cells, ``'Data'!B1`` and ``Data!$B$1`` too."""

    def plain(text: str | None) -> tuple[str, str] | None:
        if text is None:
            return None
        at, _, cells = text.rpartition("!")
        if "!" in at or "," in cells:  # several areas
            return "", text
        if at[:1] == "'" and at[-1:] == "'":
            at = at[1:-1].replace("''", "'")
        return at.casefold(), cells.replace("$", "").upper()

    return plain(one) == plain(other)


def _share_cells(one: str | None, other: str) -> bool:
    """Whether two references share cells of one row or column: Excel keeps the formatting.

    A series given other cells loses its own (capture ``chart_change``: ``series_later_start``
    keeps it; ``series_other_cells`` does not, nor ``data_rows``, whose row crosses the column the
    series read in one cell).
    """
    if one is None or "," in one or "," in other or "#" in one:
        return False
    (at, _, cells), (on, _, others) = one.rpartition("!"), other.rpartition("!")
    if at.strip("'").casefold() != on.strip("'").casefold():
        return False
    r1, c1, r2, c2 = area(cells.replace("$", ""))
    s1, d1, s2, d2 = area(others.replace("$", ""))
    column = c1 == c2 == d1 == d2 and r1 <= s2 and s1 <= r2
    row = r1 == r2 == s1 == s2 and c1 <= d2 and d1 <= c2
    return column or row


def _rewired(
    chart: xlio.Chart,
    old: xlio.ChartSeries,
    new: _chart_add.Planned,
    cached: tuple[Any, Any, Any],
    scatter: bool,
    sheet: str,
) -> list[Callable[[xlio.edit.Chart], None]]:
    """The calls that make the series ``old`` read what ``new`` names, where it does not."""
    out: list[Callable[[xlio.edit.Chart], None]] = []
    name, across, values = cached
    unread = [r for r, c in ((new.name, name), (new.categories, across), (new.values, values))
              if r is not None and c is None]  # fmt: skip
    held = old.y_val if scatter else old.val
    was = None if held is None else held.reference
    if not same_reference(new.values, was):
        if not _share_cells(was, new.values):
            # its fill, outline and points' own go, where it has them; its markers, whether a
            # shape, a size or colors, and its labels stay (xlio's capture ``chart_format``)
            out.append(lambda c: c.remove_format(old.where))
        where = f"{old.where}/{'yVal' if scatter else 'val'}"
        out.append(lambda c: c.set_data(where, "numRef", reference=new.values, cache=values))
    place = f"{old.where}/tx"
    if new.text is not None:
        if old.tx is None or old.tx.text != new.text:
            out.append(lambda c: c.set_data(place, "v", text=new.text))
    elif new.name is None:
        if old.tx is not None:
            out.append(lambda c: c.remove_data(place))
    elif old.tx is None or not same_reference(old.tx.reference, new.name):
        out.append(lambda c: c.set_data(place, "strRef", reference=new.name, cache=name))
    data = old.x_val if scatter else old.cat
    spot = f"{old.where}/{'xVal' if scatter else 'cat'}"
    if new.categories is None:
        if data is not None:
            out.append(lambda c: c.remove_data(spot))
    elif data is None or not same_reference(data.reference, new.categories):
        typed = _chart_add.typed(across)
        out.append(lambda c: c.set_data(spot, typed, reference=new.categories, cache=across))
    if out and unread:
        raise feature(f"a series reading {', '.join(unread)}", sheet)
    return out


def _read(series: xlio.ChartSeries, scatter: bool, sheet: str) -> _chart_add.Planned:
    """What a series of a chart reads now, as the data rule gives a series."""
    values = series.y_val if scatter else series.val
    across = series.x_val if scatter else series.cat
    if values is None or values.reference is None or (
        across is not None and across.reference is None
    ):  # fmt: skip
        raise feature("a series that holds values of its own", sheet)
    name = series.tx
    return _chart_add.Planned(
        None if name is None else name.reference, None if across is None else across.reference,
        values.reference, text=None if name is None else name.text,
    )  # fmt: skip


def data(
    chart: xlio.Chart,
    view: ChartView,
    snapshot: bytes,
    source: str,
    ref: str,
    series_in: str | None,
    platform: PlatformName,
) -> list[Callable[[xlio.edit.Chart], None]]:
    """The calls that give the chart the series of the range ``ref`` on ``source``."""
    kind = str(view.kind)
    if len(chart.groups) > 1:
        raise feature("a combination's data range", view.sheet)
    scatter = kind == "scatter"
    reads_now = [v.reference for g in chart.groups for s in g.series
                 if (v := s.y_val if scatter else s.val) is not None and v.reference]  # fmt: skip
    down = next((d for r in reads_now if (d := _chart_add.one_column(r)) is not None), None)
    planned = _chart_add.plan(
        snapshot, source, ref, kind, series_in,
        None if down is None else "columns" if down else "rows",
    )  # fmt: skip
    if not planned:
        raise RefusedError("chart.data", f"a range of blank cells: {ref!r}", sheet=source)
    if kind == "stock" and len(planned) != 3:
        raise RefusedError(
            "chart.data", f"a stock chart takes three series, the high, low and close prices in "
            f"that order, and this range gives {len(planned)}", sheet=source,
        )  # fmt: skip
    more = len(planned) - len(view.series)
    held = [series_at(chart, k)[1] for k in range(1, len(view.series) + 1)]
    for k, new in enumerate(planned):
        reads = [j for j, s in enumerate(held) if (v := s.y_val if scatter else s.val) is not None
                 and _share_cells(v.reference, new.values)]  # fmt: skip
        if reads and k not in reads:  # its formatting goes with its cells (``data_longer``)
            raise feature("a range that moves a series to another place", view.sheet)
    if more > 0 and kind not in ("column", "bar"):
        raise feature(
            f"a range of {len(planned)} series for a chart of {len(view.series)}", view.sheet
        )
    caches = _chart_add.caches(snapshot, kind, planned, platform)
    out = []
    for k, (new, cached) in enumerate(zip(planned, caches, strict=True), start=1):
        if k > len(view.series):  # after the chart's own, as Excel adds them (``data_wider``)
            out.append(_added(chart.groups[0], new, cached, view.sheet))
            continue
        _, old = series_at(chart, k)
        out += _rewired(chart, old, new, cached, scatter, view.sheet)
    for old in reversed(held[len(planned) :]):  # each write renumbers the places after it
        out.append(lambda c, w=old.where: c.remove_series(w))  # type: ignore[misc]
    return out


def _added(
    group: xlio.ChartGroup,
    new: _chart_add.Planned,
    cached: tuple[Any, Any, Any],
    sheet: str,
    extras: Callable[[str], list[Callable[[xlio.edit.Chart], object]]] = lambda _: [],
) -> Callable[[xlio.edit.Chart], None]:
    """The call that adds a series of columns or bars to the group, last."""
    name, across, values = cached
    for reference, cache in ((new.name, name), (new.categories, across), (new.values, values)):
        if reference is not None and cache is None:
            raise feature(f"a series reading {reference}", sheet)

    def add(c: xlio.edit.Chart) -> None:
        where = c.add_series(group.where)
        if new.text is not None:
            c.set_data(f"{where}/tx", "v", text=new.text)
        elif new.name is None:
            c.remove_data(f"{where}/tx")
        else:
            c.set_data(f"{where}/tx", "strRef", reference=new.name, cache=name)
        if new.categories is None:
            c.remove_data(f"{where}/cat")
        else:
            typed = _chart_add.typed(across)
            c.set_data(f"{where}/cat", typed, reference=new.categories, cache=across)
        c.set_data(f"{where}/val", "numRef", reference=new.values, cache=values)
        if new.color is not None:
            c.set_series(where, color=_chart_extras.fill(new.color))
        for call in extras(where):
            call(c)

    return add


def add(
    chart: xlio.Chart,
    view: ChartView,
    snapshot: bytes,
    given: _chart_add.ChartSeries,
    platform: PlatformName,
) -> list[Callable[[xlio.edit.Chart], None]]:
    """The calls that add the series ``given`` to the chart, after its own."""
    kind, sheet = str(view.kind), view.sheet
    (new,) = _chart_add.given(kind, [given], sheet, snapshot)
    if len(chart.groups) > 1 or kind not in ("column", "bar") or given.kind or given.secondary:
        raise feature("a series added but to a column or bar chart, of its kind", sheet)
    held = _read(chart.groups[0].series[0], False, sheet)
    if given.categories is None:  # one series' categories are every series'
        new = dataclasses.replace(new, categories=held.categories)
    elif not same_reference(new.categories, held.categories):
        raise feature("a series added with other categories than the chart's", sheet)
    (cached,) = _chart_add.caches(snapshot, kind, [new], platform)
    stacked = chart.groups[0].grouping in ("stacked", "percentStacked")
    asked = _chart_extras.checked(kind, _chart_extras.given(given), stacked=stacked)

    def extras(where: str) -> list[Callable[[xlio.edit.Chart], object]]:
        return _chart_extras.calls(where, asked, None, sheet, snapshot, platform)

    return [_added(chart.groups[0], new, cached, sheet, extras)]


def remove(chart: xlio.Chart, view: ChartView, position: int) -> Callable[[xlio.edit.Chart], None]:
    """The call that removes the series at ``position``; the others keep their colors."""
    _, one = series_at(chart, position)
    if len(chart.groups) > 1:
        raise feature("a combination's series removed", view.sheet)
    if len(view.series) == 1:
        raise feature("a chart's only series removed", view.sheet)
    if view.kind == "stock":
        raise feature("a stock chart's series removed", view.sheet)
    return lambda c: c.remove_series(one.where)


def colored(
    kind: str, where: str, color: Color | Gradient | None, sheet: str
) -> Callable[[xlio.edit.Chart], None]:
    """The call that gives a series a color; ``None``: Excel's automatic one."""
    _chart_extras.check_colored(kind, color, sheet)
    made = _chart_extras.fill(color) or "auto"
    return lambda c: c.set_series(where, color=made)


def series(
    chart: xlio.Chart,
    view: ChartView,
    snapshot: bytes,
    position: int,
    given: dict[str, Any],
    platform: PlatformName,
) -> list[Callable[[xlio.edit.Chart], None]]:
    """The calls that change the series at ``position`` as ``given`` says."""
    group, one = series_at(chart, position)
    kind, sheet = view.series[position - 1].kind, view.sheet
    _chart_extras.check_color(given.get("color"), sheet)
    scatter = kind == "scatter"
    if scatter and "categories" in given:
        raise ValueError("a scatter chart's series take x_values, not categories")
    if not scatter and "x_values" in given:
        raise ValueError(f"a {kind} chart's series take categories, not x_values")
    asked = {k: v for k, v in given.items() if k in _chart_extras.EXTRAS}
    stacked = group.grouping in ("stacked", "percentStacked")
    extras = _chart_extras.checked(kind, asked, stacked=stacked)
    out: list[Callable[[xlio.edit.Chart], Any]] = []
    sources = {k: v for k, v in given.items() if k not in _LOOKS}
    if sources:
        now = _read(one, scatter, sheet)
        name, text = now.name, now.text
        if "name" in given and given["name"] != view.series[position - 1].name:
            label = given["name"]
            cell = None if label is None else _chart_add.named_cell(label)
            name = None if cell is None else _chart_add.absolute(cell, sheet, snapshot)
            text = label if cell is None else None
        across = now.categories
        wider = "x_values" if scatter else "categories"
        if wider in given:
            asked = given[wider]
            across = None if asked is None else _chart_add.absolute(asked, sheet, snapshot)
        values = now.values
        if "values" in given:
            values = _chart_add.absolute(given["values"], sheet, snapshot)
        new = _chart_add.Planned(name, across, values, text=text)
        (cached,) = _chart_add.caches(snapshot, kind, [new], platform)
        out += _rewired(chart, one, new, cached, scatter, sheet)
        if not scatter and across != now.categories:
            if len(chart.groups) > 1:
                raise feature("a combination's categories", sheet)
            for other in group.series:  # one series' categories are every series'
                if other is not one:
                    held = _read(other, scatter, sheet)
                    made = _chart_add.Planned(held.name, across, held.values, text=held.text)
                    (theirs,) = _chart_add.caches(snapshot, kind, [made], platform)
                    out += _rewired(chart, other, made, theirs, scatter, sheet)
    if "markers" in given:
        out += markers(kind, one, given["markers"], sheet)
    if "color" in given:
        out.append(colored(kind, one.where, given["color"], sheet))
    out += _chart_extras.calls(one.where, extras, one, sheet, snapshot, platform)
    return out
