"""Which rows an AutoFilter keeps, and the record Excel writes for a criterion (private module).

Every rule here is Excel's, the same on both platforms (captures ``autofilter_match`` and
``autofilter_record``). A column's criterion is evaluated from its record (``filterColumn``), as
Excel reapplies it, so the columns already filtered and the one being set are treated alike.
"""

from __future__ import annotations

import colorsys
import datetime as dt
import math
import re
from collections.abc import Callable, Sequence
from dataclasses import dataclass, field
from typing import Any

import xlformat
import xlio
import xlrecalc

from xlcraft import filters
from xlcraft._errors import UnsupportedError
from xlcraft._read import IndexedColor, ReadColor
from xlcraft._styles import ThemeColor
from xlcraft._viewer import Viewer

__all__ = ["NOTHING", "WHITE", "Context", "Entry", "keeps", "record", "rgb_of"]

_WILD = re.compile(r"(?<!~)(?:~~)*[*?]")
_OPS = {
    "equal": "equal",
    "not_equal": "notEqual",
    "greater_than": "greaterThan",
    "greater_than_or_equal": "greaterThanOrEqual",
    "less_than": "lessThan",
    "less_than_or_equal": "lessThanOrEqual",
}
_COUNTIF_OPS = {
    "notEqual": "<>",
    "greaterThan": ">",
    "greaterThanOrEqual": ">=",
    "lessThan": "<",
    "lessThanOrEqual": "<=",
}
_MONTHS = (
    "january",
    "february",
    "march",
    "april",
    "may",
    "june",
    "july",
    "august",
    "september",
    "october",
    "november",
    "december",
)
WHITE = "FFFFFF"
NOTHING = "no cell's color"  # a filter's color that no cell shows


@dataclass(frozen=True, slots=True)
class Entry:
    """One cell of a filtered column below the header.

    Attributes:
        value: The value (a formula's result): number, text, logical, ``ErrorValue`` or ``None``.
        text: The displayed text, U+0020 removed at both ends.
        date: The value is a number under a date or time format.
        fill: The color its fill shows (``RRGGBB``), or ``None`` for no fill.
        font: Its font's color (``RRGGBB``), or ``None`` for automatic.
    """

    value: Any
    text: str
    date: bool = False
    fill: str | None = None
    font: str | None = None


@dataclass(frozen=True, slots=True)
class Context:
    """What evaluating a criterion reads besides the cells."""

    viewer: Viewer
    date1904: bool
    now: dt.datetime
    dxf_color: Callable[[int, bool], str | None] = field(default=lambda i, cell: None)
    """A filter's dxf ``i``: the color Excel reads from it (cell color: the fill's background;
    font color: its foreground), ``None`` for a dxf without a fill."""


def _unescape(text: str) -> str:
    return re.sub(r"~([*?~])", r"\1", text)


def _countif(op: str, val: str, ctx: Context) -> Callable[[Any], bool]:
    """COUNTIF's test (``xlrecalc.criterion``) of a comparison a file holds, over cells' values.

    The file spells a number as in en-US whatever the region (capture ``region_edits``: ``2.5`` is
    two and a half under Germany's settings, ``1.2.2026`` a text); the cells' texts are read, and
    ordered, by the viewer's settings.
    """
    viewer, usual = ctx.viewer, Viewer.of(ctx.viewer.platform)
    if not viewer.usual and val:
        number = _value(val, usual, ctx)
        if number is not None:
            val = repr(number).replace(".", str(viewer.regional_settings.decimal_separator))
        elif _value(val, viewer, ctx) is not None:
            viewer = usual  # a text, which the region alone would read as a number
    return xlrecalc.criterion(op + val, **viewer.options, date1904=ctx.date1904, now=ctx.now)


def _value(text: str, viewer: Viewer, ctx: Context) -> float | None:
    """The number ``VALUE`` reads ``text`` as in the viewer's region, or ``None``."""
    quoted = '"' + text.replace('"', '""') + '"'
    found = xlrecalc.evaluate(
        f"=VALUE({quoted})", **viewer.options, date1904=ctx.date1904, now=ctx.now
    )
    return float(found) if _number(found) else None


def _custom_test(op: str, val: str, ctx: Context) -> Callable[[Entry], bool]:
    """One comparison of a custom filter, as Excel applies it (capture ``autofilter_match``).

    A wildcard matches texts alone, by their shown text; equality compares the shown text
    without case; the other comparisons are COUNTIF's, a text's surrounding spaces trimmed.
    """
    if op in ("equal", "notEqual") and _WILD.search(val):
        match = _countif("=", val, ctx)

        def wild(e: Entry) -> bool:
            hit = isinstance(e.value, str) and e.text != "" and match(e.text)
            return hit if op == "equal" else not hit

        return wild
    if op == "equal":
        target = _unescape(val).casefold()
        if target == "":
            return lambda e: e.text == ""
        return lambda e: e.text.casefold() == target
    if op == "notEqual" and val.strip(" ") == "":
        return lambda e: e.text != ""
    test = _countif(_COUNTIF_OPS[op], val, ctx)

    def compare(e: Entry) -> bool:
        value = e.value
        if isinstance(value, str):
            value = value.strip(" ") or None
        return test(value)

    return compare


def _serial(value: float, date1904: bool) -> dt.datetime:
    base = dt.datetime(1904, 1, 1) if date1904 else dt.datetime(1899, 12, 30)
    if not date1904 and value < 61:
        value += 1  # serials before 1 March 1900 count Excel's 29 February
    return base + dt.timedelta(days=value)


def _to_serial(day: dt.date, date1904: bool) -> float:
    base = dt.date(1904, 1, 1) if date1904 else dt.date(1899, 12, 30)
    return float((day - base).days)


def _number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _numbers(entries: Sequence[Entry]) -> list[float]:
    return [float(e.value) for e in entries if _number(e.value)]


def has_error(entries: Sequence[Entry]) -> bool:
    return any(isinstance(e.value, xlrecalc.ErrorValue) for e in entries)


def top_threshold(top: filters.Top, entries: Sequence[Entry]) -> float | None:
    """The k-th largest (smallest) number, Excel's ``filterVal``; ``None`` without numbers."""
    numbers = sorted(_numbers(entries), reverse=not top.bottom)
    if not numbers:
        return None
    k = max(1, math.floor(len(numbers) * top.count / 100)) if top.percent else int(top.count)
    return numbers[min(max(k, 1), len(numbers)) - 1]


def mean(entries: Sequence[Entry]) -> float:
    """The column's mean, Excel's ``val``: 0 when the column holds an error (as Excel)."""
    numbers = _numbers(entries)
    if has_error(entries) or not numbers:
        return 0.0
    return math.fsum(numbers) / len(numbers)


def _quarter(month: int) -> int:
    return (month - 1) // 3


def _add_months(day: dt.date, months: int) -> dt.date:
    total = day.year * 12 + day.month - 1 + months
    return dt.date(total // 12, total % 12 + 1, 1)


def period_bounds(kind: str, today: dt.date) -> tuple[dt.date, dt.date] | None:
    """A dynamic filter's half-open bounds ``[start, end)``; ``None`` for Q1-Q4 and M1-M12."""
    day = dt.timedelta(days=1)
    week = today - dt.timedelta(days=(today.weekday() + 1) % 7)  # its Sunday
    month = today.replace(day=1)
    quarter = dt.date(today.year, _quarter(today.month) * 3 + 1, 1)
    year = dt.date(today.year, 1, 1)
    bounds = {
        "today": (today, today + day),
        "yesterday": (today - day, today),
        "tomorrow": (today + day, today + 2 * day),
        "thisWeek": (week, week + 7 * day),
        "lastWeek": (week - 7 * day, week),
        "nextWeek": (week + 7 * day, week + 14 * day),
        "thisMonth": (month, _add_months(month, 1)),
        "lastMonth": (_add_months(month, -1), month),
        "nextMonth": (_add_months(month, 1), _add_months(month, 2)),
        "thisQuarter": (quarter, _add_months(quarter, 3)),
        "lastQuarter": (_add_months(quarter, -3), quarter),
        "nextQuarter": (_add_months(quarter, 3), _add_months(quarter, 6)),
        "thisYear": (year, year.replace(year=year.year + 1)),
        "lastYear": (year.replace(year=year.year - 1), year),
        "nextYear": (year.replace(year=year.year + 1), year.replace(year=year.year + 2)),
        "yearToDate": (year, today + day),
    }
    return bounds.get(kind)


def _dynamic_test(kind: str, entries: Sequence[Entry], ctx: Context) -> Callable[[Entry], bool]:
    if kind in ("aboveAverage", "belowAverage"):
        average = mean(entries)
        above = kind == "aboveAverage"
        return lambda e: _number(e.value) and (e.value > average if above else e.value < average)
    if kind in ("Q1", "Q2", "Q3", "Q4") or re.fullmatch(r"M(1[0-2]|[1-9])", kind):

        def in_part(e: Entry) -> bool:
            if not (e.date and _number(e.value)):
                return False
            month = _serial(math.floor(e.value), ctx.date1904).month
            if kind[0] == "Q":
                return _quarter(month) + 1 == int(kind[1])
            return month == int(kind[1:])

        return in_part
    bounds = period_bounds(kind, ctx.now.date())
    if bounds is None:
        raise UnsupportedError("filter.dynamic", f"a dynamic filter of type {kind!r}")
    low, high = (_to_serial(b, ctx.date1904) for b in bounds)
    return lambda e: e.date and _number(e.value) and low <= math.floor(e.value) < high


def _date_group_test(group: xlio.DateGroup, ctx: Context) -> Callable[[Entry], bool]:
    order = ("year", "month", "day", "hour", "minute", "second")
    depth = order.index(group.grouping) + 1
    wanted = tuple(getattr(group, part) for part in order[:depth])

    def test(e: Entry) -> bool:
        when = _serial(e.value, ctx.date1904)
        return tuple(getattr(when, part) for part in order[:depth]) == wanted

    return test


def keeps(column: xlio.FilterColumn, entries: Sequence[Entry], ctx: Context) -> list[bool]:
    """Which of ``entries`` the column's record keeps, as Excel applies it."""
    test: Callable[[Entry], bool]
    if column.icon is not None:
        raise UnsupportedError("filter.icon", "a filter by cell icon is not evaluated yet")
    if column.top10 is not None:
        t = column.top10
        if has_error(entries):
            return [True] * len(entries)  # Excel keeps every row (its record's filterVal 0)
        top = filters.Top(t.value, percent=t.percent, bottom=not t.top)
        threshold = top_threshold(top, entries)
        if threshold is None:
            return [False] * len(entries)
        return [
            _number(e.value) and (e.value <= threshold if top.bottom else e.value >= threshold)
            for e in entries
        ]
    if column.dynamic is not None:
        test = _dynamic_test(column.dynamic.type, entries, ctx)
    elif column.color is not None:
        c = column.color
        want = None if c.dxf_id is None else ctx.dxf_color(c.dxf_id, c.cell_color)
        test = (lambda e: e.fill == want) if c.cell_color else (lambda e: e.font == want)
    elif column.custom:
        tests = [_custom_test(f.operator, f.value or "", ctx) for f in column.custom]
        both = column.custom_and

        def test(e: Entry) -> bool:
            results = [t(e) for t in tests]
            return all(results) if both else any(results)

    elif column.values or column.blank or column.date_groups:
        wanted = {v.casefold() for v in column.values}
        groups = [_date_group_test(g, ctx) for g in column.date_groups]

        def test(e: Entry) -> bool:
            if e.text == "":
                return column.blank
            if groups and e.date and _number(e.value):
                return any(g(e) for g in groups)
            return e.text.casefold() in wanted

    else:
        return [True] * len(entries)
    return [bool(test(e)) for e in entries]


def _typed(text: str, ctx: Context) -> str:
    """A comparison's text as the filter's box reads it in the viewer's region.

    A number or a date is saved in the file's own form (capture ``region_edits``: ``2,5`` typed
    under Germany's settings is ``2.5``, a date its serial). In en-US the text is :func:`_stored`'s.
    """
    if ctx.viewer.usual or not text or _WILD.search(text):
        return text
    found = _value(text, ctx.viewer, ctx)
    if found is None:
        return text
    return str(int(found)) if found.is_integer() else repr(found)


def _shown_general(value: str | float | bool, viewer: Viewer) -> str:
    """A value as a cell shows it, which a list of values and "equals" are saved as."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return _general(value)
    return xlformat.format_value(value, "General", **viewer.options)


def _general(value: str | float | bool) -> str:
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        return xlformat.format_value(value, "General")
    return value


def _conditions(c: filters.Compare, ctx: Context) -> list[tuple[str, str]]:
    """The comparisons as the dialog writes them: an operator of the file and its value."""
    out = []
    for op, value in ((c.op, c.value), (c.op2, c.value2)):
        if op is None:
            continue
        if value is None:
            raise ValueError(f"{op!r} needs a value")
        if op != "equal" and op in _OPS:
            text = _typed(value, ctx) if isinstance(value, str) else _general(value)
        else:
            text = _shown_general(value, ctx.viewer)
        if op in _OPS:
            out.append((_OPS[op], text))
        elif op == "begins_with":
            out.append(("equal", text + "*"))
        elif op == "ends_with":
            out.append(("equal", "*" + text))
        elif op == "contains":
            out.append(("equal", "*" + text + "*"))
        elif op == "not_contains":
            out.append(("notEqual", "*" + text + "*"))
        else:
            raise ValueError(f"not a comparison: {op!r}")
    return out


def _stored(op: str, value: str, ctx: Context) -> str:
    """A comparison's value as Excel saves it.

    A date typed as text becomes its serial (capture ``autofilter_match``, case
    ``g_gt_datestr``: ``3/1/2025`` is saved as ``45717``); a value of nothing for "does not
    equal" is one space (case ``o_nonblank``).
    """
    if op == "notEqual" and value == "":
        return " "
    if not ctx.viewer.usual or _WILD.search(value) or not re.search(r"[/:-]", value):
        return value
    quoted = '"' + value.replace('"', '""') + '"'
    serial = xlrecalc.evaluate(
        f"=DATEVALUE({quoted})+TIMEVALUE({quoted})",
        **ctx.viewer.options,
        date1904=ctx.date1904,
        now=ctx.now,
    )
    if not _number(serial):
        serial = xlrecalc.evaluate(
            f"=DATEVALUE({quoted})", **ctx.viewer.options, date1904=ctx.date1904, now=ctx.now
        )
    if not _number(serial):
        return value
    return str(int(serial)) if float(serial).is_integer() else repr(float(serial))


def _sorted_values(values: Sequence[str], viewer: Viewer) -> tuple[str, ...]:
    """A values list in Excel's order: as texts, without case (capture ``autofilter_match``)."""
    return tuple(
        sorted(dict.fromkeys(values), key=lambda v: (xlrecalc.sort_key(v, **viewer.options), v))
    )


def record(
    column_id: int,
    criterion: filters.Criterion,
    entries: Sequence[Entry],
    ctx: Context,
    color: Callable[[Any], str],
) -> tuple[xlio.FilterColumn, xlio.DifferentialFormat | None]:
    """The column's record for ``criterion`` as Excel writes it, and a color filter's format.

    ``color`` gives a criterion's color as ``RRGGBB``.
    """
    fc = xlio.FilterColumn
    if isinstance(criterion, filters.Values):
        # Excel saves the years descending, each year's whole-year group first, then its
        # months and days ascending (captures autofilter_match v_dates, autofilter_more
        # v_dates_mixed)
        groups = tuple(
            xlio.DateGroup(
                "day" if g.day else "month" if g.month else "year", g.year, g.month, g.day
            )
            for g in sorted(
                dict.fromkeys(criterion.dates),
                key=lambda g: (-g.year, g.month or 0, g.day or 0),
            )
        )
        values = _sorted_values(
            [_shown_general(v, ctx.viewer) for v in criterion.values], ctx.viewer
        )
        return fc(column_id, values=values, blank=criterion.blanks, date_groups=groups), None
    if isinstance(criterion, filters.Compare):
        if criterion.join not in ("and", "or"):
            raise ValueError(f"join must be 'and' or 'or': {criterion.join!r}")
        conditions = _conditions(criterion, ctx)
        both = criterion.join == "and" and len(conditions) == 2
        plain = [_unescape(v) for op, v in conditions if op == "equal" and not _WILD.search(v)]
        if len(plain) == len(conditions) and not both:
            blank = "" in plain
            values = _sorted_values([v for v in plain if v != ""], ctx.viewer)
            return fc(column_id, values=values, blank=blank), None
        custom = tuple(
            xlio.CustomFilter(op, _stored(op, v, ctx))  # type: ignore[arg-type]
            for op, v in conditions
        )
        return fc(column_id, custom=custom, custom_and=both), None
    if isinstance(criterion, filters.Top):
        if has_error(entries):
            raise UnsupportedError(
                "filter.error_column",
                "Top 10 on a column holding an error: Excel for Windows refuses it",
            )
        if criterion.count <= 0 or (criterion.percent and criterion.count > 100):
            raise ValueError(f"not a count Top 10 takes: {criterion.count!r}")
        threshold = top_threshold(criterion, entries)
        top10 = xlio.Top10(
            not criterion.bottom, criterion.percent, float(criterion.count), threshold
        )
        return fc(column_id, top10=top10), None
    if isinstance(criterion, (filters.AboveAverage, filters.BelowAverage)):
        kind = "aboveAverage" if isinstance(criterion, filters.AboveAverage) else "belowAverage"
        return fc(column_id, dynamic=xlio.DynamicFilter(kind, mean(entries))), None
    if isinstance(criterion, filters.DateDynamic):
        kind = _dynamic_type(criterion.period)
        bounds = period_bounds(kind, ctx.now.date())
        if bounds is None:
            return fc(column_id, dynamic=xlio.DynamicFilter(kind)), None
        low, high = (_to_serial(b, ctx.date1904) for b in bounds)
        return fc(column_id, dynamic=xlio.DynamicFilter(kind, low, high)), None
    if isinstance(criterion, (filters.CellColor, filters.FontColor)):
        cell = isinstance(criterion, filters.CellColor)
        if criterion.color is None:
            return fc(column_id, color=xlio.ColorFilter(None, cell_color=cell)), None
        rgb = "FF" + color(criterion.color)
        back = rgb if cell else "FF" + WHITE  # cell color: the color in both slots (F1)
        dxf = xlio.DifferentialFormat(
            fill=xlio.PatternFill("solid", xlio.Color(rgb=rgb), xlio.Color(rgb=back))
        )
        return fc(column_id, color=xlio.ColorFilter(None, cell_color=cell)), dxf
    if isinstance(criterion, filters.Icon):
        raise UnsupportedError("filter.icon", "a filter by cell icon is not evaluated yet")
    raise TypeError(f"not a filter criterion: {criterion!r}")


def _dynamic_type(period: str) -> str:
    if period in _MONTHS:
        return f"M{_MONTHS.index(period) + 1}"
    if re.fullmatch(r"q[1-4]", period):
        return period.upper()
    first, *rest = period.split("_")
    kind = first + "".join(part.title() for part in rest)
    if (
        kind not in ("today", "yesterday", "tomorrow")
        and period_bounds(kind, dt.date.today()) is None
    ):
        raise ValueError(f"not a date period: {period!r}")
    return "yearToDate" if kind == "yearToDate" else kind


def tinted(rgb: str, tint: float) -> str:
    """``RRGGBB`` lightened or darkened by a theme color's tint, as Excel computes it."""
    r, g, b = (int(rgb[i : i + 2], 16) / 255 for i in (0, 2, 4))
    h, lum, s = colorsys.rgb_to_hls(r, g, b)
    lum = lum * (1 + tint) if tint < 0 else lum * (1 - tint) + tint
    return "".join(f"{round(x * 255):02X}" for x in colorsys.hls_to_rgb(h, lum, s))


def rgb_of(
    color: ReadColor | xlio.Color | None,
    theme: xlio.ColorScheme | None,
    palette: Sequence[str | None] | None,
    *,
    font: bool,
) -> str | None:
    """A color as Excel compares it in a color filter: ``RRGGBB``, or ``None`` for automatic.

    Theme and indexed colors are resolved through the workbook's theme and palette (capture
    ``autofilter_match``, group ``theme``); a font of theme color 1 (the dark text color, as
    the Normal style's) and indexed 64 (the system's text color) are automatic.
    """
    if color is None or color == "automatic":
        return None
    if isinstance(color, xlio.Color):
        if color.auto:
            return None
        if color.theme is not None:
            color = ThemeColor(color.theme, color.tint)
        elif color.indexed is not None:
            color = IndexedColor(color.indexed)
        elif color.rgb:
            return color.rgb[-6:].upper()
        else:
            return None
    if isinstance(color, ThemeColor):
        if font and color.index == 1 and color.tint == 0:
            return None
        scheme = theme.by_index(color.index) if theme is not None else None
        if scheme is None or scheme.rgb is None:
            raise UnsupportedError(
                "filter.theme_color", f"theme color {color.index}: the workbook's theme lacks it"
            )
        return tinted(scheme.rgb, color.tint) if color.tint else scheme.rgb
    if isinstance(color, IndexedColor):
        if color.index == 64 and font:
            return None
        if palette and color.index < len(palette) and palette[color.index]:
            return str(palette[color.index])[-6:].upper()
        default = _indexed(color.index)
        if default is None:
            raise UnsupportedError("filter.theme_color", f"indexed color {color.index}")
        return default
    return str(color).lstrip("#").upper()[-6:]


_BASIC = ("000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF")


def _indexed(index: int) -> str | None:
    """The default palette's color ``index`` (0-7 the basic eight, 8-63 Color1-Color56)."""
    if 0 <= index < 8:
        return _BASIC[index]
    if 8 <= index < 64:
        return str(xlformat.DEFAULT_PALETTE[f"Color{index - 7}"]).upper()
    if index == 65:
        return WHITE
    return None
