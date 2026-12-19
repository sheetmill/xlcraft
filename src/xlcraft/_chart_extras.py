"""Trendlines, error bars and gradient fills of a chart's series (private module).

As Excel writes them (xlio's capture ``chart_additions``, both platforms), through xlio's
``add_trendline``, ``set_trendline``, ``set_error_bars`` and ``set_series``.
"""

from __future__ import annotations

from collections.abc import Callable, Mapping, Sequence
from dataclasses import KW_ONLY, dataclass, replace
from operator import methodcaller
from typing import Any, Literal

import xlio

from xlcraft import _chart_caches
from xlcraft._convert import _color
from xlcraft._errors import UnsupportedError
from xlcraft._refs import PlatformName
from xlcraft._styles import Color, ThemeColor

TrendlineKind = Literal[
    "linear", "exponential", "logarithmic", "polynomial", "power", "moving_average"
]
ErrorBarsKind = Literal["standard_error", "percent", "standard_deviation", "fixed", "custom"]
_TRENDS = {"linear": "linear", "exponential": "exp", "logarithmic": "log", "polynomial": "poly",
           "power": "power", "moving_average": "movingAvg"}  # fmt: skip
_AMOUNTS = {"standard_error": "stdErr", "percent": "percentage", "standard_deviation": "stdDev",
            "fixed": "fixedVal", "custom": "cust"}  # fmt: skip
_DEFAULT_VALUES = {"percent": 5.0, "standard_deviation": 1.0}
FITTED = ("column", "bar", "line", "scatter")  # the kinds whose series take both
EXTRAS = ("trendlines", "error_bars", "x_error_bars", "y_error_bars")
# the theme's colors as ThemeColor numbers them, by a chart's name for each
_SLOTS = {"bg1": 0, "lt1": 0, "tx1": 1, "dk1": 1, "bg2": 2, "lt2": 2, "tx2": 3, "dk2": 3,
          **{f"accent{n}": 3 + n for n in range(1, 7)}, "hlink": 10, "folHlink": 11}  # fmt: skip


@dataclass(frozen=True, slots=True)
class Trendline:
    """A trendline of a chart's series, as the Format Trendline pane sets one.

    Attributes:
        kind: ``"linear"``, ``"exponential"``, ``"logarithmic"``, ``"polynomial"``, ``"power"``
            or ``"moving_average"``.
        order: A polynomial's order, 2 to 6; ``None``: 2, Excel's default.
        period: A moving average's period, 2 to 255; ``None``: 2, Excel's default.
        forward: How many periods it goes on past the data (a scatter chart: in the x axis's
            units); not a moving average's.
        backward: How many it starts before the data, likewise.
        intercept: Where it crosses the value axis (linear, exponential and polynomial);
            ``None``: where the data puts it.
        equation: Its equation shown on the chart; not a moving average's.
        r_squared: Its R-squared value shown, likewise.
        name: Its name in the legend; ``None``: Excel's own (``Linear (Sales)``).
    """

    kind: TrendlineKind = "linear"
    _: KW_ONLY
    order: int | None = None
    period: int | None = None
    forward: float | None = None
    backward: float | None = None
    intercept: float | None = None
    equation: bool = False
    r_squared: bool = False
    name: str | None = None


@dataclass(frozen=True, slots=True)
class ErrorBars:
    """Error bars of a chart's series along one axis, as the Format Error Bars pane sets them.

    Attributes:
        kind: What the amount is: ``"standard_error"``, ``"percent"`` (of each value),
            ``"standard_deviation"``, ``"fixed"`` or ``"custom"``.
        value: The percentage (``None``: 5, Excel's default), the number of standard deviations
            (``None``: 1) or the fixed amount; not for the other kinds.
        direction: ``"both"``, ``"plus"`` (away from zero up the axis alone) or ``"minus"``.
        plus_values: A custom amount upward: a range, on the chart's sheet or with its own, or a
            number for every point.
        minus_values: A custom amount downward, likewise.
        end_cap: Caps at the bars' ends.
    """

    kind: ErrorBarsKind = "standard_error"
    _: KW_ONLY
    value: float | None = None
    direction: Literal["both", "plus", "minus"] = "both"
    plus_values: str | float | None = None
    minus_values: str | float | None = None
    end_cap: bool = True


@dataclass(frozen=True, slots=True)
class Gradient:
    """A linear gradient filling a series of columns or bars.

    Attributes:
        stops: Two to ten colors, spread evenly (``("4F81BD", "FFFFFF")``), or each with its
            place from 0 to 1 (``((0, "FF0000"), (0.3, "FFFF00"), (1, "0000FF"))``).
        angle: Its direction in degrees, clockwise from left to right: 90, the default, goes from
            top to bottom.
    """

    stops: Sequence[Color] | Sequence[tuple[float, Color]]
    _: KW_ONLY
    angle: float = 90


def placed(gradient: Gradient) -> tuple[tuple[float, Color], ...]:
    """A gradient's stops, each with its place."""
    stops: list[Any] = list(gradient.stops)
    if len(stops) < 2:
        raise ValueError("a gradient has two colors or more")
    pairs = [isinstance(s, tuple) for s in stops]
    if any(pairs) != all(pairs):
        raise ValueError("a gradient's stops are colors, or each a place and a color")
    if pairs[0]:
        return tuple((float(p), c) for p, c in stops)
    return tuple((k / (len(stops) - 1), c) for k, c in enumerate(stops))


OTHER = "other"
"""What a view gives for a series' own color that the API has no value for."""


def check_color(color: object, sheet: str | None = None) -> None:
    """Refuse what only a view gives, ``"other"``.

    Raises:
        UnsupportedError: ``chart.feature``.
    """
    if color == OTHER:
        raise UnsupportedError(
            "chart.feature", 'color="other" is what a view gives for a fill xlcraft cannot '
            "describe, not one it can write: leave color out to keep the fill as stored: "
            "nothing was changed", sheet=sheet,
        )  # fmt: skip


def check_colored(kind: str, color: object, sheet: str | None = None) -> None:
    """Refuse a color for a series whose kind no recording shows Excel giving one.

    Raises:
        UnsupportedError: ``chart.feature``.
    """
    check_color(color, sheet)
    if kind in ("column", "bar") or (
        kind in ("line", "scatter") and not isinstance(color, Gradient)
    ):
        return
    what = "a gradient for a line or its markers" if isinstance(color, Gradient) else "the color"
    raise UnsupportedError(
        "chart.feature", f"{what} of a {kind} chart's series: how Excel writes it is not "
        "recorded yet: nothing was changed", sheet=sheet,
    )  # fmt: skip


def fill(color: Color | Gradient | None) -> Any:
    """A series' fill as xlio takes it; ``None``: Excel's automatic one."""
    if isinstance(color, Gradient):
        stops = []
        for place, one in placed(color):
            made = _color(one)
            if made is None:
                raise ValueError("a gradient's stop without a color")
            stops.append((place, made))
        return xlio.edit.ChartGradient(stops, color.angle)
    return _color(color)


def given(one: Any) -> dict[str, Any]:
    """The extras a :class:`xlcraft.ChartSeries` asks for, by argument."""
    return {name: getattr(one, name) for name in EXTRAS if getattr(one, name)}


def checked(kind: str, extras: Mapping[str, Any], *, stacked: bool = False) -> dict[str, Any]:
    """The extras asked of a series of ``kind``, its error bars by axis (``x``, ``y``).

    Raises:
        ValueError: An argument the kind of chart, of trendline or of error bars does not take.
    """
    if not extras:
        return {}
    if kind not in FITTED:
        raise ValueError(f"a {kind} chart's series have no trendlines or error bars")
    if extras.get("x_error_bars") is not None and kind != "scatter":
        raise ValueError(f"x_error_bars are a scatter chart's: a {kind} chart's are y_error_bars")
    if "error_bars" in extras and len(extras.keys() & set(EXTRAS[1:])) > 1:
        raise ValueError("error_bars, or x_error_bars and y_error_bars: not both")
    out: dict[str, Any] = {}
    if "trendlines" in extras:
        out["trendlines"] = tuple(extras["trendlines"] or ())
        if out["trendlines"] and stacked:
            raise ValueError("a stacked chart's series have no trendlines")
        for line in out["trendlines"]:
            _check_trendline(line)
    both = extras.get("error_bars")
    if "error_bars" in extras:  # Excel's menu: a scatter chart's along both its axes
        out |= {"y": both} | ({"x": both} if kind == "scatter" else {})
    out |= {name[0]: extras[name] for name in ("x_error_bars", "y_error_bars") if name in extras}
    if kind != "scatter":
        out.pop("x", None)
    for axis in ("x", "y"):
        if out.get(axis) is not None:
            _check_bars(out[axis])
    return out


def _check_trendline(line: Trendline) -> None:
    if line.kind not in _TRENDS:
        raise ValueError(f"a trendline's kind is one of {', '.join(_TRENDS)}: {line.kind!r}")
    for name, of, top in (("order", "polynomial", 6), ("period", "moving_average", 255)):
        value = getattr(line, name)
        if value is not None and line.kind != of:
            raise ValueError(f"{name} is a {of} trendline's, not a {line.kind} one's")
        if value is not None and not (isinstance(value, int) and 2 <= value <= top):
            raise ValueError(f"a trendline's {name} is from 2 to {top}: {value!r}")
    if line.kind == "moving_average" and (
        line.forward or line.backward or line.equation or line.r_squared
    ):
        raise ValueError("a moving average has no forecast, equation or R-squared value")
    if line.intercept is not None and line.kind not in ("linear", "exponential", "polynomial"):
        raise ValueError(f"a {line.kind} trendline has no intercept to set")
    if (line.forward or 0) < 0 or (line.backward or 0) < 0:
        raise ValueError("a trendline's forecast is not negative")


def _check_bars(bars: ErrorBars) -> None:
    if bars.kind not in _AMOUNTS:
        raise ValueError(f"error bars' kind is one of {', '.join(_AMOUNTS)}: {bars.kind!r}")
    if bars.direction not in ("both", "plus", "minus"):
        raise ValueError(f"error bars' direction is both, plus or minus: {bars.direction!r}")
    amounts = {"plus": bars.plus_values, "minus": bars.minus_values}
    if bars.kind == "custom":
        lacking = [f"{k}_values" for k, v in amounts.items()
                   if v is None and bars.direction in ("both", k)]  # fmt: skip
        if lacking:
            raise ValueError(f"custom error bars without {' and '.join(lacking)}")
    elif any(v is not None for v in amounts.values()):
        raise ValueError("plus_values and minus_values are custom error bars'")
    if bars.value is not None and bars.kind in ("standard_error", "custom"):
        raise ValueError(f"{bars.kind} error bars take no value")
    if bars.value is None and bars.kind == "fixed":
        raise ValueError("fixed error bars without a value")
    if any(isinstance(v, int | float) and v < 0 for v in (bars.value, *amounts.values())):
        raise ValueError("an error amount is not negative")


def calls(
    where: str,
    asked: Mapping[str, Any],
    held: xlio.ChartSeries | None,
    sheet: str,
    snapshot: bytes,
    platform: PlatformName,
) -> list[Callable[[xlio.edit.Chart], object]]:
    """The calls that give the series at ``where`` what :func:`checked` gave.

    ``held``: the series as the file has it; ``None`` for one just added. A trendline the series
    keeps at its place keeps its look, whatever its kind becomes, as in Excel.
    """
    out: list[Callable[[xlio.edit.Chart], object]] = []
    if "trendlines" in asked:
        out += _trendline_calls(where, asked["trendlines"], held)
    for axis, now in zip("xy", error_bars(held), strict=True):
        if axis not in asked:
            continue
        bars = asked[axis]
        if bars is None:
            if now is not None:
                out.append(methodcaller("set_error_bars", where, None, err_dir=axis))
            continue
        amounts = {}
        for side in ("plus", "minus"):
            value = getattr(bars, f"{side}_values")
            if value is not None and bars.direction in ("both", side):
                amounts[side] = _amount(value, sheet, snapshot, platform)
        settings = {
            "err_dir": axis, "err_bar_type": bars.direction, "no_end_cap": not bars.end_cap,
            "val": bars.value, **amounts,
        }  # fmt: skip
        out.append(methodcaller("set_error_bars", where, _AMOUNTS[bars.kind], **settings))
    return out


def _trendline_calls(
    where: str, lines: Sequence[Trendline], held: xlio.ChartSeries | None
) -> list[Callable[[xlio.edit.Chart], object]]:
    out: list[Callable[[xlio.edit.Chart], object]] = []
    stored = held.trendlines if held is not None else ()
    now = trendlines(held)
    for k, line in enumerate(lines):
        kind = _TRENDS[line.kind]
        settings: dict[str, Any] = {"type": kind}
        if line.kind == "polynomial":
            settings["order"] = line.order or 2
        if line.kind == "moving_average":
            settings["period"] = line.period or 2
        else:
            settings |= {"disp_eq": line.equation, "disp_r_sqr": line.r_squared}
            settings |= {"forward": line.forward or 0, "backward": line.backward or 0}
        if k < len(stored):
            if now[k] == _filled(line):
                continue
            settings["name"] = "auto" if line.name is None else line.name
            if line.kind in ("linear", "exponential", "polynomial"):
                settings["intercept"] = "auto" if line.intercept is None else line.intercept
            out.append(methodcaller("set_trendline", stored[k].where, **settings))
        else:
            plain = {a: v for a, v in settings.items() if v not in (0, False)}
            plain |= {"name": line.name, "intercept": line.intercept}
            out.append(methodcaller("add_trendline", where, **plain))
    # from the last: those after one removed move up
    gone = reversed(stored[len(lines) :])
    out += [methodcaller("remove_trendline", g.where) for g in gone]
    return out


def _amount(value: str | float, sheet: str, snapshot: bytes, platform: PlatformName) -> Any:
    """A custom amount as xlio takes it: a number, or a range with its cache."""
    from xlcraft._chart_add import absolute

    if not isinstance(value, str):
        return float(value)
    reference = absolute(value, sheet, snapshot)
    cache = _chart_caches.compute(
        xlio.ChartData("", "numRef"), reference,
        _chart_caches.Cells(snapshot, None, platform), visible_only=True,
    )  # fmt: skip
    return reference, cache if isinstance(cache, xlio.NumCache) else None


def _filled(line: Trendline) -> Trendline:
    """A trendline with Excel's defaults said, as a view gives it."""
    return replace(
        line, order=(line.order or 2) if line.kind == "polynomial" else None,
        period=(line.period or 2) if line.kind == "moving_average" else None,
        forward=line.forward or None, backward=line.backward or None,
    )  # fmt: skip


def trendlines(series: xlio.ChartSeries | None) -> tuple[Trendline, ...]:
    """A series' trendlines as the API names them."""
    kinds: dict[str | None, Any] = {v: k for k, v in _TRENDS.items()}
    return tuple(
        _filled(Trendline(
            kinds.get(t.type, "linear"), order=t.order, period=t.period, forward=t.forward,
            backward=t.backward, intercept=t.intercept, equation=bool(t.disp_eq),
            r_squared=bool(t.disp_r_sqr), name=t.name,
        ))
        for t in (series.trendlines if series is not None else ())
    )  # fmt: skip


def error_bars(series: xlio.ChartSeries | None) -> tuple[ErrorBars | None, ErrorBars | None]:
    """A series' error bars along the x axis and along its value axis."""
    kinds: dict[str | None, Any] = {v: k for k, v in _AMOUNTS.items()}

    def amount(data: xlio.ChartData | None) -> str | float | None:
        if data is None or data.reference is not None:
            return None if data is None else data.reference
        points = data.cache.points if isinstance(data.cache, xlio.NumCache) else ()
        return points[0].value if points else None

    out: dict[str, ErrorBars] = {}
    for b in series.error_bars if series is not None else ():
        kind = kinds.get(b.err_val_type, "fixed")
        direction: Any = b.err_bar_type or "both"
        valued = kind not in ("standard_error", "custom")
        out["x" if b.err_dir == "x" else "y"] = ErrorBars(
            kind, direction=direction, end_cap=not b.no_end_cap,
            value=(b.val if b.val is not None else _DEFAULT_VALUES.get(kind)) if valued else None,
            plus_values=amount(b.plus), minus_values=amount(b.minus),
        )  # fmt: skip
    return out.get("x"), out.get("y")


_LINED = ("lineChart", "scatterChart", "radarChart", "stockChart")  # series drawn as lines


def color_of(series: xlio.ChartSeries, group: str) -> Color | Gradient | str | None:
    """A series' own color: one, a linear gradient, or ``"other"`` (:data:`OTHER`).

    ``None``: it has none, so Excel's automatic color. ``group``: its chart group's type. Of a
    series drawn as a line, the color is that of each element the automatic one covers (xlio's
    capture ``chart_series_color``): its line where it draws one, and its markers' fill and border
    where it shows them; ``"other"`` where they are not in one color.
    """
    if group not in _LINED:
        return _painted(series.fill)
    held: list[xlio.DrawingFill | xlio.DrawingLine | None] = []
    if series.line is None or series.line.fill != "noFill":
        held.append(series.line)
    marker = series.marker
    if marker is not None and marker.symbol != "none":
        held += [marker.fill, marker.line]
    if not held:
        return OTHER  # it shows nothing: no color describes it
    colors = [_drawn(h) if isinstance(h, xlio.DrawingLine) else _painted(h) for h in held]
    return colors[0] if all(c == colors[0] for c in colors) else OTHER


def _plain(color: xlio.DrawingColor | None) -> Color | None:
    """A color the API has a value for: an RGB or a theme color, unchanged."""
    if color is None or color.modifiers or color.value is None:
        return None
    if color.kind == "srgbClr":
        return color.value.upper()
    slot = _SLOTS.get(color.value) if color.kind == "schemeClr" else None
    return None if slot is None else ThemeColor(slot)


def _drawn(line: xlio.DrawingLine) -> Color | str | None:
    if line.fill is None:
        return None
    return (_plain(line.color) if line.fill == "solidFill" else None) or OTHER


def _painted(fill: xlio.DrawingFill | None) -> Color | Gradient | str | None:
    if fill is None:
        return None
    if fill.kind == "solidFill":
        return _plain(fill.color) or OTHER
    if fill.kind != "gradFill" or fill.path is not None:
        return OTHER
    stops = []
    for stop in fill.stops:
        color = _plain(stop.color)
        if color is None or stop.position is None:
            return OTHER
        stops.append((stop.position, color))
    return Gradient(tuple(stops), angle=fill.angle or 0) if len(stops) > 1 else OTHER
