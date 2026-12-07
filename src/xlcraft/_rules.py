"""Conditional format and validation rules: xlcraft's classes in xlio's types, as Excel writes."""

from __future__ import annotations

import dataclasses
import datetime as dt
import math
import re
from collections.abc import Callable
from typing import TYPE_CHECKING, cast

import xlio
import xlio.edit
import xlrecalc

from xlcraft import dv
from xlcraft._convert import file_value

if TYPE_CHECKING:
    from xlio import CfType

_OPERATORS = {
    "between": "between",
    "not_between": "notBetween",
    "equal": "equal",
    "not_equal": "notEqual",
    "greater_than": "greaterThan",
    "less_than": "lessThan",
    "greater_than_or_equal": "greaterThanOrEqual",
    "less_than_or_equal": "lessThanOrEqual",
}
_TWO = ("between", "not_between")
_DV_TYPES: dict[type[dv.Rule], str] = {
    dv.WholeNumber: "whole",
    dv.Decimal: "decimal",
    dv.List: "list",
    dv.Date: "date",
    dv.Time: "time",
    dv.TextLength: "textLength",
    dv.Custom: "custom",
}
_STRING = re.compile(r'"(?:[^"]|"")*"')


def formula(text: str, what: str) -> str:
    """A formula as typed into a dialog (``"=A1>0"``), in file form without ``=``."""
    if not isinstance(text, str) or not text.startswith("=") or len(text) < 2:
        raise ValueError(f"{what} is a formula as typed, with its leading '=': {text!r}")
    return xlrecalc.file_formula(text, dynamic=False)


def other_sheet(file_text: str) -> bool:
    """Whether a formula names a place on a sheet (``Sheet2!A1``), outside its texts."""
    return "!" in _STRING.sub("", file_text)


def _excel_number(number: float) -> str:
    """A number as Excel writes it in a rule's formula, to 15 significant digits.

    A time's 17:00 is ``0.708333333333333`` (capture ``cf_dv_dialogs``).
    """
    if number == int(number) and abs(number) < 1e15:
        return str(int(number))
    return format(float(number), ".15g")


def _bound(value: object, rule: dv.Rule, *, date1904: bool) -> str:
    """A bound in file form: a formula's text, or the number a value is stored as."""
    if isinstance(value, str):
        return formula(value, "a bound given as text")
    if isinstance(value, bool) or not isinstance(value, int | float | dt.date | dt.time):
        raise ValueError(f"a bound is a number, a date or time, or a formula: {value!r}")
    if isinstance(value, dt.time):
        if not isinstance(rule, dv.Time):
            raise ValueError(f"a time bounds a dv.Time rule only: {value!r}")
        seconds = value.hour * 3600 + value.minute * 60 + value.second + value.microsecond / 1e6
        number: float = seconds / 86400
    elif isinstance(value, dt.date):
        if not isinstance(rule, dv.Date):
            raise ValueError(f"a date bounds a dv.Date rule only: {value!r}")
        stored, _ = file_value(value, date1904=date1904)
        assert isinstance(stored, float | int)
        number = stored
    else:
        number = value
        if not math.isfinite(number):
            raise ValueError(f"a bound is a finite number: {value!r}")
        if isinstance(rule, dv.WholeNumber | dv.TextLength) and number != int(number):
            raise ValueError(f"a whole number is needed here: {value!r}")
    return _excel_number(number)


def _list(values: object) -> str:
    """A list's values in file form: a quoted text of them, or a formula naming cells."""
    if isinstance(values, str):
        return formula(values, "a list given as text")
    items = list(values)  # type: ignore[call-overload]
    if not items or not all(isinstance(v, str) for v in items):
        raise ValueError(f"a list is one or more texts, or a formula naming cells: {values!r}")
    if any("," in v for v in items):
        raise ValueError("a list's values cannot hold a comma, which separates them")
    text = ",".join(items)
    if len(text) > 255:
        raise ValueError("a list's values, joined by commas, are at most 255 characters")
    return '"' + text.replace('"', '""') + '"'


def _checked_text(text: str | None, what: str, most: int) -> str | None:
    if text is None:
        return None
    if not isinstance(text, str):
        raise TypeError(f"{what} is a str: {text!r}")
    if len(text) > most:
        raise ValueError(f"{what} is at most {most} characters")
    return text


def validation(rule: dv.Rule, *, date1904: bool) -> xlio.DataValidation:
    """``rule`` as xlio writes it."""
    kind = _DV_TYPES.get(type(rule))
    if kind is None:
        raise TypeError(f"a validation rule is one of xlcraft.dv's: {rule!r}")
    if rule.error_style not in ("stop", "warning", "information"):
        raise ValueError(f"not an error style: {rule.error_style!r}")
    operator = None
    second = None
    if isinstance(rule, dv.List):
        first = _list(rule.values)
    elif isinstance(rule, dv.Custom):
        first = formula(rule.formula, "a custom rule's formula")
    else:
        assert isinstance(rule, dv.WholeNumber | dv.Decimal | dv.Date | dv.Time | dv.TextLength)
        if rule.operator not in _OPERATORS:
            raise ValueError(f"not an operator: {rule.operator!r}")
        if (rule.value2 is not None) != (rule.operator in _TWO):
            raise ValueError(
                f"{rule.operator!r} takes {'two values' if rule.operator in _TWO else 'one value'}"
            )
        operator = _OPERATORS[rule.operator]
        first = _bound(rule.value, rule, date1904=date1904)
        second = None if rule.value2 is None else _bound(rule.value2, rule, date1904=date1904)
    return xlio.DataValidation(
        type=kind,  # type: ignore[arg-type]
        operator=operator,  # type: ignore[arg-type]
        formula1=first,
        formula2=second,
        allow_blank=bool(rule.allow_blank),
        show_drop_down=isinstance(rule, dv.List) and not rule.in_cell_dropdown,
        show_input_message=bool(rule.show_input),
        show_error_message=bool(rule.show_error),
        error_style=rule.error_style,
        prompt_title=_checked_text(rule.input_title, "an input title", 32),
        prompt=_checked_text(rule.input_message, "an input message", 255),
        error_title=_checked_text(rule.error_title, "an error title", 32),
        error=_checked_text(rule.error_message, "an error message", 225),
        extension=any(other_sheet(f) for f in (first, second) if f is not None),
    )


# Conditional formats ----------------------------------------------------------------------------

# The formulas Excel writes for each kind of rule, ``{c}`` the range's top-left cell, relative, and
# ``{t}`` a text in a formula's quotes (captures cf_dv_dialogs and cf_formulas, Windows).
_PERIODS = {
    "today": ("today", "FLOOR({c},1)=TODAY()"),
    "yesterday": ("yesterday", "FLOOR({c},1)=TODAY()-1"),
    "tomorrow": ("tomorrow", "FLOOR({c},1)=TODAY()+1"),
    "last_7_days": ("last7Days", "AND(TODAY()-FLOOR({c},1)<=6,FLOOR({c},1)<=TODAY())"),
    "this_week": (
        "thisWeek",
        "AND(TODAY()-ROUNDDOWN({c},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN({c},0)-TODAY()<=7-WEEKDAY(TODAY()))",
    ),
    "last_week": (
        "lastWeek",
        "AND(TODAY()-ROUNDDOWN({c},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN({c},0)<(WEEKDAY(TODAY())+7))",
    ),
    "next_week": (
        "nextWeek",
        "AND(ROUNDDOWN({c},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN({c},0)-TODAY()<(15-WEEKDAY(TODAY())))",
    ),
    "last_month": (
        "lastMonth",
        "AND(MONTH({c})=MONTH(EDATE(TODAY(),0-1)),YEAR({c})=YEAR(EDATE(TODAY(),0-1)))",
    ),
    "this_month": ("thisMonth", "AND(MONTH({c})=MONTH(TODAY()),YEAR({c})=YEAR(TODAY()))"),
    "next_month": (
        "nextMonth",
        "AND(MONTH({c})=MONTH(EDATE(TODAY(),0+1)),YEAR({c})=YEAR(EDATE(TODAY(),0+1)))",
    ),
}
_TEXTS = {
    "contains": ("containsText", "containsText", 'NOT(ISERROR(SEARCH("{t}",{c})))'),
    "not_contains": ("notContainsText", "notContains", 'ISERROR(SEARCH("{t}",{c}))'),
    "begins_with": ("beginsWith", "beginsWith", 'LEFT({c},LEN("{t}"))="{t}"'),
    "ends_with": ("endsWith", "endsWith", 'RIGHT({c},LEN("{t}"))="{t}"'),
}
_KINDS = {
    "Blanks": ("containsBlanks", "LEN(TRIM({c}))=0"),
    "NoBlanks": ("notContainsBlanks", "LEN(TRIM({c}))>0"),
    "Errors": ("containsErrors", "ISERROR({c})"),
    "NoErrors": ("notContainsErrors", "NOT(ISERROR({c}))"),
}
_STOP_TYPES = {
    "min": "min", "max": "max", "number": "num", "percent": "percent",
    "percentile": "percentile", "formula": "formula",
}  # fmt: skip
# Excel's icon sets of the base schema, in snake case (an Excel 2010 set alone is not written yet).
_ICON_SETS = {
    "3_arrows": "3Arrows", "3_arrows_gray": "3ArrowsGray", "3_flags": "3Flags",
    "3_traffic_lights_1": "3TrafficLights1", "3_traffic_lights_2": "3TrafficLights2",
    "3_signs": "3Signs", "3_symbols": "3Symbols", "3_symbols_2": "3Symbols2",
    "4_arrows": "4Arrows", "4_arrows_gray": "4ArrowsGray", "4_red_to_black": "4RedToBlack",
    "4_rating": "4Rating", "4_traffic_lights": "4TrafficLights", "5_arrows": "5Arrows",
    "5_arrows_gray": "5ArrowsGray", "5_rating": "5Rating", "5_quarters": "5Quarters",
}  # fmt: skip


def _color_of(color: object) -> xlio.Color:
    from xlcraft._styles import ThemeColor

    if isinstance(color, ThemeColor):
        return xlio.Color(theme=color.index, tint=color.tint)
    if isinstance(color, str) and re.fullmatch(r"#[0-9A-Fa-f]{6}", color):
        return xlio.Color(rgb="FF" + color[1:].upper())
    raise ValueError(f"a color is '#RRGGBB' or a ThemeColor: {color!r}")


def _number(value: object, what: str, *, date1904: bool) -> str:
    """A rule's value in file form: a number as Excel writes it, or a formula's text."""
    if isinstance(value, str):
        return formula(value, what)
    if isinstance(value, dt.date | dt.time):
        if isinstance(value, dt.time):
            seconds = value.hour * 3600 + value.minute * 60 + value.second
            number: float = (seconds + value.microsecond / 1e6) / 86400
        else:
            stored, _ = file_value(value, date1904=date1904)
            assert isinstance(stored, float | int)
            number = stored
    elif isinstance(value, bool) or not isinstance(value, int | float) or not math.isfinite(value):
        raise ValueError(f"{what} is a number, a date or time, or a formula: {value!r}")
    else:
        number = value
    return _excel_number(number)


def _cfvo(stop: object, *, date1904: bool) -> xlio.Cfvo:
    from xlcraft import cf

    if not isinstance(stop, cf.Stop) or stop.kind not in _STOP_TYPES:
        raise ValueError(f"a point is a cf.Stop of a known kind: {stop!r}")
    if (stop.value is None) != (stop.kind in ("min", "max")):
        raise ValueError(
            f"a {stop.kind!r} point takes {'no value' if stop.value is None else 'a value'}"
        )
    value = (
        None if stop.value is None else _number(stop.value, "a point's value", date1904=date1904)
    )
    return xlio.Cfvo(_STOP_TYPES[stop.kind], value)  # type: ignore[arg-type]


# The colors of the dialog's color scales, by platform (captures cf_dv_dialogs, both platforms):
# a 3-Color Scale on the Mac keeps the 2-Color Scale's ends.
_SCALE_COLORS = {
    ("windows", 2): ("#FF7128", "#FFEF9C"),
    ("mac", 2): ("#FF7128", "#FFEF9C"),
    ("windows", 3): ("#F8696B", "#FFEB84", "#63BE7B"),
    ("mac", 3): ("#FF7128", "#FFEB84", "#FFEF9C"),
}


def conditional(
    rule: object,
    top_left: str,
    *,
    date1904: bool,
    platform: str = "windows",
    differential: Callable[[xlio.edit.Change], xlio.DifferentialFormat] | None = None,
) -> xlio.Rule:
    """``rule`` (one of :mod:`xlcraft.cf`'s) as xlio writes it, its formulas read from ``top_left``.

    A rule that formats cells takes its format through ``differential`` (xlio's
    ``Styles.differential``): the one given, or on the Mac, given none, the dialog's first,
    Light Red Fill with Dark Red Text (capture ``cf_dv_dialogs_mac``); on Windows, none.
    """
    made = _conditional(rule, top_left, date1904=date1904, platform=platform)
    from xlcraft import cf
    from xlcraft._convert import change
    from xlcraft._styles import Font

    if not isinstance(rule, cf.Rule):
        return made
    parts = (rule.font, rule.fill, rule.border, rule.number_format)
    if any(x is not None for x in parts):
        wanted = change(font=rule.font, fill=rule.fill, border=rule.border,
                        number_format=rule.number_format)  # fmt: skip
    elif platform == "mac":
        wanted = change(font=Font(color="#9C0006"), fill="#FFC7CE")
    else:
        return made
    if differential is None:
        raise ValueError("a rule's format needs the workbook's styles")
    return dataclasses.replace(made, dxf=differential(wanted))


def _conditional(
    rule: object, top_left: str, *, date1904: bool, platform: str = "windows"
) -> xlio.Rule:
    """The rule without its format."""
    from xlcraft import cf

    def cell(template: str, text: str = "") -> tuple[str, ...]:
        return (template.format(c=top_left, t=text.replace('"', '""')),)

    if isinstance(rule, cf.Rule):
        stop = bool(rule.stop_if_true)
    if isinstance(rule, cf.CellIs):
        if rule.operator not in _OPERATORS:
            raise ValueError(f"not an operator: {rule.operator!r}")
        if (rule.value2 is not None) != (rule.operator in _TWO):
            raise ValueError(
                f"{rule.operator!r} takes {'two values' if rule.operator in _TWO else 'one value'}"
            )
        values = [rule.value] + ([rule.value2] if rule.value2 is not None else [])
        formulas = tuple(_number(v, "a rule's value", date1904=date1904) for v in values)
        return xlio.Rule(
            "cellIs", operator=_OPERATORS[rule.operator], formulas=formulas, stop_if_true=stop
        )
    if isinstance(rule, cf.Formula):
        return xlio.Rule(
            "expression", formulas=(formula(rule.formula, "a rule's formula"),), stop_if_true=stop
        )
    if isinstance(rule, cf.Text):
        if rule.operator not in _TEXTS or not isinstance(rule.text, str) or not rule.text:
            raise ValueError(f"a text rule takes an operator and a text: {rule!r}")
        kind, operator, template = _TEXTS[rule.operator]
        return xlio.Rule(
            cast("CfType", kind),
            operator=operator,
            text=rule.text,
            formulas=cell(template, rule.text),
            stop_if_true=stop,
        )
    if isinstance(rule, cf.DateOccurring):
        if rule.period not in _PERIODS:
            raise ValueError(f"not a period: {rule.period!r}")
        period, template = _PERIODS[rule.period]
        return xlio.Rule(
            "timePeriod", time_period=period, formulas=cell(template), stop_if_true=stop
        )
    if type(rule).__name__ in _KINDS and isinstance(rule, cf.Rule):
        kind, template = _KINDS[type(rule).__name__]
        return xlio.Rule(cast("CfType", kind), formulas=cell(template), stop_if_true=stop)
    if isinstance(rule, cf.Duplicate | cf.Unique):
        kind = "duplicateValues" if isinstance(rule, cf.Duplicate) else "uniqueValues"
        return xlio.Rule(cast("CfType", kind), stop_if_true=stop)
    if isinstance(rule, cf.Top10):
        if (
            isinstance(rule.rank, bool)
            or not isinstance(rule.rank, int)
            or not 1 <= rule.rank <= (100 if rule.percent else 1000)
        ):
            raise ValueError(f"a rank is 1 to 1000 (to 100 for a percent): {rule.rank!r}")
        return xlio.Rule(
            "top10",
            rank=rule.rank,
            percent=bool(rule.percent),
            bottom=bool(rule.bottom),
            stop_if_true=stop,
        )
    if isinstance(rule, cf.AboveAverage):
        if rule.std_dev is not None and rule.std_dev not in (1, 2, 3):
            raise ValueError(f"standard deviations are 1, 2 or 3: {rule.std_dev!r}")
        return xlio.Rule(
            "aboveAverage", above_average=not rule.below, equal_average=bool(rule.equal),
            std_dev=rule.std_dev, stop_if_true=stop,
        )  # fmt: skip
    if isinstance(rule, cf.ColorScale):
        if not 2 <= len(rule.stops) <= 3:
            raise ValueError("a color scale has two or three points")
        defaults = _SCALE_COLORS[(platform, len(rule.stops))]
        scale = xlio.ColorScale(
            tuple(_cfvo(s, date1904=date1904) for s in rule.stops),
            tuple(_color_of(s.color if s.color is not None else d)
                  for s, d in zip(rule.stops, defaults, strict=True)),
        )  # fmt: skip
        return xlio.Rule("colorScale", color_scale=scale)
    if isinstance(rule, cf.DataBar):
        return _data_bar(rule, date1904=date1904)
    if isinstance(rule, cf.IconSet):
        name = _ICON_SETS.get(rule.style)
        if name is None:
            raise ValueError(f"not an icon set: {rule.style!r}")
        count = int(name[0])
        if rule.stops is None:  # the dialog's: percents in even steps
            cfvos = tuple(xlio.Cfvo("percent", str(round(100 * k / count))) for k in range(count))
        else:
            if len(rule.stops) != count - 1 or any(s.color is not None for s in rule.stops):
                raise ValueError(f"{rule.style} takes {count - 1} thresholds, without colors")
            cfvos = (xlio.Cfvo("percent", "0"), *(_cfvo(s, date1904=date1904) for s in rule.stops))
        icons = xlio.IconSet(
            name, cfvos, show_value=bool(rule.show_value), reverse=bool(rule.reverse)
        )
        return xlio.Rule("iconSet", icon_set=icons)
    raise TypeError(f"a conditional format rule is one of xlcraft.cf's: {rule!r}")


def _data_bar(rule: object, *, date1904: bool) -> xlio.Rule:
    """A data bar: the base rule and its Excel 2010 twin, as the dialog writes them."""
    import uuid

    from xlcraft import cf

    assert isinstance(rule, cf.DataBar)
    if rule.direction not in ("context", "left_to_right", "right_to_left"):
        raise ValueError(f"not a direction: {rule.direction!r}")
    low = rule.min if rule.min is not None else cf.Stop("min")
    high = rule.max if rule.max is not None else cf.Stop("max")
    base = (_cfvo(low, date1904=date1904), _cfvo(high, date1904=date1904))
    # the twin's automatic ends where the base's are the lowest and highest values
    twin = tuple(
        xlio.Cfvo(
            "autoMin" if c.type == "min" else "autoMax" if c.type == "max" else c.type, c.value
        )
        for c in base
    )
    color = _color_of(rule.color)
    rule_id = "{" + str(uuid.uuid4()).upper() + "}"
    x14 = xlio.Rule(
        "dataBar", id=rule_id, extension=False,
        data_bar=xlio.DataBar(
            twin, None, min_length=0, max_length=100, show_value=bool(rule.show_value),
            border=bool(rule.border), gradient=bool(rule.gradient),
            direction={"context": "context", "left_to_right": "leftToRight",
                       "right_to_left": "rightToLeft"}[rule.direction],  # type: ignore[arg-type]
            border_color=color if rule.border else None,
            negative_fill_color=xlio.Color(rgb="FFFF0000"),
            negative_border_color=xlio.Color(rgb="FFFF0000") if rule.border else None,
            axis_color=xlio.Color(rgb="FF000000"),
        ),
    )  # fmt: skip
    bar = xlio.DataBar(base, color, show_value=bool(rule.show_value))
    return xlio.Rule("dataBar", data_bar=bar, id=rule_id, x14=x14)
