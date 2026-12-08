"""Values and format changes as the caller gives them, as xlio writes them (private)."""

from __future__ import annotations

import datetime as dt
import math
from collections.abc import Mapping
from typing import Literal

import xlio
import xlio.edit
import xlrecalc

from xlcraft._refs import CellValue
from xlcraft._styles import (
    Alignment,
    Border,
    Color,
    Fill,
    Font,
    Protection,
    Side,
    ThemeColor,
    file_spelling,
)

__all__ = ["DATE_FORMATS", "change", "file_value"]

# The number format Excel gives a date or time entered into a General cell: m/d/yyyy (14) for a
# date, h:mm (20) for a time without seconds, h:mm:ss (21) with them, m/d/yyyy h:mm (22) for a
# date and time (captures entry, Excel for Mac, and windows/typing_keys and typing_script, Excel for
# Windows: the same on both).
DATE_FORMATS = {"date": 14, "time": 20, "time_seconds": 21, "datetime": 22}
_EPOCH_1900 = dt.datetime(1899, 12, 30)
_EPOCH_1904 = dt.datetime(1904, 1, 1)
ColorSpec = str | xlio.Color
SideSpec = str | tuple[str, ColorSpec | None]


def _serial(moment: dt.datetime, date1904: bool) -> float:
    epoch = _EPOCH_1904 if date1904 else _EPOCH_1900
    delta = moment - epoch
    days = delta.days + delta.seconds / 86_400 + delta.microseconds / 86_400_000_000
    # serial 60 is 1900-02-29, a day the 1900 date system counts though it never was
    if not date1904 and days < 61:
        days -= 1
    return days


def file_value(value: CellValue, *, date1904: bool) -> tuple[xlio.CellValue | None, int | None]:
    """The value written for ``value``, and the format a date or time gets in a General cell.

    The format is a built-in format's id, as Excel writes it (it follows the viewer's locale);
    ``None`` for any other value.

    Raises:
        TypeError: Not a value a cell can hold.
        ValueError: A number Excel does not hold (not finite), a text over 32,767 characters, a
            date before Excel's first.
    """
    if value is None or isinstance(value, bool | str):
        if isinstance(value, str) and len(value) > 32_767:
            raise ValueError("a cell holds at most 32,767 characters")
        return value, None
    if isinstance(value, int | float):
        number = float(value)
        if not math.isfinite(number):
            raise ValueError(f"a cell holds only finite numbers: {value!r}")
        return number, None
    if isinstance(value, xlrecalc.ErrorValue):
        return xlio.ErrorCode(value.text, value.error_type), None
    if isinstance(value, dt.datetime):
        if value.tzinfo is not None:
            raise ValueError("a cell holds no time zone: give a naive datetime")
        return _checked(_serial(value, date1904)), 22 if value.time() != dt.time() else 14
    if isinstance(value, dt.date):
        return _checked(_serial(dt.datetime.combine(value, dt.time()), date1904)), 14
    if isinstance(value, dt.time):
        if value.tzinfo is not None:
            raise ValueError("a cell holds no time zone: give a naive time")
        seconds = value.hour * 3600 + value.minute * 60 + value.second + value.microsecond / 1e6
        return seconds / 86_400, 21 if value.second or value.microsecond else 20
    raise TypeError(f"not a value a cell holds: {type(value).__name__}")


def _checked(serial: float) -> float:
    if serial < 0:
        raise ValueError("a date before Excel's first date (1900-01-01, or 1904-01-01)")
    return serial


def _color(color: Color | None) -> ColorSpec | None:
    if color is None or isinstance(color, str):
        return color
    if isinstance(color, ThemeColor):
        return xlio.Color(theme=color.index, tint=color.tint)
    raise TypeError(f"not a color: {color!r}")


def _spelled(kind: str, value: str | None) -> str | None:
    return None if value is None else file_spelling(kind, value)


def _side(side: str | Side | None) -> SideSpec | None:
    if side is None:
        return None
    if isinstance(side, str):
        return file_spelling("border style", side)
    return (file_spelling("border style", side.style), _color(side.color))


def change(
    *,
    font: Font | None = None,
    fill: Color | Fill | Literal["none"] | None = None,
    border: Border | None = None,
    alignment: Alignment | None = None,
    protection: Protection | None = None,
    number_format: str | int | None = None,
    sides: Mapping[str, str | Side] | None = None,
) -> xlio.edit.Change:
    """The change xlio makes for the format change described.

    ``sides`` replaces ``border``'s sides, for the edge of a range ``Border.outline`` draws.
    """
    fields: dict[str, object] = {"number_format": number_format}
    if font is not None:
        fields |= {
            "font_name": font.name, "size": font.size, "bold": font.bold, "italic": font.italic,
            "underline": _spelled("underline", font.underline), "strike": font.strike,
            "color": _color(font.color), "vert_align": font.vert_align,
        }  # fmt: skip
    if fill == "none":
        fields["fill_pattern"] = "none"
    elif isinstance(fill, Fill):
        fields |= {
            "fill": _color(fill.color), "fill_background": _color(fill.background),
            "fill_pattern": _spelled("pattern", fill.pattern),
        }  # fmt: skip
    elif fill is not None:
        fields["fill"] = _color(fill)
    if border is not None:
        given = {
            name: getattr(border, name)
            for name in ("left", "right", "top", "bottom", "diagonal")
            if getattr(border, name) is not None
        }
        if sides is not None:
            given |= dict(sides)
        if given:
            fields["borders"] = {name: _side(side) for name, side in given.items()}
        fields |= {"diagonal_up": border.diagonal_up, "diagonal_down": border.diagonal_down}
    if alignment is not None:
        fields |= {
            "horizontal": _spelled("horizontal", alignment.horizontal),
            "vertical": alignment.vertical,
            "wrap": alignment.wrap_text,
            "shrink": alignment.shrink_to_fit,
            "indent": alignment.indent,
            "rotation": alignment.text_rotation,
        }
    if protection is not None:
        fields |= {"locked": protection.locked, "hidden": protection.hidden}
    return xlio.edit.Change(**{k: v for k, v in fields.items() if v is not None})  # type: ignore[arg-type]
