"""A cell's format as it reads, every part resolved and spelled in snake case (private module).

These are read types: every field holds the value the cell has (``bold=False``), where the
change types (:class:`xlcraft.Font` and the rest) hold ``None`` for "leave it". They wrap xlio's
``CellFormat``, which keeps the file's spellings.
"""

from __future__ import annotations

from dataclasses import dataclass

import xlformat
import xlio

from xlcraft._refs import PlatformName
from xlcraft._styles import ThemeColor

__all__ = [
    "IndexedColor",
    "ResolvedAlignment",
    "ResolvedBorder",
    "ResolvedFill",
    "ResolvedFont",
    "ResolvedFormat",
    "ResolvedProtection",
    "ResolvedSide",
    "resolved",
]


@dataclass(frozen=True, slots=True)
class IndexedColor:
    """A color of the workbook's indexed palette (a file's legacy color numbers)."""

    index: int


ReadColor = str | ThemeColor | IndexedColor
"""``"#RRGGBB"``, a :class:`ThemeColor`, an :class:`IndexedColor`, or ``"automatic"``."""


@dataclass(frozen=True, slots=True)
class ResolvedFont:
    name: str
    size: float
    bold: bool
    italic: bool
    underline: str
    strike: bool
    color: ReadColor
    vert_align: str


@dataclass(frozen=True, slots=True)
class ResolvedFill:
    """A fill: ``pattern`` ``"none"`` for none, ``"gradient"`` for a gradient.

    A gradient's first and last stops' colors are its ``color`` and ``background``.
    """

    pattern: str
    color: ReadColor
    background: ReadColor


@dataclass(frozen=True, slots=True)
class ResolvedSide:
    style: str
    color: ReadColor


@dataclass(frozen=True, slots=True)
class ResolvedBorder:
    left: ResolvedSide
    right: ResolvedSide
    top: ResolvedSide
    bottom: ResolvedSide
    diagonal: ResolvedSide
    diagonal_up: bool
    diagonal_down: bool


@dataclass(frozen=True, slots=True)
class ResolvedAlignment:
    """``text_rotation`` from -90 to 90 degrees, or 255 for text stacked downwards."""

    horizontal: str
    vertical: str
    wrap_text: bool
    shrink_to_fit: bool
    indent: int
    text_rotation: int


@dataclass(frozen=True, slots=True)
class ResolvedProtection:
    locked: bool
    hidden: bool


@dataclass(frozen=True, slots=True)
class ResolvedFormat:
    """A cell's whole format, as it reads.

    ``number_format`` is the format's code, a built-in one's as Excel shows it on the
    workbook's platform; ``number_format_id`` its id (164 and up for the workbook's own).
    ``quote_prefix``: the cell's text was entered after an apostrophe.
    """

    number_format: str
    number_format_id: int
    font: ResolvedFont
    fill: ResolvedFill
    border: ResolvedBorder
    alignment: ResolvedAlignment
    protection: ResolvedProtection
    quote_prefix: bool


def snake(value: str) -> str:
    """A file's camel-case value in snake case (``"singleAccounting"``: ``single_accounting``)."""
    return "".join("_" + ch.lower() if ch.isupper() else ch for ch in value)


def _color(color: xlio.Color | None) -> ReadColor:
    if color is None or color.auto:
        return "automatic"
    if color.theme is not None:
        return ThemeColor(color.theme, color.tint)
    if color.indexed is not None:
        return IndexedColor(color.indexed)
    if color.rgb:
        return "#" + color.rgb[-6:].upper()
    return "automatic"


def _side(side: xlio.BorderSide | None) -> ResolvedSide:
    if side is None:
        return ResolvedSide("none", "automatic")
    return ResolvedSide(snake(side.style), _color(side.color))


def resolved(
    fmt: xlio.CellFormat, normal: xlio.Font | None, platform: PlatformName
) -> ResolvedFormat:
    """``fmt`` as it reads; ``normal`` is the workbook's Normal font, for a format with none."""
    font = fmt.font or normal or xlio.Font()
    fill = fmt.fill
    if isinstance(fill, xlio.GradientFill):
        stops = fill.stops
        read_fill = ResolvedFill(
            "gradient",
            _color(stops[0].color) if stops else "automatic",
            _color(stops[-1].color) if stops else "automatic",
        )
    elif fill is None:
        read_fill = ResolvedFill("none", "automatic", "automatic")
    else:
        read_fill = ResolvedFill(
            snake(fill.pattern or "none"), _color(fill.foreground), _color(fill.background)
        )
    border = fmt.border or xlio.Border()
    alignment = fmt.alignment or xlio.Alignment()
    rotation = alignment.text_rotation
    if 90 < rotation <= 180:  # the file's 91 to 180 are -1 to -90
        rotation = 90 - rotation
    protection = fmt.protection or xlio.Protection()
    code = fmt.number_format or xlformat.builtin_format(
        fmt.number_format_id,
        platform=platform,
    )
    return ResolvedFormat(
        number_format=code,
        number_format_id=fmt.number_format_id,
        font=ResolvedFont(
            name=font.name or "",
            size=font.size or 11.0,
            bold=bool(font.bold),
            italic=bool(font.italic),
            underline=snake(font.underline or "none"),
            strike=bool(font.strike),
            color=_color(font.color),
            vert_align=font.vert_align or "baseline",
        ),
        fill=read_fill,
        border=ResolvedBorder(
            left=_side(border.left),
            right=_side(border.right),
            top=_side(border.top),
            bottom=_side(border.bottom),
            diagonal=_side(border.diagonal),
            diagonal_up=border.diagonal_up,
            diagonal_down=border.diagonal_down,
        ),
        alignment=ResolvedAlignment(
            horizontal=snake(alignment.horizontal or "general"),
            vertical=snake(alignment.vertical or "bottom"),
            wrap_text=alignment.wrap_text,
            shrink_to_fit=alignment.shrink_to_fit,
            indent=alignment.indent,
            text_rotation=rotation,
        ),
        protection=ResolvedProtection(locked=protection.locked, hidden=protection.hidden),
        quote_prefix=fmt.quote_prefix,
    )
