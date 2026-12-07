"""Changes to cells' formats, as Excel's Format Cells dialog makes them (private module).

Every field defaults to ``None``, which leaves that part of each cell's format as it is: a
change is merged into each cell's own format, as Excel's toolbar buttons and Format Cells dialog
merge it. To read a cell's whole format, see :meth:`xlcraft.Sheet.cell_format`.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Literal

__all__ = [
    "Alignment",
    "Border",
    "Color",
    "Fill",
    "Font",
    "Protection",
    "Side",
    "ThemeColor",
    "file_spelling",
]

Horizontal = Literal[
    "general", "left", "center", "right", "fill", "justify", "center_continuous", "distributed"
]
Vertical = Literal["top", "center", "bottom", "justify", "distributed"]
VertAlign = Literal["superscript", "subscript", "baseline"]
Underline = Literal["single", "double", "single_accounting", "double_accounting", "none"]
Pattern = Literal[
    "none", "solid", "medium_gray", "dark_gray", "light_gray", "dark_horizontal",
    "dark_vertical", "dark_down", "dark_up", "dark_grid", "dark_trellis", "light_horizontal",
    "light_vertical", "light_down", "light_up", "light_grid", "light_trellis", "gray125",
    "gray0625",
]  # fmt: skip
BorderStyle = Literal[
    "none", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "medium_dashed",
    "dash_dot", "medium_dash_dot", "dash_dot_dot", "medium_dash_dot_dot", "slant_dash_dot",
]  # fmt: skip
SheetState = Literal["visible", "hidden", "very_hidden"]
"""A sheet's visibility, as sheetmosaic spells it: ``"very_hidden"`` is shown only by a macro."""

_ALLOWED: dict[str, tuple[str, ...]] = {
    "horizontal": Horizontal.__args__,  # type: ignore[attr-defined]
    "underline": Underline.__args__,  # type: ignore[attr-defined]
    "pattern": Pattern.__args__,  # type: ignore[attr-defined]
    "border style": BorderStyle.__args__,  # type: ignore[attr-defined]
    "visibility": SheetState.__args__,  # type: ignore[attr-defined]
}


def file_spelling(kind: str, value: str) -> str:
    """``value`` (lowercase snake case, as this package spells it) as the file spells it.

    ``"center_continuous"`` is ``"centerContinuous"``, ``"very_hidden"`` ``"veryHidden"``.

    Raises:
        ValueError: Not a value of ``kind``; a file's camel-case spelling names the right one.
    """
    allowed = _ALLOWED[kind]
    if value not in allowed:
        snake = "".join("_" + ch.lower() if ch.isupper() else ch for ch in str(value))
        hint = f" (write {snake!r})" if snake in allowed else ""
        raise ValueError(f"not a {kind}: {value!r}{hint}; one of {', '.join(allowed)}")
    first, *rest = value.split("_")
    return first + "".join(part.title() for part in rest)


@dataclass(frozen=True, slots=True)
class ThemeColor:
    """A color of the workbook's theme, as Excel's color picker offers it.

    Attributes:
        index: The theme color, from 0 (as the file numbers them: 0 and 1 are the light and dark
            background colors, 4 to 9 the accents).
        tint: Lighter (up to ``1.0``) or darker (down to ``-1.0``).
    """

    index: int
    tint: float = 0.0


Color = str | ThemeColor
"""A color: ``"#RRGGBB"`` or ``"RRGGBB"``, or a :class:`ThemeColor`."""


@dataclass(frozen=True, slots=True, kw_only=True)
class Font:
    """A change to cells' fonts; ``None`` leaves that attribute as it is."""

    name: str | None = None
    size: float | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: Underline | None = None
    strike: bool | None = None
    color: Color | None = None
    vert_align: VertAlign | None = None


@dataclass(frozen=True, slots=True, kw_only=True)
class Fill:
    """A change to cells' fill; a color alone (``fill="#FFFF00"``) is a solid fill.

    Attributes:
        pattern: The pattern (``"solid"``, ``"dark_grid"``, ``"gray125"``, ...), or ``"none"``
            for no fill.
        color: The pattern's color.
        background: The color behind the pattern.
    """

    pattern: Pattern | None = None
    color: Color | None = None
    background: Color | None = None


@dataclass(frozen=True, slots=True)
class Side:
    """One side of a border: its line style and color (the default color when ``None``)."""

    style: BorderStyle
    color: Color | None = None


@dataclass(frozen=True, slots=True, kw_only=True)
class Border:
    """A change to cells' borders; each side is a line style (``"thin"``) or a :class:`Side`.

    ``outline`` draws the edge of the whole range, as Excel's Outside Borders does; the other
    sides apply to every cell of the range.
    """

    left: BorderStyle | Side | None = None
    right: BorderStyle | Side | None = None
    top: BorderStyle | Side | None = None
    bottom: BorderStyle | Side | None = None
    diagonal: BorderStyle | Side | None = None
    diagonal_up: bool | None = None
    diagonal_down: bool | None = None
    outline: BorderStyle | Side | None = None


@dataclass(frozen=True, slots=True, kw_only=True)
class Alignment:
    """A change to cells' alignment; ``None`` leaves that attribute as it is."""

    horizontal: Horizontal | None = None
    vertical: Vertical | None = None
    wrap_text: bool | None = None
    shrink_to_fit: bool | None = None
    indent: int | None = None
    text_rotation: int | None = None


@dataclass(frozen=True, slots=True, kw_only=True)
class Protection:
    """A change to cells' protection, which applies once the sheet is protected."""

    locked: bool | None = None
    hidden: bool | None = None
