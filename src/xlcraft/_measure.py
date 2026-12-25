"""xlformat's measures for every font a workbook may name (private module).

xlformat measures the faces and sizes Excel was captured drawing, and raises ``LookupError`` for
the others. Here each measure has an answer: the face Excel draws in the font's place
(``xlformat.fallback_font``), else an estimate. An estimate is taken in Arial, in the font's style,
and scaled from a size that is measured. A column or row fitted beside an edit never stops the
edit so; where the fit is what the caller asked for (``strict``), a font Excel draws in a face
xlformat does not know raises, before anything is written.

The estimates are a known deviation (``CAPTURING.md``, "Known deviations"). :meth:`Measure.taken`
gives the fonts whose widths were not their own, which a save reports (``font.fallback``,
``font.no_metrics``).
"""

from __future__ import annotations

import dataclasses
import functools
import math
import re
from collections.abc import Iterable, Sequence
from typing import Any

import xlformat

__all__ = ["FALLBACK", "LARGEST", "NO_METRICS", "Estimates", "Measure"]

FALLBACK, NO_METRICS = "font.fallback", "font.no_metrics"
Estimates = dict[str, dict[str, str]]
"""By notice code, each font a width was not measured in, and the face that stood in."""

_STAND_IN = "Arial"
_SIZE = 11.0  # points: a size at which every face has every measure
LARGEST = 72.0  # points: the largest whose row heights are captured
_MOST = 409.5  # points: a row's greatest height


@functools.lru_cache(maxsize=4096)
def _face(font: xlformat.Font, platform: Any) -> xlformat.Font | None:
    """The measured face Excel draws for ``font``; ``None`` where xlformat knows none."""
    try:
        return xlformat.fallback_font(font, platform=platform)
    except LookupError:
        return None


def _lines(text: str) -> list[str]:
    """A label's lines as the measures take them (a tab as a space: not captured)."""
    return [line for line in re.split(r"\r\n|\r|\n", text.replace("\t", " ")) if line]


def _whole(font: Any) -> xlformat.Font | None:
    """A cell's font as a ``Font``."""
    return font if font is None or isinstance(font, xlformat.Font) else xlformat.Font(*font)


def _at(font: xlformat.Font, size: float) -> xlformat.Font:
    return dataclasses.replace(font, size=size)


class Measure:
    """xlformat's measures on ``platform``, each with an answer.

    With ``strict``, :meth:`font` raises ``LookupError`` for a font Excel draws in a face that is
    not measured, where it otherwise gives a stand-in.
    """

    def __init__(self, platform: Any, *, strict: bool = False) -> None:
        self.platform = platform
        self.strict = strict
        name = str(getattr(platform, "name", platform or "windows")).lower()
        self.unit = 1.0 if name == "mac" else 0.75
        """A device unit in points: a pixel on Windows, a point on the Mac."""
        self._taken: Estimates = {}

    def taken(self) -> Estimates:
        """The stand-ins the widths measured since the last call took, and forget them."""
        found, self._taken = self._taken, {}
        return found

    def _note(self, code: str, name: str, face: str) -> None:
        self._taken.setdefault(code, {})[name] = face

    def width_font(self, font: xlformat.Font | None) -> xlformat.Font | None:
        """:meth:`font`, for a width: noted where it is not ``font``'s own face."""
        found = self.font(font)
        if font is not None and found is not None and found.name.casefold() != font.name.casefold():
            known = _face(font, self.platform) is not None
            name = font.name + (" italic" if font.italic and not known else "")
            self._note(FALLBACK if known else NO_METRICS, name, found.name)
        return found

    def font(self, font: xlformat.Font | None) -> xlformat.Font | None:
        """The font to measure ``font`` in."""
        if font is None:
            return None
        found = _face(font, self.platform)
        if found is None:
            if self.strict:
                xlformat.fallback_font(font, platform=self.platform)  # its LookupError
            found = dataclasses.replace(font, name=_STAND_IN)
        return found

    def autofit(
        self, text: str, font: xlformat.Font | None, normal: xlformat.Font, **options: Any
    ) -> float | None:
        """AutoFit's width of a cell that does not wrap, in points; ``None`` for an empty text.

        The whole text on one line, as Excel fits it: a line break or a tab counts the width
        Excel gives it (xlformat's ``line_breaks``, both platforms).
        """
        if not text:
            return None
        return xlformat.autofit_width(
            text, self.width_font(font), normal_font=normal, platform=self.platform, **options
        )

    def wrapped(
        self, text: str, width: float, font: xlformat.Font | None, normal: xlformat.Font,
        *, general_number: bool = False, drop_down: bool = False,
    ) -> float | None:  # fmt: skip
        """AutoFit's width of a wrapped cell: its widest line, laid out at ``width`` dialog units.

        ``general_number``: a number under the plain General format, which never wraps.
        ``drop_down``: the cell draws a filter button, whose room is the same under every font.
        """
        if not text.strip("\r\n"):
            return None
        font = self.width_font(font)

        def lay(
            width: float, font: xlformat.Font | None, normal: xlformat.Font, button: bool = False
        ) -> float:
            return xlformat.autofit_width(
                text, font, normal_font=normal, platform=self.platform,
                wrap_at=max(width, 0.01), general_number=general_number, drop_down=button,
            )  # fmt: skip

        try:
            return lay(width, font, normal, drop_down)
        except LookupError:
            at, scale = self._scaled(font)
            own = font or normal
            self._note(NO_METRICS, f"{own.name} {own.size:g} pt", f"{at.name} {at.size:g} pt")
            across = self._across(width, normal, at, scale)
            found = lay(across, at, at)
            room = lay(across, at, at, True) - found if drop_down else 0.0
            return found * scale + room

    def text(self, text: str, font: xlformat.Font | None) -> float:
        """A text's own width in points, its widest line, without the cell's padding."""
        font = self.width_font(font)
        return max(
            (xlformat.text_width(line, font, platform=self.platform) for line in _lines(text)),
            default=0.0,
        )

    def label(
        self, text: str, font: xlformat.Font | None, normal: xlformat.Font, level: int,
        subtotal: bool,
    ) -> float:  # fmt: skip
        """AutoFit's width of a pivot table's label ``level`` levels down, its room included."""
        font = self.width_font(font)

        def wide(line: str, font: xlformat.Font | None, normal: xlformat.Font) -> float:
            return xlformat.pivot_label_width(
                line, font, level=level, subtotal=subtotal, normal_font=normal,
                platform=self.platform,
            )  # fmt: skip

        lines = _lines(text)
        try:
            return max((wide(line, font, normal) for line in lines), default=0.0)
        except LookupError:
            # the room under Calibri, at the nearest size it is captured at
            known = xlformat.Font("Calibri", min(max(float(round(normal.size)), 8.0), LARGEST))
            bare = xlformat.autofit_width("x", known, normal_font=known, platform=self.platform)
            room = (wide("x", known, known) - bare) * normal.size / known.size
            self._note(NO_METRICS, f"{normal.name} {normal.size:g} pt", "Calibri")
            return (self.autofit(text, font, normal) or 0.0) + room

    def typed(
        self, value: object, text: str, code: str, font: xlformat.Font | None,
        normal: xlformat.Font, column: float, regional_settings: xlformat.RegionalSettings,
    ) -> float | None:  # fmt: skip
        """The width a number typed in a column ``column`` points wide gives it, or ``None``.

        Where xlformat has no rule for the format (``General`` within a longer one, under 10,000),
        what AutoFit gives ``text``, the most the column could take.
        """
        font = self.width_font(font)
        try:
            return xlformat.typed_width(
                value, code, font, column_points=column, normal_font=normal,
                platform=self.platform, regional_settings=regional_settings,
            )  # fmt: skip
        except (LookupError, ValueError):
            found = self.autofit(text, font, normal)
            fits = found is None or found - 2 * self.unit < column
            return None if fits else found

    def details(
        self, headers: Sequence[str], values: Sequence[Sequence[tuple[object, str]]],
        normal: xlformat.Font, default: float, regional_settings: xlformat.RegionalSettings,
    ) -> xlformat.ShowDetailsWidths:  # fmt: skip
        """What Show Details makes of its table's columns for headers and values, in points."""
        return xlformat.show_details_widths(
            headers,
            normal,
            default_points=default,
            values=values,
            platform=self.platform,
            regional_settings=regional_settings,
        )

    def row(
        self, normal: xlformat.Font, cell_fonts: Iterable[xlformat.Font] = (), **marks: Any
    ) -> tuple[float, float]:
        """The height of a row of one line, in points, and the descent Excel writes on it.

        ``marks``: ``row_metrics``' ``row_font``, ``thick_top`` and ``thick_bottom``.
        """
        fonts = [f for font in cell_fonts if (f := self.font(font)) is not None]
        if marks.get("row_font") is not None:
            marks["row_font"] = self.font(marks["row_font"])
        row_font = marks.get("row_font")
        largest = max(f.size for f in (normal, *fonts, *([row_font] if row_font else [])))
        if largest > LARGEST:
            # the largest font decides a row's height: the others' sizes cut off there
            normal = _at(normal, min(normal.size, LARGEST))
            fonts = [_at(f, min(f.size, LARGEST)) for f in fonts]
            if row_font is not None:
                marks["row_font"] = _at(row_font, min(row_font.size, LARGEST))
        found = xlformat.row_metrics(normal, cell_fonts=fonts, platform=self.platform, **marks)
        scale = max(largest / LARGEST, 1.0)
        return min(found.height * scale, _MOST), found.file_descent * scale

    def height(
        self, cells: Sequence[xlformat.RowCell], normal: xlformat.Font, **marks: Any
    ) -> float:
        """AutoFit's height of a row holding ``cells``, in points (``marks``: as :meth:`row`'s)."""
        fonts = [self.font(_whole(c.font)) for c in cells]
        cells = [
            dataclasses.replace(
                c, font=font, text=c.text.replace("\t", " ").replace("\r\n", "\n")
                .replace("\r", "\n"),
            )
            for c, font in zip(cells, fonts, strict=True)
        ]  # fmt: skip
        if marks.get("row_font") is not None:
            marks["row_font"] = self.font(marks["row_font"])

        def fit(cells: Sequence[xlformat.RowCell]) -> float:
            return xlformat.autofit_height(
                tuple(cells), normal_font=normal, platform=self.platform, **marks
            )

        try:
            return fit(cells)
        except LookupError:
            pass
        edges = self.unit * sum(bool(marks.get(k)) for k in ("thick_top", "thick_bottom"))
        tallest = self.row(normal, [f for f in fonts if f is not None], **marks)[0]
        for cell, font in zip(cells, fonts, strict=True):
            try:
                tallest = max(tallest, fit([cell]))
                continue
            except LookupError:
                at, scale = self._scaled(font or normal)
            width = cell.column_width
            if width is not None:
                width = self._across(width, normal, at, scale)
            small = dataclasses.replace(cell, font=at, column_width=width)
            tallest = max(tallest, self._turned(small, at) * scale + edges)
        return min(tallest, _MOST)

    def _turned(self, cell: xlformat.RowCell, normal: xlformat.Font) -> float:
        """The height of a row holding ``cell``, between those of its text level and upright."""

        def at(degrees: float) -> float:
            return xlformat.autofit_height(
                (dataclasses.replace(cell, rotation=degrees),), normal_font=normal,
                platform=self.platform,
            )  # fmt: skip

        if cell.rotation in (0, 90, -90):
            return at(cell.rotation)
        angle = math.radians(abs(cell.rotation))
        return at(90.0) * math.sin(angle) + at(0.0) * math.cos(angle)

    def _scaled(self, font: xlformat.Font | None) -> tuple[xlformat.Font, float]:
        """``font`` in the stand-in face at a size that is measured, and its size against that."""
        font = font or xlformat.Font("Calibri", _SIZE)
        found = dataclasses.replace(font, size=_SIZE)
        try:
            xlformat.wrap_lines("a", 10.0, found, platform=self.platform, autofit=True)
        except LookupError:
            found = dataclasses.replace(found, name=_STAND_IN)
        return found, font.size / _SIZE

    def _across(
        self, width: float, normal: xlformat.Font, at: xlformat.Font, scale: float
    ) -> float:
        """``width``, in dialog units of ``normal``, in those of ``at``, ``scale`` times less."""
        points = xlformat.column_metrics(width, normal, platform=self.platform).points / scale
        found = xlformat.column_metrics_from_points(points, at, platform=self.platform)
        return max(found.width, 0.01)
