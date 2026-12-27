"""Whose Excel the edits follow: the platform's, under a region's settings (private module).

:func:`xlcraft.open` and :func:`xlcraft.new` resolve the settings they are given once, for the
platform, and everything that depends on who looks at the workbook (what is typed, texts shown and
computed, widths, the labels of a pivot table) takes them from the workbook's one :class:`Viewer`.
What a file stores does not depend on them: its formulas, numbers and number formats are written in
their en-US form whatever the region.
"""

from __future__ import annotations

import functools
from dataclasses import dataclass, field
from typing import TypedDict

import xlformat

from xlcraft._refs import PlatformName

__all__ = ["CURRENCY_IDS", "EN_US", "Options", "Viewer"]

CURRENCY_IDS = (5, 6, 7, 8, 41, 42, 43, 44)
"""The built-in formats Excel writes a code beside, in the layout of the region it runs in."""


class Options(TypedDict):
    """The two arguments xlformat and xlrecalc take a viewer by."""

    platform: PlatformName
    regional_settings: xlformat.RegionalSettings


@dataclass(frozen=True)
class Viewer:
    """A platform and a region's settings, every field of them filled in."""

    platform: PlatformName
    regional_settings: xlformat.RegionalSettings
    _codes: dict[int, str] = field(default_factory=dict, init=False, repr=False, compare=False)

    @classmethod
    def of(
        cls, platform: PlatformName, regional_settings: xlformat.RegionalSettings | None = None
    ) -> Viewer:
        """The viewer the arguments of :func:`xlcraft.open` mean.

        Raises:
            TypeError: ``regional_settings`` is no ``xlformat.RegionalSettings``.
            ValueError: ``platform`` is neither Excel's.
        """
        if regional_settings is None:
            regional_settings = xlformat.RegionalSettings()
        elif not isinstance(regional_settings, xlformat.RegionalSettings):
            raise TypeError(
                f"regional_settings must be an xlformat.RegionalSettings: {regional_settings!r}"
            )
        return cls(platform, regional_settings.resolve(platform))

    @functools.cached_property
    def options(self) -> Options:
        """The viewer as the keywords ``platform`` and ``regional_settings``."""
        return {"platform": self.platform, "regional_settings": self.regional_settings}

    @functools.cached_property
    def usual(self) -> bool:
        """Whether the settings are the platform's en-US ones, which hold where none are given."""
        return self.regional_settings == xlformat.RegionalSettings().resolve(self.platform)

    @functools.cached_property
    def bar_date(self) -> str:
        """The short date as the formula bar shows it, its year in four digits."""
        code = str(self.regional_settings.short_date)
        return code if "yyyy" in code else code.replace("yy", "yyyy")

    @functools.cached_property
    def time_format(self) -> int:
        """The built-in format of a time of day alone: 19, or 21 in a region of 24 hours.

        ``h:mm:ss AM/PM`` and ``h:mm:ss`` (xlformat's capture ``drill_german``, both platforms).
        """
        return 19 if "AM/PM" in str(self.regional_settings.time).upper() else 21

    def follows_short_date(self, number_format_id: int) -> bool:
        """Whether a built-in format is the region's short date, alone or with a time."""
        return str(self.regional_settings.short_date) in self.builtin_format(number_format_id)

    @functools.cached_property
    def _shown_builtins(self) -> dict[str, int]:
        """The region's own forms of the built-in formats a code can be: each one's id."""
        out: dict[str, int] = {}
        if not self.usual:
            for n, usual in xlformat.BUILTIN_FORMATS.items():
                own = self.builtin_format(n)
                if n in CURRENCY_IDS or own == usual:
                    continue
                if not self.follows_short_date(n) or (n == 14 and "/" in own):
                    out.setdefault(_bare(own), n)
        return out

    def builtin_id(self, code: str) -> int | None:
        """The built-in format, currency aside, a code is the region's own form of.

        Excel takes such a code of a file for that format when it opens it: under Germany's
        settings ``mmm yy`` is 17 (capture ``region_edits``, both platforms), and under Spain's
        ``dd/mm/yyyy``, the short date there, is 14 (``region_edits_es``, Windows). ``dd.mm.yyyy``
        stays a format of the file's own in Germany: a file's code names the region's separator
        ``/``, and the periods are themselves.
        """
        return self._shown_builtins.get(_bare(code))

    def file_code(self, number_format_id: int | None, code: str) -> str:
        """A cell's number format as Excel writes it in a chart's cache.

        A built-in format's code is en-US's there whatever the region (capture ``region_edits``).
        ``number_format_id``: the format's id where the cell names it by its id alone.
        """
        if self.usual:
            return code
        n = number_format_id if number_format_id is not None else self.builtin_id(code)
        if n is None or n in CURRENCY_IDS:
            return code
        return xlformat.builtin_format(n, platform=self.platform)

    def builtin_format(self, number_format_id: int) -> str:
        """The code a cell shows that names a built-in format by its id alone."""
        found = self._codes.get(number_format_id)
        if found is None:
            found = xlformat.builtin_format(number_format_id, **self.options)
            self._codes[number_format_id] = found
        return found

    @functools.cached_property
    def currency_codes(self) -> dict[int, str] | None:
        """The codes Excel writes beside the currency formats' ids; ``None``: en-US's."""
        own = {n: self.builtin_format(n) for n in CURRENCY_IDS}
        usual = {n: xlformat.builtin_format(n, platform=self.platform) for n in CURRENCY_IDS}
        return None if own == usual else own


def _bare(code: str) -> str:
    return code.replace("\\", "")


EN_US = Viewer.of("windows")
"""Excel for Windows' en-US viewer, the default."""
