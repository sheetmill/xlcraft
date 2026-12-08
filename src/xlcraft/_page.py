"""Page setup's public types and their file form (private module)."""

from __future__ import annotations

from dataclasses import dataclass

__all__ = ["HeaderFooter", "Margins", "header_footer_code"]


@dataclass(frozen=True, slots=True, kw_only=True)
class Margins:
    """Page margins in inches, as Page Setup's Margins tab takes them (en-US).

    ``None`` leaves a margin as the sheet has it (Excel's Normal margins on a sheet given none:
    0.7 left and right, 0.75 top and bottom, 0.3 header and footer; capture ``page_setup``).
    """

    left: float | None = None
    right: float | None = None
    top: float | None = None
    bottom: float | None = None
    header: float | None = None
    footer: float | None = None


@dataclass(frozen=True, slots=True)
class HeaderFooter:
    """A header's or footer's three sections, each in Excel's codes.

    The codes as the object model takes them and the file stores them: ``&P`` the page, ``&N``
    the pages, ``&D`` the date, ``&T`` the time, ``&F`` the file, ``&A`` the sheet, ``&Z`` the
    path, ``&&`` an ampersand, ``&"Font,Bold"`` and ``&12`` a font and size.
    """

    left: str = ""
    center: str = ""
    right: str = ""


def header_footer_code(part: HeaderFooter) -> str | None:
    """The file's text for ``part`` (``&L...&C...&R...``), or ``None`` when it is empty."""
    text = "".join(
        f"&{key}{value}"
        for key, value in (("L", part.left), ("C", part.center), ("R", part.right))
        if value
    )
    if len(text) > 255:
        raise ValueError("a header or footer is at most 255 characters, as Excel takes it")
    return text or None
