"""Edits that are not made, and what an edit leaves for later (private module)."""

from __future__ import annotations

import dataclasses
from collections.abc import Mapping
from dataclasses import dataclass, field
from typing import Literal

__all__ = ["EditError", "EditNoticeWarning", "Notice", "RefusedError", "UnsupportedError"]


class EditError(Exception):
    """An edit that was not made. The workbook is left as it was before the call.

    Attributes:
        code: What kind of refusal, a dotted name such as ``"rows.legacy_array"``.
        message: One line, complete by itself.
        sheet: The sheet, or ``None`` for the workbook.
        cells: Where, as ranges (``"B2:D4"``); empty for the whole sheet or workbook.
    """

    def __init__(
        self, code: str, message: str, *, sheet: str | None = None, cells: tuple[str, ...] = ()
    ) -> None:
        super().__init__(message)
        self.code = code
        self.message = message
        self.sheet = sheet
        self.cells = cells


class RefusedError(EditError):
    """An edit Excel itself refuses, such as an insertion through a legacy array formula."""


class UnsupportedError(EditError):
    """An edit Excel makes, but which this package cannot yet make without a loss.

    Something the edit would change cannot yet be kept or moved as Excel does, so the edit is
    refused rather than made with a loss.
    """


Outcome = Literal["left_to_excel", "kept", "approximated", "changed", "stale"]


@dataclass(frozen=True, slots=True)
class Notice:
    """Something an edit or a save did differently from Excel, or left for Excel to do.

    Notices are aggregated: one per code and sheet, never one per cell.
    """

    code: str
    """What it is about, a dotted name such as ``"values.left_to_excel"``."""
    outcome: Outcome
    """``left_to_excel`` (Excel does it when it opens the file), ``kept`` (kept as it was where
    Excel would change it), ``approximated``, ``changed`` (something beside what was asked for
    changed, as Excel changes it without a message) or ``stale`` (the file holds values an edit made
    old, and Excel does not bring them up to date when it opens it: the caller is to)."""
    message: str
    """One line, complete by itself."""
    sheet: str | None = None
    """The sheet, or ``None`` for the workbook."""
    cells: tuple[str, ...] = ()
    """Where, as ranges; empty for the whole sheet or workbook."""
    count: int = 0
    """How many cells or things it concerns."""
    context: Mapping[str, str | int | float] = field(default_factory=dict, hash=False)
    """The values in the message, as data."""


def joined(held: Notice, later: Notice) -> Notice:
    """``held`` with what a later notice of its code and sheet reports added."""
    if later.message in held.message:
        return held
    context = dict(held.context)
    for key, value in later.context.items():
        before = context.get(key, value)
        context[key] = value if before == value else f"{before}; {value}"
    return dataclasses.replace(
        held,
        message=f"{held.message}; {later.message}",
        cells=tuple(dict.fromkeys((*held.cells, *later.cells))),
        count=held.count + later.count,
        context=context,
    )


class UnsavedChangesWarning(UserWarning):
    """Issued when a ``with xlcraft.open(...)`` block ends with edits that were never saved.

    Excel asks whether to save its changes when a workbook with unsaved changes is closed; a
    library cannot ask, so it warns, and saves nothing. Not issued when an exception leaves the
    block, nor by an explicit :meth:`xlcraft.Workbook.close`. Filter it like any warning.
    """


class EditNoticeWarning(UserWarning):
    """Issued once by :meth:`xlcraft.Workbook.save` when notices were not handled.

    Not issued when the workbook was opened with ``on_notice``, nor for notices whose outcome is
    ``kept`` alone. Filter it like any warning.
    """
