"""A typed value judged by the cell's data validation, as Excel's typing judges it.

Captures ``enter_validation`` (both platforms). Each rule but a list is written as one formula at
the corner of its range, true where the value passes, and judged by xlrecalc's
:class:`~xlrecalc.ConditionalFormula` with the value already in its cell, so that formulas that
read it are recomputed first, as in Excel:

- a whole number or a decimal passes as a number (text, logicals and errors fail), a whole number
  with no fraction; a date or a time compares the whole serial (``1/2/2026 13:30`` fails a rule
  from 9:00 to 17:00); a text length counts the text of the stored value (``1/2/26`` is
  ``46024``, five characters; ``TRUE`` four);
- a custom formula passes on TRUE, a nonzero number or the text TRUE;
- with Ignore blank, a bound read from an empty cell, or an empty cell a custom formula names,
  passes everything; without it, the comparison decides.

A rule over several areas measures its relative references from the corner of the box around
every area, as a conditional format does (captures ``enter_validation_more`` and ``_areas``, both
platforms).
"""

from __future__ import annotations

import re
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from typing import Any, Literal

import xlio
import xlrecalc

from xlcraft._layout import _platform_name
from xlcraft._refs import address, area
from xlcraft._viewer import EN_US, Viewer

DEFAULT_MESSAGE = "This value doesn't match the data validation restrictions defined for this cell."
"""Excel's error alert text where a rule gives none (capture ``enter_validation``)."""

Outcome = Literal["pass", "fail", "unchecked"]

_COMPARE = {
    "between": "AND({x}>=({a}),{x}<=({b}))",
    "notBetween": "OR({x}<({a}),{x}>({b}))",
    "equal": "{x}=({a})",
    "notEqual": "{x}<>({a})",
    "greaterThan": "{x}>({a})",
    "lessThan": "{x}<({a})",
    "greaterThanOrEqual": "{x}>=({a})",
    "lessThanOrEqual": "{x}<=({a})",
}
_CELL = re.compile(
    r"(?<![A-Za-z0-9_.:!$])(?:'[^']+'!|[A-Za-z_][\w.]*!)?\$?[A-Z]{1,3}\$?\d+(?![\w:(!])"
)
"""A reference to one cell, not part of a range nor a function's name."""


@dataclass(frozen=True)
class Verdict:
    """What a rule makes of a value: ``pass``, ``fail`` or ``unchecked`` (and why)."""

    outcome: Outcome
    rule: xlio.DataValidation
    why: str = ""


def rule_at(
    rules: Sequence[xlio.DataValidation], row: int, column: int
) -> xlio.DataValidation | None:
    """The rule that checks the cell, if any."""
    for rule in rules:
        for part in rule.sqref.split():
            r1, c1, r2, c2 = area(part)
            if r1 <= row <= r2 and c1 <= column <= c2:
                return rule
    return None


def _corner(rule: xlio.DataValidation) -> str:
    r1, c1, _, _ = area(rule.sqref.split()[0])
    return address(r1, c1)


def condition(rule: xlio.DataValidation) -> str | None:
    """The rule as one formula at its range's corner, true where a value passes.

    ``None`` for a list, which :func:`judge` reads otherwise, and for a rule that allows anything.
    """
    x = _corner(rule)
    a, b = rule.formula1 or "0", rule.formula2 or "0"
    match rule.type:
        case "custom":
            return rule.formula1
        case "whole":
            test = f"ISNUMBER({x}),{x}=INT({x})"
        case "decimal" | "date" | "time":
            test = f"ISNUMBER({x})"
        case "textLength":
            test, x = f"NOT(ISERROR(LEN({x})))", f"LEN({x})"
        case _:
            return None
    compare = _COMPARE[rule.operator or "between"].format(x=x, a=a, b=b)
    return f"AND({test},{compare})"


def judge(
    rule: xlio.DataValidation,
    row: int,
    column: int,
    *,
    sheet: str,
    resolver: Callable[[xlrecalc.Reference], Any],
    date1904: bool,
    viewer: Viewer,
    now: Any,
    typed: Any = None,
    cells: Callable[[str], Sequence[Sequence[Any]] | None] = lambda _: None,
) -> Verdict:
    """Whether the value the engine holds in the cell passes ``rule``.

    Raises nothing: what xlrecalc cannot compute is ``unchecked``.
    """
    if rule.type in (None, "none") or not rule.show_error_message:
        return Verdict("pass", rule)
    if rule.type == "list":
        return _judge_list(rule, typed, cells, viewer)
    found = condition(rule)
    if found is None:
        return Verdict("pass", rule)
    at = address(row, column)
    sqref = rule.sqref  # measured from the box around every area, as conditional formats are

    def applies(formula: str) -> bool:
        parsed = xlrecalc.ConditionalFormula.parse(
            formula, sqref=sqref, sheet=sheet, **viewer.options
        )
        return parsed.applies(at, resolver=resolver, date1904=date1904, now=now)

    try:
        if rule.allow_blank:  # an empty bound, or an empty cell a custom rule names, passes
            named = (
                _CELL.findall(re.sub(r'"[^"]*"', "", rule.formula1 or ""))
                if rule.type == "custom" else [rule.formula1, rule.formula2]
            )  # fmt: skip
            for bound in named:
                if bound and applies(f"ISBLANK({bound})"):
                    return Verdict("pass", rule)
        passed = applies(found)
    except (ValueError, xlrecalc.UnsupportedError, xlrecalc.FormulaError) as exc:
        return Verdict("unchecked", rule, f"xlrecalc does not compute it: {exc}")
    return Verdict("pass" if passed else "fail", rule)


RANGE = re.compile(r"(?:(?:'[^']+'|[^'!]+)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?")


def list_items(
    rule: xlio.DataValidation,
    cells: Callable[[str], Sequence[Sequence[Any]] | None],
    viewer: Viewer = EN_US,
) -> list[Any] | None:
    """A list rule's items, blanks left out; ``None`` for a source not read here (a formula).

    An inline list's are read by the viewer's region: under Germany's settings an item ``1.5`` is
    the first of May, and takes ``1.5`` typed. Excel for Mac reads them in the file's own form,
    en-US's, too, and takes ``1,5`` as well, which Excel for Windows refuses (capture
    ``region_edits``).
    """
    source = rule.formula1 or ""
    if source.startswith('"') and source.endswith('"'):
        items = [x.strip() for x in source[1:-1].replace('""', '"').split(",")]
        read = [xlio.convert_text(x, entry="typed").value for x in items if x]
        if viewer.usual:
            return read
        by_region = [
            xlio.convert_text(x, entry="typed", **viewer.options).value for x in items if x
        ]
        return by_region if _platform_name(viewer.platform) == "windows" else read + by_region
    found = cells(source)  # a range, or a defined name for one, as the caller reads it
    if found is None:
        return None
    return [v for row in found for v in row if v is not None and v != ""]


def _matches(typed: Any, item: Any, *, inline: bool) -> bool:
    if isinstance(typed, bool) or isinstance(item, bool):
        return type(typed) is type(item) and typed == item
    if isinstance(typed, (int, float)) and isinstance(item, (int, float)):
        return bool(typed == item)
    if isinstance(typed, str) and isinstance(item, str):
        return typed.strip() == item.strip() if inline else typed == item
    return False


def _judge_list(
    rule: xlio.DataValidation,
    typed: Any,
    cells: Callable[[str], Sequence[Sequence[Any]] | None],
    viewer: Viewer,
) -> Verdict:
    """A typed value judged by a list as given, with no completion to an item.

    Excel's typing completes the text to the first item it begins (captures ``enter_validation``
    and ``_probe``, both platforms): the typing UI's change of the caller's text, which is not
    followed (``docs/differs.md``). Numbers compare by value (``1/2/2026`` and ``46024`` both
    match a date item); texts compare exactly, case included, an inline list's items and the
    typed text without the spaces around them; logicals by value; an error matches nothing, nor
    does anything an empty list. A list given by a defined name for a range that holds a blank
    cell takes anything with Ignore blank, where the same range given directly does not
    (capture ``enter_validation_more``, both platforms).
    """
    items = list_items(rule, cells, viewer)
    if items is None:
        return Verdict("unchecked", rule, "a list whose source is a formula")
    source = rule.formula1 or ""
    named = not source.startswith('"') and not RANGE.fullmatch(source)
    if named and rule.allow_blank:  # a name for a range holding a blank: anything (capture _more)
        found = cells(source) or ()
        if any(v is None or v == "" for row in found for v in row):
            return Verdict("pass", rule)
    inline = (rule.formula1 or "").startswith('"')
    passed = any(_matches(typed, item, inline=inline) for item in items)
    return Verdict("pass" if passed else "fail", rule)


def engine_value(value: Any) -> Any:
    """A stored value as the formula engine takes it."""
    return xlrecalc.ErrorValue(str(value)) if isinstance(value, xlio.ErrorCode) else value
