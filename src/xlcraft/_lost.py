"""What an edit leaves reading cells that are gone, ``#REF!`` (private module).

A workbook's bytes before and after an edit are compared: each formula, name, chart series, rule
and sparkline that holds more ``#REF!`` than it did, and each pivot table whose source went. What
held one before is not counted for it again, nor is what went with the cells.
"""

from __future__ import annotations

import io
import re
import zipfile
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass
from html import unescape

from xlcraft._errors import Notice
from xlcraft._refs import address, area

Cell = tuple[int, int]
Formulas = Mapping[str, Mapping[Cell, tuple[str | None, int | None]]]
Place = Callable[[str, Cell], tuple[str, Cell] | None]
"""Where a cell of a sheet is after the edit; ``None``: gone, or written over."""

CODE = "references.lost"
_REF = "#REF!"
NAMED = 1000
"""As many places as a notice lists."""
_TEXT = re.compile(r'"(?:[^"]|"")*"')
_CELL = re.compile(r"\$?[A-Za-z]{1,3}\$?\d{1,7}")
_NAME = re.compile(r"<(?:\w+:)?definedName\b([^>]*)>([^<]*)<")
_SERIES = re.compile(r"<(?:\w+:)?f>([^<]*)</(?:\w+:)?f>")
_FORMATS = re.compile(
    r"<(?:\w+:)?conditionalFormatting\b.*?</(?:\w+:)?conditionalFormatting>", re.S
)
_VALIDATIONS = re.compile(r"<(?:\w+:)?dataValidation\b.*?</(?:\w+:)?dataValidation>", re.S)
_RULE = re.compile(r"<(?:\w+:)?(?:formula|formula1|formula2)>(?:<xm:f>)?([^<]*)<")
_SPARKLINE = re.compile(r"<(?:\w+:)?sparkline>(.*?)<(?:\w+:)?sqref>([^<]*)<", re.S)
_DATA = re.compile(r"<(?:\w+:)?f>[^<]")
_SOURCE = re.compile(r"<(?:\w+:)?worksheetSource\b([^>]*)>")
_WHAT = {  # as a notice counts them
    "formulas": ("formula", "formulas"),
    "names": ("name", "names"),
    "charts": ("chart", "charts"),
    "conditional_formats": ("conditional format", "conditional formats"),
    "data_validations": ("data validation", "data validations"),
    "sparklines": ("sparkline", "sparklines"),
    "pivot_tables": ("pivot table's source", "pivot tables' sources"),
}


def errors(text: str) -> int:
    """How many ``#REF!`` a formula holds, its texts left out."""
    return _TEXT.sub("", text).count(_REF)


def _attr(attrs: str, name: str) -> str | None:
    m = re.search(rf"""(?:^|\s){name}\s*=\s*(?:"([^"]*)"|'([^']*)')""", attrs)
    return None if m is None else unescape(m[1] if m[1] is not None else m[2])


def _counts(cells: Mapping[Cell, tuple[str | None, int | None]]) -> dict[Cell, int]:
    """Each formula cell's ``#REF!``; a shared formula's cells have its first cell's."""
    first = {group: errors(text) for text, group in cells.values() if text}
    return {
        at: errors(text) if text else first.get(group, 0) for at, (text, group) in cells.items()
    }


@dataclass(frozen=True)
class _Parts:
    """The parts of a workbook that hold references outside its cells."""

    data: bytes

    def texts(self, pattern: str, holding: bytes = b"") -> dict[str, str]:
        """The parts whose names match ``pattern``, those alone that hold ``holding``."""
        with zipfile.ZipFile(io.BytesIO(self.data)) as z:
            found = ((n, z.read(n)) for n in z.namelist() if re.fullmatch(pattern, n))
            return {n: data.decode("utf-8", "replace") for n, data in found if holding in data}

    def names(self) -> dict[tuple[str, str | None], str]:
        """Each defined name's text by name and, for a sheet's own, its sheet."""
        out = {}
        for xml in self.texts(r"xl/workbook\w*\.xml").values():
            sheets = [_attr(a, "name") for a in re.findall(r"<(?:\w+:)?sheet\b([^>]*)>", xml)]
            for attrs, text in _NAME.findall(xml):
                name, local = _attr(attrs, "name") or "", _attr(attrs, "localSheetId")
                if name == "_xlnm._FilterDatabase":
                    continue
                within = local is not None and int(local) < len(sheets)
                out[name, sheets[int(local or 0)] if within else None] = unescape(text)
        return out

    def sparklines(self) -> dict[str, list[Cell]]:
        """Each sheet's cells of sparklines that have data."""
        out: dict[str, list[Cell]] = {}
        parts = self.texts(r"xl/worksheets/\w+\.xml", b"sparkline>")
        if not parts:
            return out
        (xml,) = self.texts(r"xl/workbook\w*\.xml").values()
        (rels,) = self.texts(r"xl/_rels/workbook\w*\.xml\.rels").values()
        targets = {
            _attr(a, "Id"): (_attr(a, "Target") or "").removeprefix("/xl/")
            for a in re.findall(r"<(?:\w+:)?Relationship\b([^>]*)>", rels)
        }
        for attrs in re.findall(r"<(?:\w+:)?sheet\b([^>]*)>", xml):
            rid = re.search(r"""\s\w+:id\s*=\s*["']([^"']*)""", attrs)
            found = _SPARKLINE.findall(parts.get(f"xl/{targets.get(rid[1])}", "")) if rid else []
            out[_attr(attrs, "name") or ""] = [
                area(ref)[:2] for data, ref in found if _DATA.search(data)
            ]
        return out

    def tables(self) -> set[str]:
        return {
            (_attr(a, "displayName") or "").casefold()
            for xml in self.texts(r"xl/tables/.*\.xml").values()
            for a in re.findall(r"<(?:\w+:)?table\b([^>]*)>", xml)
        }

    def sources(self) -> dict[str, tuple[str | None, str | None, str | None]]:
        """Each pivot cache's source by its part: the sheet, the range, the table or name."""
        out = {}
        for part, xml in self.texts(r"xl/pivotCache/pivotCacheDefinition\d*\.xml").items():
            m = _SOURCE.search(xml)
            if m is not None and _attr(m[1], "r:id") is None:
                out[part] = (_attr(m[1], "sheet"), _attr(m[1], "ref"), _attr(m[1], "name"))
        return out


def _rules(xml: str, kind: re.Pattern[str]) -> set[str]:
    """The distinct broken formulas of a sheet's rules of a kind, whatever else they read."""
    texts = (t for block in kind.findall(xml) for t in map(unescape, _RULE.findall(block)))
    return {_CELL.sub("A1", t) for t in texts if errors(t)}


def _series(xml: str) -> int:
    return sum(errors(unescape(text)) for text in _SERIES.findall(xml))


def found(
    before: bytes,
    after: bytes,
    cells_before: Formulas,
    cells_after: Formulas,
    place: Place,
    *,
    deleting: bool,
) -> tuple[dict[str, int], list[str], list[str]]:
    """How many of each kind (:data:`_WHAT`) the edit broke, its cells, and the caches orphaned.

    The last: the parts of the pivot caches whose source went.

    ``deleting``: the edit deletes cells, so a pivot table's source may go whole; a source moved
    onto is still there, with other values.
    """
    counts = dict.fromkeys(_WHAT, 0)
    cells: list[str] = []
    held: dict[tuple[str, Cell], int] = {}
    for sheet, formulas in cells_before.items():
        for at, n in _counts(formulas).items():
            to = place(sheet, at) if n else None
            if to is not None:
                held[to] = n
    for sheet, formulas in cells_after.items():
        for at, n in sorted(_counts(formulas).items()):
            if n > held.get((sheet, at), 0):
                counts["formulas"] += 1
                if len(cells) < NAMED:
                    cells.append(f"{quoted(sheet)}!{address(*at)}")
    old, new = _Parts(before), _Parts(after)
    names = old.names()
    broken = {n for n, text in new.names().items() if errors(text) > errors(names.get(n, ""))}
    counts["names"] = len(broken)
    charts = old.texts(r"xl/charts/chart\w*\.xml")
    for part, xml in new.texts(r"xl/charts/chart\w*\.xml").items():
        counts["charts"] += _series(xml) > _series(charts.get(part, ""))
    sheets = new.texts(r"xl/worksheets/\w+\.xml", _REF.encode())
    had = old.texts(r"xl/worksheets/\w+\.xml", _REF.encode()) if sheets else {}
    for part, xml in sheets.items():
        for key, kind in (("conditional_formats", _FORMATS), ("data_validations", _VALIDATIONS)):
            counts[key] += len(_rules(xml, kind) - _rules(had.get(part, ""), kind))
    # Excel keeps a sparkline whose data is all gone, without data (xlrecalc's capture
    # structure_sparklines): one that had data and has none now, or is gone, lost its cells. One
    # moved to another sheet goes with nothing lost to read: Excel drops it (the same capture)
    was = {
        n: [to for c in at if (to := place(n, c)) and to[0] == n]
        for n, at in old.sparklines().items()
    }
    if any(was.values()):
        left = {(n, c) for n, at in new.sparklines().items() for c in at}
        counts["sparklines"] = len({to for at in was.values() for to in at} - left)
    gone_names = old.tables() - new.tables() | {n.casefold() for n, _ in broken}
    kept = new.sources()
    orphans: list[str] = []
    for cache, (sheet_of, ref, name) in old.sources().items() if deleting else ():
        if cache not in kept:
            continue  # gone with its tables
        if name is not None:
            gone = name.casefold() in gone_names
        elif sheet_of is not None and ref is not None:
            r1, c1, r2, c2 = area(ref)
            corners = ((r1, c1), (r1, c2), (r2, c1), (r2, c2))
            gone = all(place(sheet_of, at) is None for at in corners)
        else:
            gone = False
        if gone:
            counts["pivot_tables"] += 1
            orphans.append(cache)
    return counts, cells, orphans


def quoted(sheet: str) -> str:
    if sheet.replace("_", "a").isalnum() and not sheet[0].isdigit():
        return sheet
    return "'" + sheet.replace("'", "''") + "'"


def notice(
    sheet: str | None, counts: Mapping[str, int], cells: Sequence[str], *,
    lost: str = "cells {it} read", error: str = _REF, orphaned: Sequence[str] = (),
) -> Notice:  # fmt: skip
    """The notice of an edit on ``sheet`` that broke ``counts``, the first at ``cells``.

    ``lost``: what they lost, ``{it}`` the pronoun; ``error``: what Excel shows for it;
    ``orphaned``: the pivot tables, by sheet and name, whose source went.
    """
    said = [f"{n} {_WHAT[k][n > 1]}" for k, n in counts.items() if n]
    total = sum(counts.values())
    what = said[0] if len(said) == 1 else f"{', '.join(said[:-1])} and {said[-1]}"
    # a pivot table keeps its source's address, and a sparkline is left without data
    shown = f" ({error})" if total > counts["pivot_tables"] + counts["sparklines"] else ""
    where = ""
    if cells:
        more = counts["formulas"] - 3
        where = f": {', '.join(cells[:3])}" + (f" and {more} more" if more > 0 else "")
    it = "it" if total == 1 else "they"
    tables = (
        f" (pivot tables {', '.join(orphaned)}: they can no longer refresh)" if orphaned else ""
    )
    context: dict[str, str | int | float] = dict(counts)
    if orphaned:
        context["pivot_table_names"] = ", ".join(orphaned)
    return Notice(
        CODE, "changed", f"{what} lost {lost.format(it=it)}{shown}{where}{tables}",
        sheet, tuple(cells[:NAMED]), total, context,
    )  # fmt: skip


_STRING = re.compile(r'"(?:[^"]|"")*"')


def readers(
    data: bytes, uses: Callable[[str, str], bool], sheets: Sequence[str] | None = None
) -> tuple[dict[str, int], list[str]]:
    """What in the workbook ``data`` reads something an edit takes away, as ``found`` counts it.

    ``uses(sheet, text)``: whether a formula's text on ``sheet`` (``""`` for a defined name),
    its strings left out, reads it. A shared formula counts each cell of its group, by its first
    cell's text. ``sheets``: the sheets whose cells and rules are looked at (all by default).
    """
    import io

    import xlio

    counts = dict.fromkeys(_WHAT, 0)
    cells: list[str] = []
    with xlio.open(io.BytesIO(data)) as book:
        for sheet in book:
            if sheets is not None and sheet.name not in sheets:
                continue
            masters: dict[int, bool] = {}
            held = list(sheet.formulas())
            for f in held:
                if f.formula.text is not None and f.formula.si is not None:
                    masters[f.formula.si] = uses(sheet.name, _STRING.sub("", f.formula.text))
            for f in held:
                text = f.formula.text
                hit = (
                    masters.get(f.formula.si, False) if text is None and f.formula.si is not None
                    else text is not None and uses(sheet.name, _STRING.sub("", text))
                )  # fmt: skip
                if hit:
                    counts["formulas"] += 1
                    if len(cells) < NAMED:
                        cells.append(f"{quoted(sheet.name)}!{address(f.row, f.column)}")
            for cf in sheet.conditional_formats:
                counts["conditional_formats"] += any(
                    uses(sheet.name, _STRING.sub("", t)) for r in cf.rules for t in r.formulas
                )
            for v in sheet.data_validations:
                counts["data_validations"] += any(
                    t is not None and uses(sheet.name, _STRING.sub("", t))
                    for t in (v.formula1, v.formula2)
                )
        for name in book.defined_names:
            counts["names"] += uses("", _STRING.sub("", name.text or ""))
    return counts, cells


def joined(held: Notice, later: Notice) -> Notice:
    """One notice for what two edits of a sheet broke."""
    counts = {k: int(held.context[k]) + int(later.context[k]) for k in _WHAT}
    tables = [
        t
        for n in (held, later)
        for t in str(n.context.get("pivot_table_names", "")).split(", ")
        if t
    ]
    return notice(
        held.sheet, counts, tuple(dict.fromkeys((*held.cells, *later.cells))),
        orphaned=list(dict.fromkeys(tables)),
    )  # fmt: skip
