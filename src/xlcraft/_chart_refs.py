"""Charts' references moved by a structural edit, through xlio's chart model (private module).

Every chart part (embedded, on a chart sheet, a newer kind's ``chartEx`` and the chart in its
fallback, and one no drawing shows, read by its name) has each of its references (``f``: series,
titles and labels read from cells; the ranges of ``c15`` extensions, ``sqref``) moved as a formula
on no sheet, as xlrecalc's ``structure.move`` moves one, and written back through
``xlio.edit.Package.chart``, which changes those elements alone.

A series' data the edit loses (its reference gains a ``#REF!``) takes the form Excel writes in a
chart it has not drawn, whichever sheet is shown (capture ``chart_undrawn``, both platforms):
categories become a multi-level reference (``multiLvlStrRef``) without a cache; other data keeps
its kind, with the cache of :func:`_lost_cache`. Excel's form for a chart it has drawn (one point
``1`` as values, categories moved into ``c15`` extensions) depends on its session, not on the
file, and is not written (``docs/differs.md``).
"""

from __future__ import annotations

import dataclasses
import io
import re
import zipfile
from collections.abc import Collection, Iterable

import xlio
from xlrecalc import structure

_CHART = re.compile(r"xl/charts/chart(?:Ex)?\d*\.xml")
_QUOTED = re.compile(r'"(?:[^"]|"")*"')


def chart_parts(names: Collection[str]) -> list[str]:
    """The chart parts among a package's part names."""
    return [n for n in names if _CHART.fullmatch(n)]


def shown(data: bytes, limits: xlio.ReadLimits | None = None) -> dict[str, list[xlio.Chart]]:
    """Each sheet's charts in ``data`` (a package's bytes), as its drawing shows them."""
    out: dict[str, list[xlio.Chart]] = {}
    seen: set[str] = set()
    with xlio.open(io.BytesIO(data), limits=limits) as book:
        for sheet in book:
            for chart in sheet.charts:
                if chart.part not in seen:
                    seen.add(chart.part)
                    out.setdefault(sheet.name, []).append(chart)
    return out


def drawn(book: xlio.Workbook) -> dict[str, list[str]]:
    """The chart parts each sheet's drawing names, found without reading the sheets' cells.

    A sheet's part names its drawing after its cells, so that :func:`shown` passes over them all;
    here its relationships give it.
    """
    out: dict[str, list[str]] = {}
    seen: set[str] = set()
    for sheet in book:
        for r in sheet.relationships:
            drawing = r.target_part
            if not r.type.endswith("/drawing") or drawing is None or drawing not in book.parts:
                continue
            written = book.parts.read(drawing)
            for held in book.parts.relationships(drawing):
                part = held.target_part
                if (
                    part is None or part in seen or part not in book.parts
                    or not _CHART.fullmatch(part) or f'"{held.id}"'.encode() not in written
                ):  # fmt: skip
                    continue
                seen.add(part)
                out.setdefault(sheet.name, []).append(part)
    return out


def names(book: xlio.Workbook, sheets: Iterable[str]) -> dict[str, str]:
    """The name of the object showing each chart part, on the sheets given."""
    return {
        c.part: c.frame.name for s in sheets for c in book.sheet(s).charts
        if c.frame is not None and c.frame.name
    }  # fmt: skip


def pivot_charts(data: bytes) -> dict[str, str]:
    """The pivot charts' parts in ``data``, shown by a drawing or not, and each one's source."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        parts = [n for n in chart_parts(z.namelist()) if b"pivotSource" in z.read(n)]
    if not parts:
        return {}
    with xlio.open(io.BytesIO(data)) as book:
        held = {p: book.chart(p).pivot_source for p in parts}
    return {p: source for p, source in held.items() if source is not None}


def unshown(
    data: bytes, shown: dict[str, list[xlio.Chart]], limits: xlio.ReadLimits | None = None
) -> list[xlio.Chart]:
    """The chart parts of ``data`` that no sheet's drawing shows, read by their names."""
    seen = {c.part for held in shown.values() for c in held}
    with xlio.open(io.BytesIO(data), limits=limits) as book:
        return [book.chart(p) for p in chart_parts(book.parts) if p not in seen]


def move(
    package: xlio.edit.Package,
    charts: dict[str, list[xlio.Chart]],
    made: structure.Edit,
    *,
    deleted: str | None = None,
    kept: Collection[tuple[str, str]] = (),
    unshown: Collection[xlio.Chart] = (),
    kept_parts: Collection[str] = (),
) -> None:
    """Move the references of ``charts`` (:func:`shown`) and of the ``unshown`` parts by ``made``.

    ``deleted``: a sheet the edit deletes, whose charts go with it. ``kept``: the pivot tables
    (sheet and name, case aside) the edit takes whole: the references of a pivot chart of one stay
    as stored, one of Excel's forms for a chart without caches (xlio's capture
    ``pivot_chart_unlink``); one with caches was given its last values before.
    ``unshown``: the chart parts no sheet's drawing shows (:func:`unshown`), moved the same way.
    ``kept_parts``: chart parts whose references stay as stored (pivot charts whose tables the
    edit removed first).
    """
    for sheet, held in charts.items():
        if sheet == deleted:
            continue
        for chart in held:
            if chart.pivot_source is not None and pivot_table(chart.pivot_source) in kept:
                continue
            if chart.part in kept_parts:
                continue
            _move_chart(package, chart, made)
    for chart in unshown:
        if chart.part in kept_parts:
            continue
        if chart.pivot_source is None or pivot_table(chart.pivot_source) not in kept:
            _move_chart(package, chart, made)


def move_parts(
    package: xlio.edit.Package,
    charts: dict[str, list[xlio.Chart]],
    parts: dict[str, str],
    made: structure.Edit,
) -> None:
    """Move by ``made`` the references of charts whose parts were made anew as they were stored.

    ``parts``: each chart part of ``charts`` (:func:`shown`), and its new one.
    """
    for held in charts.values():
        for chart in held:
            if chart.part in parts:
                _move_chart(package, dataclasses.replace(chart, part=parts[chart.part]), made)


def rename_sheet(
    package: xlio.edit.Package, data: bytes, parts: Collection[str], old: str, new: str
) -> None:
    """Make the references of the chart ``parts`` to the sheet ``old`` read ``new``."""
    renamed = structure.Edit.rename_sheet(old, new)
    with xlio.open(io.BytesIO(data)) as book:
        for part in parts:
            _move_chart(package, book.chart(part), renamed)


def errors(text: str) -> int:
    """How many ``#REF!`` a reference holds, texts in quotes left out."""
    return _QUOTED.sub("", text).count("#REF!")


def _lost_cache(source: xlio.ChartData, moved: str) -> xlio.NumCache | xlio.StrCache | None:
    """The cache Excel writes for a series' data that an edit lost, in a chart it has not drawn.

    A reference left one area of a sheet (``S!#REF!``) has none; one left no sheet (``#REF!``,
    its sheet deleted) or several areas has one point: ``1`` for numbers, under ``General``
    whatever format the cache had, ``#REF!`` for text (capture ``chart_undrawn``, its formatted
    cases too, both platforms).
    """
    if re.fullmatch(r"(?:'(?:[^']|'')+'|[^'!(),]+)!#REF!", moved):
        return None
    if source.type == "strRef":
        return xlio.StrCache(1, (xlio.CachePoint(0, "#REF!"),))
    return xlio.NumCache("General", 1, (xlio.CachePoint(0, "1", 1.0),))


def pivot_table(source: str) -> tuple[str, str]:
    """A pivot chart's ``pivotSource`` name (``[Book.xlsx]Sheet!PivotTable1``), as (sheet, name)."""
    at, _, name = source.rpartition("]")[2].rpartition("!")
    return at.strip("'").replace("''", "'").casefold(), name.casefold()


def _moved(text: str, made: structure.Edit) -> str:
    return structure.move(text, made, host=None, legacy=False) if text else text


def _move_chart(package: xlio.edit.Package, chart: xlio.Chart, made: structure.Edit) -> None:
    edited = package.chart(chart.part)
    done: set[str] = set()
    for series in chart.series:
        for source in (series.tx, series.cat, series.val, series.x_val, series.y_val,
                       series.bubble_size):  # fmt: skip
            if source is None or source.reference is None or source.type is None:
                continue
            new = _moved(source.reference, made)
            if new == source.reference:
                continue
            done.add(source.where)
            if errors(new) <= errors(source.reference):
                edited.set_reference(f"{source.where}/{source.type}/f", new)
            elif source is series.cat:
                edited.set_data(source.where, "multiLvlStrRef", reference=new)
            else:
                edited.set_data(source.where, source.type, reference=new,
                                cache=_lost_cache(source, new))  # fmt: skip
    for reference in chart.references:
        if any(reference.where.startswith(f"{w}/") for w in done):
            continue
        new = _moved(reference.text, made)
        if new != reference.text:
            edited.set_reference(reference.where, new)
