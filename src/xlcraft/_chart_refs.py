"""Charts' references moved by a structural edit, through xlio's chart model (private module).

Every chart a sheet's drawing shows (embedded, on a chart sheet, a newer kind's ``chartEx`` and
the chart in its fallback) has each of its references (``f``: series, titles and labels read from
cells, extensions included) moved as a formula on no sheet, as xlrecalc's ``structure.move`` moves
one, and written back through ``xlio.edit.Package.chart``, which changes those elements alone. The
ranges of ``c15`` extensions (``sqref``: a filtered series' full range, a lost reference's form),
which the model does not list, move the same way in the part's bytes, as do all the references of
a chart part no drawing shows.

A series' data the edit loses (its reference gains a ``#REF!``) takes the form Excel writes in a
chart it has not drawn, whichever sheet is shown (capture ``chart_undrawn``, both platforms):
categories become a multi-level reference (``multiLvlStrRef``) without a cache; other data keeps
its kind, with the cache of :func:`_lost_cache`. Excel's form for a chart it has drawn (one point
``1`` as values, categories moved into ``c15`` extensions) depends on its session, not on the
file, and is not written (``docs/differs.md``).
"""

from __future__ import annotations

import io
import re
from collections.abc import Collection
from html import escape, unescape

import xlio
from xlrecalc import structure

_CHART = re.compile(r"xl/charts/chart(?:Ex)?\d*\.xml")
_SQREF = re.compile(rb"(<((?:[\w.-]+:)?sqref)>)([^<]*)(</\2>)")
_QUOTED = re.compile(r'"(?:[^"]|"")*"')
_REFERENCE = re.compile(rb"(<((?:[\w.-]+:)?(?:f|sqref))>)([^<]*)(</\2>)")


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


def move(
    package: xlio.edit.Package,
    charts: dict[str, list[xlio.Chart]],
    made: structure.Edit,
    *,
    deleted: str | None = None,
    kept: Collection[tuple[str, str]] = (),
    unshown: Collection[str] = (),
) -> None:
    """Move the references of ``charts`` (:func:`shown`) and of the ``unshown`` parts by ``made``.

    ``deleted``: a sheet the edit deletes, whose charts go with it. ``kept``: the pivot tables
    (sheet and name, case aside) the edit takes whole: a pivot chart of one becomes a plain chart
    whose references stay as stored, Excel's form (xlio's capture ``pivot_chart_unlink``).
    ``unshown``: chart parts no sheet's drawing shows, which the model does not reach; their
    references move in the part's bytes.
    """
    for sheet, held in charts.items():
        if sheet == deleted:
            continue
        for chart in held:
            if chart.pivot_source is not None and _table(chart.pivot_source) in kept:
                continue
            _move_chart(package, chart, made)
    for part in unshown:
        old = package.read(part)
        new = _REFERENCE.sub(lambda m: _moved_element(m, made), old)
        if new != old:
            package.set(part, new)


def errors(text: str) -> int:
    """How many ``#REF!`` a reference holds, texts in quotes left out."""
    return _QUOTED.sub("", text).count("#REF!")


def _lost_cache(source: xlio.ChartData, moved: str) -> xlio.NumCache | xlio.StrCache | None:
    """The cache Excel writes for a series' data that an edit lost, in a chart it has not drawn.

    A reference left one area of a sheet (``S!#REF!``) has none; one left no sheet (``#REF!``,
    its sheet deleted) or several areas has one point: ``1`` for numbers, ``#REF!`` for text
    (capture ``chart_undrawn``, both platforms).
    """
    if re.fullmatch(r"(?:'(?:[^']|'')+'|[^'!(),]+)!#REF!", moved):
        return None
    if source.type == "strRef":
        return xlio.StrCache(1, (xlio.CachePoint(0, "#REF!"),))
    stored = source.cache
    code = stored.format_code if isinstance(stored, xlio.NumCache) else None
    return xlio.NumCache(code or "General", 1, (xlio.CachePoint(0, "1", 1.0),))


def _table(source: str) -> tuple[str, str]:
    """A pivot chart's ``pivotSource`` name (``[Book.xlsx]Sheet!PivotTable1``), as (sheet, name)."""
    at, _, name = source.rpartition("]")[2].rpartition("!")
    return at.strip("'").replace("''", "'").casefold(), name.casefold()


def _moved_element(m: re.Match[bytes], made: structure.Edit) -> bytes:
    text = unescape(m[3].decode("utf-8"))
    moved = _moved(text, made)
    if moved == text:
        return m[0]
    return m[1] + escape(moved, quote=False).encode("utf-8") + m[4]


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
    old = package.read(chart.part)
    written = _SQREF.sub(lambda m: _moved_element(m, made), old)
    if written != old:
        package.set(chart.part, written)
