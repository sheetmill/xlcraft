"""A workbook being edited: opening, creating, saving (private module)."""

from __future__ import annotations

import contextlib
import dataclasses
import datetime as dt
import io
import os
import re
import uuid
import warnings
import zipfile
from collections.abc import Callable, Iterator, Sequence
from dataclasses import dataclass
from pathlib import Path
from types import TracebackType
from typing import Any, BinaryIO, Literal, Self, TypeVar
from xml.sax.saxutils import unescape

import xlformat
import xlio
import xlio.edit
import xlrecalc
from xlrecalc import structure

from xlcraft import (
    _chart_caches,
    _chart_refs,
    _chart_view,
    _held,
    _lost,
    _pivot_stale,
    _pivot_view,
    _pivots,
    _reading,
    _slicer_edits,
    _slicers,
)
from xlcraft._blank import blank_workbook
from xlcraft._chart_add import ChartSeries, DataLabels
from xlcraft._chart_view import ChartAxis, ChartView
from xlcraft._errors import (
    EditNoticeWarning,
    Notice,
    RefusedError,
    UnsavedChangesWarning,
    UnsupportedError,
    joined,
)
from xlcraft._frames import frame_cells, new_sheet_name
from xlcraft._layout import Layout, LineSizes, sheet_format
from xlcraft._pivot_spec import UNCHANGED, Unchanged
from xlcraft._pivot_state import PivotState
from xlcraft._pivot_view import PivotTableView
from xlcraft._refs import MAX_COLUMN, MAX_ROW, PlatformName, address, area, cell_position
from xlcraft._sheet import Sheet, _frozen
from xlcraft._slicers import SlicerView, TimelineView
from xlcraft._structure import (
    _PIVOT_CACHE,
    Box,
    Lines,
    Paste,
    Plan,
    shape_block,
)
from xlcraft._styles import SheetState, file_spelling
from xlcraft._viewer import Viewer

__all__ = ["Recalculate", "SaveReport", "Workbook", "new", "open"]

_WORKSHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
_WORKSHEET_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"


# Parts a sheet's copy gets its own copy of: name pattern, content type (None: by extension).
_COPIED_PARTS = {
    "printerSettings": ("xl/printerSettings/printerSettings{}.{}", None),
    "comments": (
        "xl/comments{}.{}",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",
    ),
    "vmlDrawing": ("xl/drawings/vmlDrawing{}.{}", None),
    "threadedComment": (
        "xl/threadedComments/threadedComment{}.{}",
        "application/vnd.ms-excel.threadedcomments+xml",
    ),
}
_PLACEHOLDER_BOX = xlio.edit.NoteBox((1, 15, 0, 2, 3, 31, 4, 1), 59.25, 1.5, 108, 59.25)


_GUID = re.compile(rb"\{[0-9A-Fa-f]{8}-(?:[0-9A-Fa-f]{4}-){3}[0-9A-Fa-f]{12}\}")
_CREATION_ID = re.compile(rb'(<a16:creationId\b[^>]*?\sid=")\{[^"]+\}(")')
_DRAWING_TYPE = "application/vnd.openxmlformats-officedocument.drawing+xml"


def _ELEMENT(name: str) -> re.Pattern[bytes]:  # noqa: N802 - reads as a pattern's name
    """An element of ``name`` (any prefix), self-closed or to its end tag."""
    n = name.encode()
    return re.compile(
        rb"<(?:\w+:)?" + n + rb"\b[^>]*/>|<((?:\w+:)?)" + n + rb"\b.*?</\1" + n + rb">", re.S
    )


def _table_body(xml: bytes, ref: Box) -> Box:
    """A table's data rows across its columns: its range less its header and totals rows."""
    root = re.search(rb"<(?:\w+:)?table\b[^>]*>", xml)
    head = root[0] if root else b""
    header = re.search(rb'\sheaderRowCount="(\d+)"', head)
    totals = re.search(rb'\stotalsRowCount="(\d+)"', head)
    top = ref[0] + (int(header[1]) if header else 1)
    bottom = ref[2] - (int(totals[1]) if totals else 0)
    return (top, ref[1], bottom, ref[3])


def _new_guid() -> bytes:
    return b"{" + str(uuid.uuid4()).upper().encode() + b"}"


def _related_again(xml: bytes, ids: dict[str, str]) -> bytes:
    """``xml`` with each ``r:embed``, ``r:link`` and ``r:id`` given its new relationship id."""
    return re.sub(
        rb'(\br:(?:embed|link|id)=")([^"]+)(")',
        lambda m: m[1] + ids.get(m[2].decode(), m[2].decode()).encode() + m[3],
        xml,
    )


def _keep_person_ids(source: bytes, copied: bytes) -> bytes:
    """``copied`` with each thread's ``personId`` as ``source`` has it, in order."""
    people = iter(re.findall(rb'\spersonId="([^"]*)"', source))
    return re.sub(rb'(\spersonId=")[^"]*(")', lambda m: m[1] + next(people) + m[2], copied)


def _copyable_drawing(plan: Plan, drawing: str) -> bool:
    """A drawing whose objects relate to images and plain charts only (copied as parts).

    Not a pivot chart, a chart of Excel 2016's newer kinds, or one with parts of its own other
    than its style and colors: no capture shows their copies.
    """
    for _, kind, target, external in plan.rels(drawing):
        if external or _kind_of(kind) not in ("image", "chart"):
            return False
        if _kind_of(kind) == "chart" and (
            b"pivotSource>" in plan._pkg.read(target)
            or any(ext or _kind_of(k) not in _CHART_PARTS for _, k, _, ext in plan.rels(target))
        ):
            return False
    return True


# the parts a chart is copied with: their names and content types
_CHART_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
_CHART_PARTS = {
    "chartStyle": ("xl/charts/style{}.xml", "application/vnd.ms-office.chartstyle+xml"),
    "chartColorStyle": ("xl/charts/colors{}.xml", "application/vnd.ms-office.chartcolorstyle+xml"),
}
_CHART_SERIES_ID = re.compile(rb'(uniqueId val=")\{[^"]*\}(")')


def _kind_of(rel_type: str) -> str:
    return rel_type.rsplit("/", 1)[-1]


_T = TypeVar("_T")
Recalculate = Literal["excel", "full", "off"]
"""How formulas are recomputed when saving: ``"excel"`` what Excel would recompute after the
same edits, ``"full"`` every formula (Excel's Calculate Full), ``"off"`` none."""

OnNotice = Callable[[Notice], object] | Literal["ignore"] | None
IfSheetExists = Literal["error", "new", "replace", "overlay"]
_RECALCULATE = ("excel", "full", "off")


@dataclass(frozen=True, slots=True)
class SaveReport:
    """What :meth:`Workbook.save` wrote and did."""

    path: Path
    """The file written."""
    notices: tuple[Notice, ...]
    """What the edits and the save did differently from Excel, or left for Excel to do."""
    recalculation: xlrecalc.Report | None
    """What the recalculation could not compute; ``None`` with ``recalculate="off"``."""


def _has_charts(data: bytes) -> bool:
    """Whether a package's bytes hold a chart part."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return bool(_chart_refs.chart_parts(z.namelist()))


def _io_limits(limits: xlrecalc.ReadLimits | None) -> xlio.ReadLimits | None:
    """The limits for reading, from the fields xlrecalc's limits share with xlio's."""
    if limits is None:
        return None
    names = {f.name for f in dataclasses.fields(xlio.ReadLimits)}
    shared = {
        f.name: getattr(limits, f.name) for f in dataclasses.fields(limits) if f.name in names
    }
    return xlio.ReadLimits(**shared)


class Workbook:
    """A workbook being edited. Use :func:`xlcraft.open` or :func:`xlcraft.new` to get one.

    Edits are made in memory, each in full or not at all, and reads see them; nothing is written
    until :meth:`save`, which writes the whole result at once. Leaving a ``with`` block closes
    the workbook without saving.

    This is not :class:`xlrecalc.Workbook`, the formula engine's workbook, which computes values;
    this one edits a file as Excel would, and uses that engine to recompute what an edit changes.
    One workbook is used from one thread at a time.
    """

    def __init__(
        self,
        package: xlio.edit.Package | None = None,
        source: str | os.PathLike[str] | BinaryIO | None = None,
        *,
        platform: PlatformName = None,
        regional_settings: xlformat.RegionalSettings | None = None,
        limits: xlrecalc.ReadLimits | None = None,
        quirks: xlrecalc.Quirks | None = None,
        on_notice: OnNotice = None,
        closing: contextlib.ExitStack | None = None,
        author: str = "",
        refit_rows: bool = True,
        refit_columns: bool = True,
        fill_table_columns: bool = True,
        now: dt.datetime | None = None,
    ) -> None:
        self.refit_rows = refit_rows
        self.refit_columns = refit_columns
        self.fill_table_columns = fill_table_columns
        self._units: Layout | None = None
        self._spread: dict[tuple[str, int, int], str] = {}
        """Formulas written out of a shared one since the package was read (:meth:`_unshare`)."""
        self._base: bytes | None = None
        """The bytes the package edits, where it is not the file opened."""
        self._reads_source = isinstance(source, str | os.PathLike)
        """Whether the package reads its parts from the file opened, by its path."""
        self._closing = closing
        self._author = author
        self._now = now
        self._package = package
        self._source = source
        self._viewer = Viewer.of(platform, regional_settings)
        self._platform = self._viewer.platform
        self._limits = limits
        self._quirks = quirks
        self._on_notice = on_notice
        self._notices: list[Notice] = []
        # chart parts of pivot charts whose tables the structural edit under way removed first
        self._unlinked: set[str] = set()
        # changes of charts' data waiting in the package: xlio takes one of an element until it
        # is written
        self._charts_waiting = False
        self._deleting: str | None = None  # the sheet a deletion under way empties first
        self._sheets: dict[str, Sheet] = {}
        self._date1904: bool | None = None
        self._number_formats: dict[int, tuple[int | str, bool]] | None = None
        self._protection_state: list[xlio.WorkbookProtection | None] | None = None
        self._snapshot: tuple[xlrecalc.Workbook, bytes] | None = None
        self._tables: list[tuple[str, bytes]] | None = None
        self._opened: bytes | None = None
        """The file as opened, where it holds pivot tables or charts (:mod:`xlcraft._pivot_stale`,
        :mod:`xlcraft._chart_caches`)."""
        self._untouched = True
        self._unsaved = False  # an edit since the last save
        self._sources_read: dict[tuple[Sheet, str], _pivot_stale.Read] = {}
        """What a pivot table read of its source in this session, by its sheet and name."""

    # Internals the sheets use ----------------------------------------------------------------

    @property
    def _pkg(self) -> xlio.edit.Package:
        """The package being edited."""
        if self._package is None:
            raise ValueError("the workbook is closed")
        return self._package

    @property
    def _read_limits(self) -> xlio.ReadLimits | None:
        """What reading the package may cost, as xlio takes it."""
        return _io_limits(self._limits)

    @property
    def date1904(self) -> bool:
        """Whether the workbook counts dates from 1904."""
        if self._date1904 is None:
            self._date1904 = self._pkg.date1904
        return self._date1904

    def _edited(self) -> None:
        """Note that an edit was made: the next read takes a new snapshot."""
        self._snapshot = None
        self._unsaved = True
        if self._untouched:
            self._untouched = False
            if self._source is not None:
                data = _bytes_of(self._source)
                if _pivot_stale.has_pivots(self._pkg) or _has_charts(data):
                    self._opened = data

    def _engine_snapshot(self) -> tuple[xlrecalc.Workbook, bytes]:
        """The formula engine over the edited workbook, and the edited package's bytes.

        Taken at the first read after an edit and kept until the next edit; the engine computes
        what a read needs, as :meth:`save` would.
        """
        if self._snapshot is None:
            engine, buffer = self._engine("excel")
            self._snapshot = (engine, buffer.getvalue())
        return self._snapshot

    @property
    def platform(self) -> PlatformName:
        """Which Excel the workbook's edits and reads follow."""
        return self._platform

    @property
    def regional_settings(self) -> xlformat.RegionalSettings:
        """The regional settings the workbook's edits and reads follow, every field filled in.

        Those given to :func:`xlcraft.open` or :func:`xlcraft.new`, resolved for
        :attr:`platform`; the platform's en-US where none were given.
        """
        return self._viewer.regional_settings

    def _format_info(self) -> dict[int, tuple[int | str, bool]]:
        """Each cell format's number format (a built-in id or a code) and quote prefix."""
        if self._number_formats is None:
            with self._unshared(self._pkg.workbook) as book:
                self._number_formats = {
                    i: (f.number_format or f.number_format_id, f.quote_prefix)
                    for i, f in enumerate(book.styles.cell_formats)
                }
        return self._number_formats

    def _number_format_of(self, style: int) -> int | str:
        """Cell format ``style``'s number format: a built-in format's id, or a code."""
        return self._format_info().get(style, (0, False))[0]

    def _quote_prefix_of(self, style: int) -> bool:
        """Whether cell format ``style`` marks its text as entered after an apostrophe."""
        return self._format_info().get(style, (0, False))[1]

    def _is_general(self, style: int) -> bool:
        """Whether cell format ``style`` has the General number format."""
        code = self._number_format_of(style)
        return code == 0 or (isinstance(code, str) and code.strip().lower() == "general")

    def _note_format(
        self,
        style: int,
        base: int,
        number_format: str | int | None,
        quote_prefix: bool | None = None,
    ) -> None:
        """Record cell format ``style``, made from ``base`` with the changes given."""
        info = self._format_info()
        code, prefix = info.get(base, (0, False))
        info[style] = (
            code if number_format is None else number_format,
            prefix if quote_prefix is None else quote_prefix,
        )

    def _layout_units(self) -> Layout:
        """A layout of the first sheet, for its Normal font's units (read once)."""
        if self._units is None:
            buffer = io.BytesIO()
            self._write_to(buffer)
            name = self._pkg.sheet_names[0]
            self._units = Layout(buffer.getvalue(), name, self._platform)
        return self._units

    def _notice(self, notice: Notice) -> None:
        """Report ``notice`` as the workbook was asked to."""
        if self._on_notice == "ignore":
            return
        if self._on_notice is not None:
            self._on_notice(notice)
            return
        for k, held in enumerate(self._notices):
            if notice.code == _lost.CODE and (held.code, held.sheet) == (notice.code, notice.sheet):
                self._notices[k] = _lost.joined(held, notice)
                return
            # what several edits of pivot tables or slicers report stays one a code and sheet
            if notice.code.startswith(("pivot.", "slicer.")) and (held.code, held.sheet) == (
                notice.code, notice.sheet
            ):  # fmt: skip
                self._notices[k] = joined(held, notice)
                return
        self._notices.append(notice)

    # Sheets ----------------------------------------------------------------------------------

    @property
    def sheets(self) -> tuple[Sheet, ...]:
        """The sheets that hold cells, in tab order."""
        return tuple(self[name] for name in self._pkg.sheet_names)

    def __getitem__(self, name: str) -> Sheet:
        """The sheet named ``name`` (in any case, as Excel matches names).

        Raises:
            KeyError: No sheet has that name.
        """
        for actual in self._pkg.sheet_names:
            if actual.casefold() == name.casefold():
                if actual not in self._sheets:
                    self._sheets[actual] = Sheet(self, actual)
                return self._sheets[actual]
        raise KeyError(name)

    def create_sheet(
        self,
        name: str | None = None,
        *,
        before: str | None = None,
        after: str | None = None,
        activate: bool = True,
    ) -> Sheet:
        """Add a sheet, as Excel's New Sheet button (+) does, and return it.

        By default the sheet goes after the active one, as the + button puts it (xlio places a
        sheet given no place before the active one, as Excel's object model does), and takes
        Excel's name: the first ``SheetN`` no sheet has. It becomes the active sheet, alone in
        the selection, as in Excel, unless ``activate`` is false. Its defaults (row height,
        descent, base width) are Excel's for the workbook's Normal font on its platform.

        Raises:
            KeyError: ``before`` or ``after`` names no sheet.
            ValueError: A name Excel refuses (empty, past 31 characters, holding a bracket, a
                colon, an asterisk, a question mark or a slash, starting or ending with an
                apostrophe, ``History``), one a sheet has in any case, or both ``before`` and
                ``after``.
        """
        position = self._place(None, before, after)
        sheet = self._pkg.book.create_sheet(
            name,
            position=position,
            sheet_format=sheet_format(self._layout_units()),
        )
        if activate:
            self._pkg.book.set_active_sheet(sheet.name)
        self._edited()
        return self[sheet.name]

    def add_chart_sheet(
        self,
        name: str,
        kind: str,
        data: str | None = None,
        *,
        before: str | None = None,
        after: str | None = None,
        activate: bool = True,
        series: Sequence[ChartSeries] | None = None,
        series_in: Literal["rows", "columns"] | None = None,
        grouping: str | None = None,
        title: str | None = "auto",
        legend: str | None = "auto",
        category_axis: ChartAxis | None = None,
        value_axis: ChartAxis | None = None,
        secondary_axis: ChartAxis | None = None,
        x_axis: ChartAxis | None = None,
        y_axis: ChartAxis | None = None,
        gap_width: int | None = None,
        overlap: int | None = None,
        vary_colors: bool | None = None,
        markers: bool | None = None,
        smooth: bool | None = None,
        lines: bool | None = None,
        data_labels: DataLabels | None = None,
        hole_size: int | None = None,
    ) -> str:
        """Add a chart sheet showing a new chart, and return the sheet's name.

        Route: the chart :meth:`Sheet.add_chart` makes, then Chart Design > Move Chart > New sheet
        (xlio's capture ``chart_features``, ``chart_sheet``, both platforms). The sheet goes
        before the active one, as Excel puts it, and becomes active unless ``activate`` is false.
        :attr:`charts` reads its chart, whose ``name`` there is ``None``.

        Args:
            name: The sheet's name (Excel's own are ``Chart1``, ``Chart2``).
            kind: As :meth:`Sheet.add_chart` takes it.
            data: The range, with its sheet (``"Data!A1:C8"``); or ``series``, each reference
                with its sheet.
            before: The sheet it goes before, or
            after: the sheet it goes after.
            activate: Make it the active sheet.
            series: As :meth:`Sheet.add_chart` takes it.
            series_in: As :meth:`Sheet.add_chart` takes it.
            grouping: As :meth:`Sheet.add_chart` takes it.
            title: As :meth:`Sheet.add_chart` takes it.
            legend: As :meth:`Sheet.add_chart` takes it.
            category_axis: As :meth:`Sheet.add_chart` takes it.
            value_axis: As :meth:`Sheet.add_chart` takes it.
            secondary_axis: As :meth:`Sheet.add_chart` takes it.
            x_axis: As :meth:`Sheet.add_chart` takes it.
            y_axis: As :meth:`Sheet.add_chart` takes it.
            gap_width: As :meth:`Sheet.add_chart` takes it.
            overlap: As :meth:`Sheet.add_chart` takes it.
            vary_colors: As :meth:`Sheet.add_chart` takes it.
            markers: As :meth:`Sheet.add_chart` takes it.
            smooth: As :meth:`Sheet.add_chart` takes it.
            lines: As :meth:`Sheet.add_chart` takes it.
            data_labels: As :meth:`Sheet.add_chart` takes it.
            hole_size: As :meth:`Sheet.add_chart` takes it.

        Raises:
            KeyError: ``before``, ``after`` or a reference names no sheet.
            ValueError: A reference without its sheet; a name Excel refuses or a sheet has
                (:meth:`create_sheet`); both ``before`` and ``after``; what
                :meth:`Sheet.add_chart` refuses so.
            RefusedError: ``chart.data``, as :meth:`Sheet.add_chart`.
            UnsupportedError: ``chart.feature``, as :meth:`Sheet.add_chart`. Nothing is changed.
        """
        references = [data] if data is not None else [
            r for s in series or () for r in (s.values, s.categories, s.x_values) if r is not None
        ]  # fmt: skip
        for reference in references:
            if "!" not in reference:
                raise ValueError(f"a chart sheet has no cells: name the sheet of {reference!r}")
        sheets, active, _ = self._tabs()
        if before is None and after is None:
            before = active
        place = self._place(None, before, after)
        beside = sheets[place] if place < len(sheets) else None

        def insert(template: bytes) -> xlio.edit.AddedChart:
            if beside is None:
                return self._pkg.add_chart_sheet(template, name=name, after=sheets[-1])
            return self._pkg.add_chart_sheet(template, name=name, before=beside)

        self[self._pkg.sheet_names[0]]._insert_chart(insert, kind, data, {
            "series": series,
            "series_in": series_in,
            "grouping": grouping,
            "title": title,
            "legend": legend,
            "category_axis": category_axis,
            "value_axis": value_axis,
            "secondary_axis": secondary_axis,
            "x_axis": x_axis,
            "y_axis": y_axis,
            "gap_width": gap_width,
            "overlap": overlap,
            "vary_colors": vary_colors,
            "markers": markers,
            "smooth": smooth,
            "lines": lines,
            "data_labels": data_labels,
            "hole_size": hole_size,
        })  # fmt: skip
        if activate:
            self._pkg.book.set_active_sheet(name)
        self._edited()
        return name

    def _tabs(self) -> tuple[list[str], str, dict[str, str]]:
        """Every sheet's name in tab order, the active sheet's, and each one's state."""
        with self._unshared(self._pkg.workbook) as book:
            names = [s.name for s in book.sheets]
            states = {s.name: str(s.state) for s in book.sheets}
            views = book.views
            active = views[0].active_tab if views else 0
        return names, names[min(active, len(names) - 1)], states

    def _tab(self, name: str) -> str:
        """The name, as the workbook spells it, of a worksheet or a chart sheet."""
        for actual in self._tabs()[0]:
            if actual.casefold() == name.casefold():
                return actual
        raise KeyError(name)

    def _worksheet(self, name: str, what: str) -> str:
        """A worksheet's name as the workbook spells it; ``what`` is refused of a chart sheet."""
        actual = self._tab(name)
        if actual not in self._pkg.sheet_names:
            raise UnsupportedError(
                "chart.feature", f"{actual!r} is a chart sheet, and xlcraft does not {what} one "
                "yet: nothing was changed", sheet=actual,
            )  # fmt: skip
        return actual

    def _place(self, moving: str | None, before: str | None, after: str | None) -> int:
        """The position (as xlio counts it) for a sheet put before or after another."""
        if before is not None and after is not None:
            raise ValueError("give before or after, not both")
        names, active, _ = self._tabs()
        if moving is not None:
            names.remove(moving)
        anchor = before if before is not None else after
        if anchor is None:
            if moving is not None:
                raise ValueError("give before or after")
            return names.index(active) + 1  # after the active sheet, as the + button does
        found = next((n for n in names if n.casefold() == anchor.casefold()), None)
        if found is None:
            raise KeyError(anchor)
        return names.index(found) + (1 if after is not None else 0)

    # Structural edits ------------------------------------------------------------------------

    def _rebase(self) -> bytes:
        """Write every pending change into the parts: the package re-read from its own bytes.

        A structural edit works on whole parts, so the sheets' pending cell changes and the
        refits Excel would already have made go in first.
        """
        for sheet in self._sheets.values():
            sheet._refit()
        buffer = io.BytesIO()
        self._write_to(buffer)
        return self._reopen(buffer.getvalue())

    def _write_to(self, buffer: io.BytesIO) -> None:
        """Write the package, its pending edits in it, to ``buffer``, empty so far."""

        def write() -> None:
            buffer.seek(0)
            buffer.truncate()
            self._pkg.save_to(buffer)

        self._unshared(write)

    def _unshared(self, write: Callable[[], _T]) -> _T:
        """Do ``write``, a write of the package, with no shared formula left without its first cell.

        A formula filled down is kept once, in its first cell, and the others point there. Where
        an edit replaces that cell the others are written out, each with its own formula, the one
        it had. xlio says as it writes which cell still points to it.
        """
        while True:
            try:
                return write()
            except xlio.PackageError as exc:
                found = _SHARED_LEFT.match(str(exc))
                if found is None:
                    raise
                self._unshare(found[1], int(found[2]), found[3])

    def _unshare(self, part: str, group: int, named: str) -> None:
        """Write out the cells of a shared formula's group, but those an edit replaced.

        ``named``: one xlio names, which no edit replaced.
        """
        name = next(n for n in self._pkg.sheet_names
                    if self._pkg.sheet(n).part.lstrip("/") == part.lstrip("/"))  # fmt: skip
        data = self._base if self._base is not None else _bytes_of(self._source)
        with xlio.open(io.BytesIO(data), limits=_io_limits(self._limits)) as book:
            sheet = book.sheet(name)
            group_cells = {(f.row, f.column) for f in sheet.formulas() if f.formula.si == group}
            cells = {
                (c.row, c.column): c.value
                for c in sheet.cells()
                if (c.row, c.column) in group_cells
            }
        engine = xlrecalc.load(
            io.BytesIO(data), limits=self._limits, recalc_on_load="off",
            platform=self._platform,
        )  # fmt: skip
        writer, edited = self._pkg.sheet(name), self[name].edited
        for at, value in cells.items():
            if at in edited and address(*at) != named:
                continue
            text = engine.formula(f"{_quoted(name)}!{address(*at)}")
            if text is not None:
                formula = xlrecalc.file_formula(text)
                writer.set_formula(*at, formula, value=value)
                self._spread[name, *at] = formula

    def _reopen(self, data: bytes) -> bytes:
        """Edit the package ``data`` from now on (xlio reads the sheets' list on opening)."""
        if self._closing is None:
            self._closing = contextlib.ExitStack()
        self._reads_source = False
        self._charts_waiting = False
        self._base = data
        self._spread = {}
        self._package = self._closing.enter_context(
            xlio.edit.open(
                io.BytesIO(data),
                limits=_io_limits(self._limits),
                platform=self._platform,
                builtin_formats=self._viewer.currency_codes,
            )
        )
        self._units = None
        self._tables = None
        return data

    def _table_parts(self) -> list[tuple[str, bytes]]:
        """Every table part of the workbook with its sheet's name, read once per package."""
        if self._tables is None:
            package = self._pkg
            self._tables = [
                (name, package.read(target))
                for name in package.sheet_names
                for _, kind, target, external in package.relationships(package.sheet(name).part)
                if not external and kind.endswith("/table") and package.exists(target)
            ]
        return self._tables

    def _formula_cells(
        self, data: bytes
    ) -> dict[str, dict[tuple[int, int], tuple[str | None, int | None]]]:
        """Each sheet's formula cells: text (``None``: a shared formula's dependent), group."""
        out: dict[str, dict[tuple[int, int], tuple[str | None, int | None]]] = {}
        with xlio.open(io.BytesIO(data), limits=_io_limits(self._limits)) as book:
            for sheet in book.sheets:
                if sheet.kind != "worksheet":
                    continue
                out[sheet.name] = {
                    (f.row, f.column): (f.formula.text, f.formula.si) for f in sheet.formulas()
                }
        return out

    def _structural(
        self,
        edit: Any,
        *,
        sheet: str | None,
        lines: Lines | None = None,
        renamed: tuple[str, str] | None = None,
        deleted: str | None = None,
    ) -> None:
        """Make a structural edit on every part it changes, then on xlcraft's own state.

        Refusals (Excel's, and the parts xlcraft cannot move yet) come before any change.
        """
        data = self._rebase()
        plan = Plan(self._pkg, data, _io_limits(self._limits))
        self._unlinked = set()
        if lines is not None and sheet is not None:
            plan.check_lines(sheet, edit)
            taken = plan.whole_pivots(sheet, lines)
            if taken:  # Excel removes them first, as Clear All (capture pivot_whole)
                what = "its rows" if lines.rows else "its columns"
                self[sheet]._remove_pivots(None, f"{what}, deleted", names=taken)
                data = self._rebase()
                plan = Plan(self._pkg, data, _io_limits(self._limits))
        if deleted is not None:
            data, plan = self._empty_for_deletion(deleted, data, plan)
        named = renamed[0] if renamed else deleted
        if named is not None:
            plan.check_naming(named, "renaming it" if renamed else "deleting it")
        gone = plan.deleted_parts(deleted) if deleted is not None else []
        made, cells, tables = plan.made(edit, sheet or deleted, deleting=deleted is not None)
        before = self._formula_cells(data)
        plan.apply(
            made, cells, tables, edited=sheet, deleted=deleted, made_lines=lines is not None,
            platform=self._platform, unlinked=self._unlinked,
        )  # fmt: skip
        self._unlinked = set()
        if deleted is not None:
            self._pkg.remove(plan.part_of(deleted))
            for part in gone:
                if self._pkg.exists(part):
                    self._pkg.remove(part)
        if sheet is not None and lines is not None and lines.count > 0:
            self._take_formats(data, sheet, lines)
        if sheet is not None and lines is not None and not lines.whole:
            self._keep_covered_formats(data, sheet, lines)
        if self._pkg.exists("xl/calcChain.xml"):
            self._pkg.remove("xl/calcChain.xml")  # its cells have moved
        buffer = io.BytesIO()
        self._write_to(buffer)
        after = self._formula_cells(self._reopen(buffer.getvalue()))
        self._after_structural(
            made, before, after, sheet=sheet, lines=lines, renamed=renamed, deleted=deleted
        )
        if deleted is not None or (lines is not None and lines.count < 0):

            def place(name: str, at: tuple[int, int]) -> tuple[str, tuple[int, int]] | None:
                if name == deleted:
                    return None
                to = lines.cell(*at) if lines is not None and name == sheet else at
                return None if to is None else (name, to)

            self._note_lost(data, buffer.getvalue(), before, after, place, deleted or sheet or "")

    def _empty_for_deletion(self, sheet: str, data: bytes, plan: Plan) -> tuple[bytes, Plan]:
        """Remove what a sheet's deletion takes before the sheet goes.

        Its slicers and timelines, as Delete takes each, then its pivot tables, as Clear All over
        each.

        Capture ``pivot_whole`` (both platforms): the sheet's tables go, their caches where nothing
        else reads them; the sheet takes its slicer and the slicer's cache. Deleting a sheet whose
        slicer also filters another sheet's table, Excel's menu route takes the slicer and its
        cache, the other table kept (the object model's route stopped Excel on both platforms).
        """
        found: list[SlicerView | TimelineView] = [v for v in self.slicers if v.sheet == sheet]
        found += [v for v in self.timelines if v.sheet == sheet]
        if not plan.pivots(sheet) and not found:
            return data, plan
        plan.check_naming(sheet, "deleting it")
        self._deleting = sheet
        try:
            self._remove_for_deletion(sheet, found)
        finally:
            self._deleting = None
        data = self._rebase()
        return data, Plan(self._pkg, data, _io_limits(self._limits))

    def _remove_for_deletion(self, sheet: str, found: Sequence[SlicerView | TimelineView]) -> None:
        for view in found:  # first, so that a cache they alone read goes with its last table
            if isinstance(view, SlicerView):
                self.delete_slicer(view.name)
            else:
                self.delete_timeline(view.name)
        self[sheet]._remove_pivots(None, "its sheet, deleted")

    def _note_lost(
        self,
        data: bytes,
        edited: bytes,
        before: _lost.Formulas,
        after: _lost.Formulas,
        place: _lost.Place,
        sheet: str,
        *,
        deleting: bool = True,
    ) -> None:
        """Report what the edit of ``sheet`` left reading cells that are gone."""
        counts, cells, orphans = _lost.found(data, edited, before, after, place, deleting=deleting)
        tables = []
        if orphans:  # the tables on each cache whose source went, named
            with xlio.open(io.BytesIO(edited), limits=_io_limits(self._limits)) as book:
                tables = [
                    f"{_lost.quoted(s.name)}!{t.name}" for s in book for t in s.pivot_tables
                    if t.cache.part in orphans
                ]  # fmt: skip
        if any(counts.values()):
            self._notice(_lost.notice(sheet, counts, cells, orphaned=tables))

    def _keep_covered_formats(self, data: bytes, sheet: str, lines: Lines) -> None:
        """Write again the formatted empty cells of merges that shifted cells cut.

        Unmerged, each cell the merge covered keeps its format, where it went (capture
        ``insert_formats``, ``cells_down``, both platforms); xlrecalc leaves the empty ones out.
        """
        merges = Layout(data, sheet, self._platform).merges
        if not merges:
            return
        with xlio.open(io.BytesIO(data), limits=_io_limits(self._limits)) as book:
            formats = book.styles.cell_formats
            stored = {
                (c.row, c.column): c.style for c in book.sheet(sheet).cells()
                if c.style and c.style < len(formats) and formats[c.style] != formats[0]
            }  # fmt: skip
        kept = {
            at: style for (row, column), style in stored.items()
            if (at := lines.cell(row, column)) not in (None, (row, column)) and any(
                r1 <= row <= r2 and c1 <= column <= c2 and (row, column) != (r1, c1)
                for r1, c1, r2, c2 in merges
            )
        }  # fmt: skip
        if not kept:
            return
        buffer = io.BytesIO()
        self._write_to(buffer)
        rows = [r for r, _ in kept]
        with xlio.open(buffer, limits=_io_limits(self._limits)) as book:
            cells = book.sheet(sheet).cells(f"A{min(rows)}:XFD{max(rows)}")
            held = {(c.row, c.column) for c in cells}
        writer = self._pkg.sheet(sheet)
        for (row, column), style in kept.items():
            if (row, column) not in held:
                writer.set_style(row, column, style)

    def _take_formats(self, data: bytes, sheet: str, lines: Lines) -> None:
        """Give inserted rows, columns or cells the formats of those before them.

        As Excel gives them (capture ``insert_formats``, both platforms): rows take the row above's
        style and its cells' formats (its custom height is xlrecalc's); columns the column at
        the left's style, its width if it is of its own and the column shows, and its cells'
        formats; cells those of the cells above, or at their left. The first row or column takes
        none. A merge that whole rows or columns extend holds a cell in each of them, with its
        first cell's format (capture ``structure_notes``). Cells inserted in a table are its own
        edit's. ``data``: the workbook before the edit.
        """
        source = lines.at - 1
        if source < 1:
            return
        layout = Layout(data, sheet, self._platform)
        with xlio.open(io.BytesIO(data), limits=_io_limits(self._limits)) as book:
            held = book.sheet(sheet)
            stored = {(c.row, c.column): c.style for c in held.cells()}
            boxes = [area(t.ref) for t in held.tables]
            columns = {
                n: c for c in held.columns for n in range(c.min, min(c.max, layout.last_column) + 1)
            }
            columns |= {c.min: c for c in held.columns if c.min > layout.last_column}
            beside = next((c for c in held.columns if c.min <= source <= c.max), None)
            rows = dict(held.rows)
            formats = book.styles.cell_formats

        def own(row: int, column: int) -> int:
            """The style a cell without a record shows there: its row's, else its column's."""
            line = rows.get(row)
            if line is not None and line.style is not None:
                return line.style
            found = columns.get(column)
            return found.style or 0 if found is not None else 0

        def differ(one: int, other: int) -> bool:
            """Whether two styles are two formats (a file may hold one format twice)."""
            return one != other and (
                max(one, other) >= len(formats) or formats[one] != formats[other]
            )

        writer = self._pkg.sheet(sheet)
        new = range(lines.at, lines.at + lines.count)
        if not lines.whole:
            assert lines.span is not None
            lo, hi = lines.span
            for r1, c1, r2, c2 in boxes:
                along = (c1, c2) if lines.rows else (r1, r2)
                across = (r1, r2) if lines.rows else (c1, c2)
                if along[0] <= hi and lo <= along[1] and across[0] <= lines.at <= across[1] + 1:
                    return
            for k in range(lo, hi + 1):
                at = (source, k) if lines.rows else (k, source)
                style = stored.get(at, own(*at))
                for n in new:
                    # what the place shows now: its row and column stay
                    to = (n, k) if lines.rows else (k, n)
                    if differ(style, own(*to)):
                        writer.set_style(*to, style)
            return
        if lines.rows:
            line = rows.get(source)
            if line is not None and line.style is not None:
                writer.set_rows(new[0], new[-1], xlio.edit.RowChange(style=line.style))
        elif beside is not None:
            wide = beside.custom_width and not beside.hidden and beside.raw_width is not None
            if wide or beside.style:
                # without a width of its own, the sheet's default one, as Excel writes it
                default = layout.file_width(layout.dialog_width_of(None))
                writer.set_columns(new[0], new[-1], xlio.edit.ColumnChange(
                    width=float(beside.raw_width or 0) if wide else default, custom_width=wide,
                    style=beside.style or None,
                ))  # fmt: skip
        for (row, column), style in stored.items():
            if (row if lines.rows else column) != source:
                continue
            # the new line shows what the one before it would, its style taken with the rest
            plain = own(row, column)
            if differ(style, plain):
                for n in new:
                    writer.set_style(*((n, column) if lines.rows else (row, n)), style)
        for r1, c1, r2, c2 in layout.merges:
            if (r1 if lines.rows else c1) < lines.at <= (r2 if lines.rows else c2):
                first = stored.get((r1, c1), 0)
                cut = range(c1, c2 + 1) if lines.rows else range(r1, r2 + 1)
                for n in new:
                    for k in cut:
                        writer.set(*((n, k) if lines.rows else (k, n)), None, style=first)

    def _sort(
        self,
        sheet: str,
        box: tuple[int, int, int, int],
        order: Sequence[int],
        *,
        by_columns: bool,
        state: xlio.SortState,
    ) -> None:
        """Rearrange the lines of ``box`` (``order[i]`` lands at line ``i``) as Data > Sort does.

        Excel's refusals and what xlcraft does not sort yet come before any change; then every
        part xlrecalc's sort edit changes, the sheet's sort state, and xlcraft's own records.
        """
        data = self._rebase()
        plan = Plan(self._pkg, data, _io_limits(self._limits))
        edit = structure.Edit.sort(sheet, box, order, by_columns=by_columns)
        tables = plan.tables(sheet)
        reason = structure.refusal(
            edit, self._pkg.read(plan.sheets[sheet]), [d for _, d in tables], plan.pivots(sheet)
        )
        if reason is not None:
            raise RefusedError(reason.code, f"Excel makes no such edit: {reason}", sheet=sheet)
        in_table: tuple[str, tuple[int, int, int, int]] | None = None
        for target, kind, code in (
            *((t, "table", "sort.table_partial") for t, _ in tables),
            *((p, "pivot table", "sort.pivot_table") for p in plan.pivot_parts(sheet)),
        ):
            xml = self._pkg.read(target)
            found = re.search(rb'<(?:\w+:)?(?:table|location)\b[^>]*?\sref="([^"]+)"', xml)
            if found is None:
                continue
            t1, u1, t2, u2 = area(found[1].decode())
            if not (t1 <= box[2] and box[0] <= t2 and u1 <= box[3] and box[1] <= u2):
                continue
            if code == "sort.table_partial" and not by_columns:
                body = _table_body(xml, (t1, u1, t2, u2))
                if box == body:
                    in_table = (target, (t1, u1, t2, u2))
                    continue  # the table's whole body, as a person sorts a table
                if t1 <= box[0] and box[2] <= t2 and u1 <= box[1] and box[3] <= u2:
                    raise UnsupportedError(
                        "sort.table", f"the sorted cells are part of the table "
                        f"{found[1].decode()}, of which Excel sorts the whole body: nothing was "
                        "changed", sheet=sheet,
                    )  # fmt: skip
            raise UnsupportedError(
                code, f"the sorted cells meet a {kind} ({found[1].decode()}), which xlcraft "
                "does not sort yet: nothing was changed", sheet=sheet,
            )  # fmt: skip
        if in_table is not None and any(c.sort_by != "value" for c in state.conditions):
            raise UnsupportedError(
                "sort.color_key", "a table sorted by color or icon is not captured: nothing was "
                "changed", sheet=sheet,
            )  # fmt: skip
        made, cells, moved = plan.made(edit, sheet)
        plan.apply(
            made,
            cells,
            moved,
            edited=sheet,
            notes_moved=True,
            platform=self._platform,
            charts=False,
        )
        if in_table is None:
            self._pkg.sheet(sheet).set_sort_state(state)
        else:
            # a person's sort of a table: the table's own sort state, each key the table's
            # column from its header down as the filter button writes it, none on the sheet
            # (capture table_sort, Windows: keys_az and button)
            target, (t1, _, _, _) = in_table
            named = re.search(rb'\sdisplayName="([^"]+)"', self._pkg.read(target))
            assert named is not None
            last = area(state.ref)[2]
            keys = tuple(
                dataclasses.replace(c, ref=f"{c.ref.rstrip('0123456789')}{t1}:"
                                           f"{c.ref.rstrip('0123456789')}{last}")
                for c in state.conditions
            )  # fmt: skip
            self._pkg.sheet(sheet).set_table_sort_state(
                unescape(named[1].decode()), dataclasses.replace(state, conditions=keys)
            )
        if self._pkg.exists("xl/calcChain.xml"):
            self._pkg.remove("xl/calcChain.xml")  # its cells have moved
        buffer = io.BytesIO()
        self._write_to(buffer)
        after = self._formula_cells(self._reopen(buffer.getvalue()))
        self[sheet]._after_sort(box, order, by_columns)
        for name, cells_of in after.items():
            # values moved: any formula may read them
            self[name].marked.update(cells_of)
        self._number_formats = None
        self._edited()

    def _check_table_names(self, sheet: str, table: str) -> None:
        """Refuse where a part that names the table's columns cannot follow them yet."""
        plan = Plan(self._pkg, self._rebase(), _io_limits(self._limits))
        plan.check_naming(table, f"renaming a column of {sheet!r}'s")

    def _table_edit(self, edit: Any, sheet: str, table: str, *, column: bool = False) -> None:
        """Convert or rename a table, or rename one of its columns, on every part it changes.

        Excel's refusals and the parts xlcraft does not rewrite for a table (a pivot cache, a
        slicer, a query table that names it) come before any change; then every sheet's
        formulas, every table part's column and total formulas, and the defined names follow
        (xlrecalc's table edits, capture ``structure_table_names`` there, both platforms).
        """
        data = self._rebase()
        plan = Plan(self._pkg, data, _io_limits(self._limits))
        part = plan.sheets[sheet]
        tables = {name: plan.tables(name) for name in plan.sheets}
        names = [
            m.decode() for parts in tables.values() for _, xml in parts
            for m in _TABLE_NAME.findall(xml)
        ]  # fmt: skip
        reason = structure.refusal(
            edit, self._pkg.read(part), [d for _, d in tables[sheet]], plan.pivots(sheet),
            workbook=self._pkg.read(self._pkg.workbook_part), table_names=names,
        )  # fmt: skip
        if reason is not None:
            raise RefusedError(reason.code, f"Excel makes no such edit: {reason}", sheet=sheet)
        plan.check_naming(table, "the table's edit")
        if not column:  # a pivot table takes new names as it refreshes
            for name in plan.names:
                if _PIVOT_CACHE.fullmatch(name) and _built_from(self._pkg.read(name), table):
                    raise plan.unsupported(
                        "structure.pivotCacheDefinition", sheet,
                        f"the table's edit would change {name}",
                    )  # fmt: skip
        made, cells = structure.effective_edit(edit, [d for _, d in tables[sheet]])
        moved = [
            (target, xml, structure.edit_table(xml, made))
            for parts in tables.values() for target, xml in parts
        ]  # fmt: skip
        before = self._formula_cells(data)
        plan.apply(made, cells, moved, edited=sheet, platform=self._platform)
        buffer = io.BytesIO()
        self._write_to(buffer)
        after = self._formula_cells(self._reopen(buffer.getvalue()))
        self._after_structural(
            made, before, after, sheet=sheet, lines=None, renamed=None, deleted=None
        )
        held = self._sheets.get(sheet)
        if held is not None:
            held.marked.update(_cell_places(cells))

    def _copy_chart(self, plan: Plan, part: str) -> str:
        """Copy a chart part with its style and colors parts, each series with a new id."""
        own = self._pkg.free_name("xl/charts/chart{}.xml")
        data = _CHART_SERIES_ID.sub(lambda m: m[1] + _new_guid() + m[2], self._pkg.read(part))
        self._pkg.add(own, data, _CHART_TYPE)
        ids = {}
        for rid, kind, target, _ in plan.rels(part):
            name, content_type = _CHART_PARTS[_kind_of(kind)]
            beside = self._pkg.free_name(name)
            self._pkg.add(beside, self._pkg.read(target), content_type)
            ids[rid] = self._pkg.relate(own, beside, kind)
        return own

    def _paste(self, kind: str, sheet: str, box: Box, to_sheet: str, target: Box) -> None:
        """Copy (``kind`` ``"copy"``) or move the cells of ``box`` onto ``target``, as Excel pastes.

        ``target`` is the destination as selected (merges it touches included): a whole multiple
        of the block's size is filled with it, any other size takes it once at its top-left
        (captures ``copy_accept``, both platforms, both routes).
        """
        rows, columns = box[2] - box[0] + 1, box[3] - box[1] + 1
        down, across = target[2] - target[0] + 1, target[3] - target[1] + 1
        repeat = (1, 1)
        if kind == "copy" and down % rows == 0 and across % columns == 0:
            repeat = (down // rows, across // columns)
        to = (target[0], target[1])
        tiles = [
            (to[0] + i * rows, to[1] + j * columns,
             to[0] + (i + 1) * rows - 1, to[1] + (j + 1) * columns - 1)
            for i in range(repeat[0]) for j in range(repeat[1])
        ]  # fmt: skip
        data = self._rebase()
        plan = Plan(self._pkg, data, _io_limits(self._limits))
        if to[0] + rows - 1 > MAX_ROW or to[1] + columns - 1 > MAX_COLUMN:
            raise RefusedError(
                "range.off_grid", "Excel makes no such edit: the cells pasted run past the grid",
                sheet=sheet,
            )  # fmt: skip
        other = None if to_sheet == sheet else to_sheet
        # tables the block holds whole are copied anew, as Excel pastes them (one paste only)
        copies = plan.table_copies(sheet, box) if kind == "copy" else {}
        if copies and repeat != (1, 1):
            raise RefusedError(
                "copy.table_repeated",
                "Excel makes no such edit: a block holding a table pasted onto several of its "
                "sizes (capture table_copy_repeat)",
                sheet=sheet,
            )  # fmt: skip
        if kind == "copy":
            renames = {old: new for old, (new, _, _) in copies.items()}
            edit = structure.Edit.copy_range(
                sheet, box, to, to_sheet=other, repeat=repeat, tables=renames or None
            )
        else:
            edit = structure.Edit.move_range(sheet, box, to, to_sheet=other)
        paste = Paste(plan, kind, sheet, box, to_sheet, tiles, self._platform)
        handled = paste.handled(bool(copies))
        paste.check(edit, handled=handled)
        # notes, threads and drawings copied as xlio copies them, onto cells whose notes and
        # threads go first (a note on a cell written over goes: capture structure_copy)
        by_copy = "copy.threaded_comments" in handled
        if by_copy and paste.notes_written_over():
            writer = self._pkg.sheet(to_sheet)
            for tile in tiles:
                writer.clear_notes(*tile)
            data = self._rebase()  # a new package: read it after
            plan = Plan(self._pkg, data, _io_limits(self._limits))
            paste = Paste(plan, kind, sheet, box, to_sheet, tiles, self._platform)
        if not by_copy and paste.notes_needed():
            # the other sheet gets its notes parts as xlio writes them, through a placeholder
            # on the target's first cell, which the paste writes over
            self._pkg.sheet(to_sheet).set_note(*to, "", box=_PLACEHOLDER_BOX)
            rebased = self._rebase()  # a new package: read it after
            plan = Plan(self._pkg, rebased, _io_limits(self._limits))
            paste = Paste(plan, kind, sheet, box, to_sheet, tiles, self._platform)
        whole_rows = (box[1], box[3]) == (1, MAX_COLUMN)
        whole_columns = (box[0], box[2]) == (1, MAX_ROW)
        layout = Layout(data, sheet, self._platform) if whole_rows or whole_columns else None
        moved_lines = None
        if kind == "move" and layout is not None:
            moved_lines = _own_lines(data, sheet, box, whole_rows)
            first = box[0] if whole_rows else box[1]
            count = (box[2] if whole_rows else box[3]) - first + 1
            start = to[0] if whole_rows else to[1]
            overlap = start <= first + count - 1 and first <= start + count - 1
            if moved_lines and (overlap or to_sheet != sheet):
                raise UnsupportedError(
                    "copy.line_sizes",
                    "whole rows or columns moved with their own sizes onto themselves or to "
                    "another sheet, which is not captured: nothing was changed",
                    sheet=sheet,
                )  # fmt: skip
        made, cells = structure.effective_edit(edit, [d for _, d in plan.tables(sheet)])
        paste.apply(made, cells, notes=not by_copy)
        writer = self._pkg.sheet(to_sheet)
        for name, (new, down, right) in copies.items():
            writer.copy_table(sheet, name, name=new, row=to[0] + down, column=to[1] + right)
        sizes = LineSizes(data, self._platform)
        source = address(box[0], box[1]) + ":" + address(box[2], box[3])
        for tile in tiles if kind == "copy" else []:
            down, right = tile[0] - box[0], tile[1] - box[1]
            if by_copy:
                writer.copy_comments(
                    sheet, source, rows=down, columns=right,
                    column_width=sizes.column_width, row_height=sizes.row_height,
                )  # fmt: skip
        if "copy.drawing" in handled:
            charts = paste.copy_drawings(self._pkg)
            if kind == "move":  # a cut's references follow the cells, in the chart moved too
                _chart_refs.move_parts(self._pkg, plan.charts, charts, made)
        if kind == "copy" and layout is not None:
            self._copy_sizes(layout, box, tiles, to_sheet, whole_rows)
        if moved_lines:
            # the lines go back to the defaults, then the destination takes the source's (xlio
            # joins a set after a reset of the same lines)
            writer = self._pkg.sheet(sheet)
            _reset_lines(writer, moved_lines, box, to, whole_rows)
            _set_lines(writer, moved_lines, box, to, whole_rows)
        if self._pkg.exists("xl/calcChain.xml"):
            self._pkg.remove("xl/calcChain.xml")  # its cells have moved
        buffer = io.BytesIO()
        self._write_to(buffer)
        before = self._formula_cells(data) if kind == "move" else {}
        after = self._formula_cells(self._reopen(buffer.getvalue()))
        for name, held in self._sheets.items():
            held._after_paste(made, kind, box, sheet, to_sheet, tiles, here=name)
        for name, cells_of in after.items():
            # cells written or moved: any formula may read them (a whole column, a name)
            self[name].marked.update(cells_of)
        self._number_formats = None
        self._edited()
        # header cells written, and for a move those left empty: they name their columns
        # (captures overwrites, overwrites_2 and overwrites_8, both platforms)
        settled: dict[str, list[Box]] = {}
        if "copy.table_growth" in handled:
            settled.setdefault(to_sheet, []).extend(tiles)
        if kind == "move":
            settled.setdefault(sheet, []).append(box)
        for name, boxes in settled.items():
            self[name]._settle_pasted(boxes)
        if kind == "move":
            down, right = to[0] - box[0], to[1] - box[1]

            def place(name: str, at: tuple[int, int]) -> tuple[str, tuple[int, int]] | None:
                if name == sheet and _within(at, box):
                    return to_sheet, (at[0] + down, at[1] + right)
                return None if name == to_sheet and _within(at, tiles[0]) else (name, at)

            self._note_lost(data, buffer.getvalue(), before, after, place, to_sheet, deleting=False)

    def _copy_sizes(
        self, layout: Layout, box: Box, tiles: list[Box], to_sheet: str, rows: bool
    ) -> None:
        """Whole rows or columns copied take the source's sizes set by hand.

        Capture ``copy_accept``: row 3's height and column C's width, both platforms.
        """
        writer = self._pkg.sheet(to_sheet)
        first = box[0] if rows else box[1]
        for tile in tiles:
            start = tile[0] if rows else tile[1]
            if rows:
                for n, row in layout.rows.items():
                    if box[0] <= n <= box[2] and row.custom_height and row.height is not None:
                        height = xlio.edit.RowChange(height=row.height, custom_height=True)
                        writer.set_rows(start + n - first, start + n - first, height)
            else:
                for n, column in layout.columns.items():
                    if box[1] <= n <= box[3] and column.custom and column.file_width is not None:
                        change = xlio.edit.ColumnChange(
                            width=column.file_width, custom_width=True, best_fit=column.best_fit
                        )
                        writer.set_columns(start + n - first, start + n - first, change)

    def _after_structural(
        self,
        made: Any,
        before: dict[str, dict[tuple[int, int], tuple[str | None, int | None]]],
        after: dict[str, dict[tuple[int, int], tuple[str | None, int | None]]],
        *,
        sheet: str | None,
        lines: Lines | None,
        renamed: tuple[str, str] | None,
        deleted: str | None,
    ) -> None:
        """Bring xlcraft's own state up to the edit: sheets renamed or gone, places moved.

        Formula cells to recompute: after rows, columns or cells moved or a sheet deleted, every
        one; after a rename, each one whose text changed.
        """
        if renamed is not None:
            old, new = renamed
            moving = self._sheets.pop(old, None)
            if moving is not None:
                moving._name = new
                self._sheets[new] = moving
        if deleted is not None:
            gone_sheet = self._sheets.pop(deleted, None)
            if gone_sheet is not None:
                gone_sheet._deleted = True
        for name, held in self._sheets.items():
            held._after_structural(made, lines if name == sheet else None)
        everything = lines is not None or deleted is not None
        for name, cells in after.items():
            held = self[name]
            if everything:
                # cells moved or deleted: any formula may read them (a whole column, a name)
                held.marked.update(cells)
                continue
            old_name = renamed[0] if renamed is not None and name == renamed[1] else name
            old_cells = before.get(old_name, {})
            changed_groups = {
                group for at, (text, group) in cells.items()
                if group is not None and text is not None and old_cells.get(at) != (text, group)
            }  # fmt: skip
            for at, (text, group) in cells.items():
                if old_cells.get(at) != (text, group) or group in changed_groups:
                    held.marked.add(at)
        self._number_formats = None
        self._edited()

    def _rename(self, name: str, new_name: str) -> None:
        actual = self._tab(name)
        names, _, _ = self._tabs()
        _check_sheet_name(new_name, [n for n in names if n != actual])
        if new_name == actual:
            return
        edit = structure.Edit.rename_sheet(actual, new_name)
        self._structural(edit, sheet=None, renamed=(actual, new_name))

    def _delete(self, name: str) -> None:
        actual = self._tab(name)
        names, active, states = self._tabs()
        if states[actual] == "visible" and not any(
            v == "visible" for n, v in states.items() if n != actual
        ):
            raise RefusedError(
                "sheets.last_visible",
                f"{actual!r} is the last visible sheet, which Excel does not delete",
                sheet=actual,
            )
        edit = structure.Edit.delete_sheet(actual, names)
        self._structural(edit, sheet=None, deleted=actual)
        if actual == active:
            place = names.index(actual)
            later = [n for n in names[place + 1 :] if states[n] == "visible"]
            earlier = [n for n in reversed(names[:place]) if states[n] == "visible"]
            self._pkg.book.set_active_sheet((later or earlier)[0])
            self._edited()

    # Tables ----------------------------------------------------------------------------------

    def _table_sheet(self, table_name: str) -> Sheet:
        """The sheet holding the table ``table_name`` (in any case: names are the workbook's)."""
        self._rebase()
        wanted = str(table_name).casefold()
        with self._unshared(self._pkg.workbook) as book:
            for sheet in book.sheets:
                if sheet.kind == "worksheet" and any(
                    t.name.casefold() == wanted for t in sheet.tables
                ):
                    return self[sheet.name]
        raise ValueError(f"no table {table_name!r} in the workbook")

    def convert_to_range(self, table_name: str) -> None:
        """Turn a table back into plain cells, as Convert to Range does; the cells stay.

        Route: Table Design > Convert to Range (Windows), the list object's ``convert to range``
        (Mac), capture ``table_accept``. The table goes; its cells keep their values and take
        the table style's look into their own formats, beneath what they set themselves, as
        Excel writes it (xlio's ``Table.cell_formats`` and ``Styles.table_format``, capture
        ``table_convert`` there, both platforms).

        Every formula naming the table (on any sheet, in its own cells, in another table's
        column or total formulas and in defined names) names the cells instead, as Excel
        rewrites them: the sheet named and every part absolute, a this-row reference the
        formula's own row (``S!$C3``) (xlrecalc's ``Edit.convert_to_range``, capture
        ``structure_table_names`` there, both platforms). Text naming it
        (``INDIRECT("Tb[Amount]")``) stays.

        Raises:
            ValueError: No table of that name (in any case) in the workbook.
            UnsupportedError: ``table.convert``: a table of another kind (a query table, an XML
                map's) or with formats of its own (``dxfId``); ``structure.*``: a part xlcraft
                does not rewrite names the table (a pivot cache, a slicer, a query): nothing
                is changed.
        """
        self._table_sheet(table_name)._convert_to_range(table_name)

    def rename_table(self, table_name: str, new_name: str) -> None:
        """Rename a table, as Table Design's Table Name box does.

        Every structured reference to it, on every sheet, in every table's column and total
        formulas and in defined names, names it ``new_name``; text naming it stays (xlrecalc's
        ``Edit.rename_table``, capture ``structure_table_names`` there, both platforms).

        Raises:
            ValueError: No table of that name in the workbook, or an empty new name.
            RefusedError: ``table.name_invalid``: a name Excel does not take (a cell's
                reference, a space, a leading digit, past 255 characters);
                ``table.name_taken``: another table or a defined name has it, ignoring case
                (a rename changing only the case included, which Excel does not make).
        """
        self._table_sheet(table_name)._rename_table(table_name, new_name)

    def rename_table_column(self, table_name: str, column: str, new_name: str) -> None:
        """Rename a table's column, as typing its name into the header cell does.

        The header cell holds ``new_name`` and every structured reference to the column follows,
        escaped as needed, the table's own column and total formulas included (xlrecalc's
        ``Edit.rename_table_column``, capture ``structure_table_names`` there, both platforms).

        Raises:
            ValueError: No table of that name in the workbook, or no such column in it.
            RefusedError: ``table.column_taken``: another column has the name, ignoring case
                (Excel would keep it and rename the other); ``table.column_empty``: an empty
                name (Excel would name the column ``Column1``).
        """
        self._table_sheet(table_name)._rename_table_column(table_name, column, new_name)

    def rename_sheet(self, old: str, new: str) -> None:
        r"""Rename a sheet, a chart sheet too, as Excel does; every reference to it follows.

        Route: the tab's Rename (Format > Sheet > Rename) and the object model's
        ``Worksheet.Name`` give the same results (capture ``structure_ui``, both platforms) but
        where xlcraft departs from the menu route: the rename box takes 31 characters, silently
        dropping the 32nd typed, and on Windows it also drops the characters a name cannot hold
        (``a:b`` becomes ``ab``) and a leading ``'``, where the Mac's box refuses the name.
        xlcraft refuses such a name, as the object model does, so that the name given is never
        changed without a word.

        Formulas on every sheet, defined names, conditional formats and data validation that
        name the sheet are rewritten with the new name, quoted where it needs quotes. A change
        of case only is a rename too.

        Raises:
            KeyError: No sheet ``old`` (sheet names match without regard to case).
            RefusedError: A name Excel refuses (``sheets.name_invalid``: empty, longer than 31
                characters, holding one of ``: \ / ? * [ ]``, starting or ending with ``'``,
                or ``History`` in any case), or one another sheet has in any case
                (``sheets.name_taken``).
            UnsupportedError: A part naming the sheet that xlcraft does not rewrite yet (a
                slicer, a query table, ...): nothing is changed.
        """
        self._rename(old, new)

    def delete_sheet(self, name: str) -> None:
        """Delete a sheet, a chart sheet too, as Excel does; references to it become ``#REF!``.

        A chart sheet goes with its chart, and the only worksheet can go where a chart sheet is
        left (capture ``chart_sheets``, both platforms).

        Excel asks before it deletes a sheet, and says nothing of the formulas elsewhere that read
        it. Here the notice ``references.lost`` counts them, as for :meth:`Sheet.delete_rows`,
        and names the pivot tables whose source the sheet held: Excel keeps them, and they can no
        longer refresh (capture ``overwrites_5``).

        Route: Edit > Sheet > Delete Sheet (confirmed) and the object model's
        ``Worksheet.Delete`` give the same results (capture ``structure_ui``, both platforms).

        Its defined names go with it but for those Excel keeps as the workbook's; the parts
        only it used (its tables, notes, drawings) go too. If it was the active sheet, the next
        visible sheet after it becomes active, or the last visible one before it, as in Excel.
        Its pivot tables go (notice ``pivot.lost``), with its slicers and timelines (captures
        ``pivot_whole`` and ``pivot_slicer_sheet``, both platforms).

        Raises:
            KeyError: No such sheet.
            RefusedError: It is the last visible sheet (``sheets.last_visible``).
            UnsupportedError: A part naming the sheet that xlcraft does not rewrite yet: nothing
                is changed.
        """
        self._delete(name)

    def copy_sheet(
        self,
        name: str,
        *,
        before: str | None = None,
        after: str | None = None,
        activate: bool = True,
    ) -> Sheet:
        """Copy a sheet before or after another, as Excel copies it, and return the copy.

        As the object model's ``Worksheet.Copy`` with ``Before`` or ``After`` makes it (capture
        ``copy_accept``, both platforms); Move or Copy with Create a copy makes the same copy.
        One of ``before`` and ``after`` is required: with neither, Excel's object model copies
        the sheet into a new workbook, which xlcraft does not make.

        The copy is named as Excel names it, the name then `` (2)`` (or the next free number),
        and becomes the active sheet unless ``activate`` is false. Its cells, formats, merges,
        notes, threaded comments, pictures, shapes and charts, conditional formats, validation and
        layout are the sheet's; its formulas that name the sheet read the copy; its own defined
        names, and the workbook's names that read the sheet, are copied for it, each reading the
        copy. Its tables are made anew, named as Excel names a copy (``Sales`` to ``Sales3``),
        and the copy's formulas name them; threads, notes and drawings keep their places and
        take new ids (capture ``sheet_copy_parts``, both platforms). Its charts keep their names
        and read the copy where they read the sheet (capture ``chart_copy``, both platforms).
        Nothing else changes.

        Raises:
            KeyError: No such sheet, or no sheet ``before`` or ``after``.
            ValueError: Neither or both of ``before`` and ``after``.
            UnsupportedError: ``chart.feature``: a chart sheet. The sheet holds a part xlcraft
                does not copy yet (``copy.pivot_table``; ``copy.drawing`` for a pivot chart, a
                chart of Excel 2016's newer kinds, or an object related to anything but an image
                or a chart), or its copy's name would need shortening
                (``copy.sheet_name``): nothing is changed.
        """
        actual = self._worksheet(name, "copy")
        names, _, _ = self._tabs()
        if before is None and after is None:
            raise ValueError("give before or after: the sheet's place among the tabs")
        position = self._place(None, before, after)
        new = self._copy_name(actual, names)
        data = self._rebase()
        plan = Plan(self._pkg, data, _io_limits(self._limits))
        part = plan.sheets[actual]
        # tables are made anew, named as Excel names a copy's (capture sheet_copy_parts)
        copies = plan.table_copies(actual, (1, 1, MAX_ROW, MAX_COLUMN))
        renames = {old: copy for old, (copy, _, _) in copies.items()} or None
        probe = structure.Edit.copy_sheet(actual, new, [*names, new], tables=renames)
        threads = [
            self._pkg.read(t) for _, k, t, ext in plan.rels(part)
            if not ext and _kind_of(k) == "threadedComment"
        ]  # fmt: skip
        reason = structure.refusal(
            probe, self._pkg.read(part), [d for _, d in plan.tables(actual)],
            plan.pivots(actual), threaded_comments=threads[0] if threads else None,
            handled={"copy.table", "copy.threaded_comments"},
        )  # fmt: skip
        if reason is not None:
            raise UnsupportedError(
                reason.code, f"{reason}, which xlcraft does not copy yet: nothing was changed",
                sheet=actual,
            )  # fmt: skip
        copied: list[tuple[str, str, str, bool]] = []
        for rid, kind, target, external in plan.rels(part):
            k = _kind_of(kind)
            if k == "table" and not external:
                continue  # made anew by copy_table
            copyable = ("printerSettings", "image", "comments", "vmlDrawing", "threadedComment")
            if external or k in copyable or (k == "drawing" and _copyable_drawing(plan, target)):
                copied.append((rid, kind, target, external))
                continue
            code = {"threadedComment": "threaded_comments"}.get(k, k)
            raise UnsupportedError(
                f"copy.{code}", f"the sheet holds {target}, which xlcraft does not copy yet: "
                "nothing was changed", sheet=actual,
            )  # fmt: skip
        order = [*names[:position], new, *names[position:]]
        made = structure.Edit.copy_sheet(actual, new, order, tables=renames)
        # The copy's part: the source's XML given for the copy's name, its formulas reading the
        # copy, its ignored errors dropped, as Excel's copy writes it (xlrecalc's call order).
        xml = structure.edit_sheet(self._pkg.read(part), made, sheet=new, edited=False)
        xml = re.sub(rb'\stabSelected="(?:1|true)"', b"", xml)
        xml = re.sub(rb"<tableParts\b.*?</tableParts>|<tableParts\b[^>]*/>", b"", xml, flags=re.S)
        # a thread copied takes a new id, its placeholder note's author and id with it; every
        # note a new revision id; a drawing's objects new creation ids (capture sheet_copy_parts)
        fresh: dict[bytes, bytes] = {}
        for _, kind, target, external in copied:
            if not external and _kind_of(kind) == "threadedComment":
                for guid in re.findall(rb'<(?:\w+:)?threadedComment\b[^>]*?\sid="(\{[^"]+\})"',
                                       self._pkg.read(target)):  # fmt: skip
                    fresh[guid] = _new_guid()
        target_part = self._pkg.free_name("xl/worksheets/sheet{}.xml")
        self._pkg.add(target_part, b"", _WORKSHEET_TYPE)
        ids = {}
        copied_charts: list[str] = []
        for rid, kind, target, external in copied:
            k = _kind_of(kind)
            if not external and k in _COPIED_PARTS:
                pattern, content_type = _COPIED_PARTS[k]
                extension = target.rpartition(".")[2]
                own = self._pkg.free_name(pattern.format("{}", extension))
                data_of = self._pkg.read(target)
                if k == "vmlDrawing":
                    data_of = self._fresh_shape_ids(data_of, plan.names)
                elif k in ("comments", "threadedComment"):
                    data_of = _GUID.sub(lambda m: fresh.get(m[0]) or _new_guid(), data_of)
                    if k == "threadedComment":  # the persons' ids stay
                        data_of = _keep_person_ids(self._pkg.read(target), data_of)
                self._pkg.add(own, data_of, content_type)
                target = own
            elif not external and k == "drawing":
                own = self._pkg.free_name("xl/drawings/drawing{}.xml")
                data_of = _CREATION_ID.sub(
                    lambda m: m[1] + _new_guid() + m[2], self._pkg.read(target)
                )
                self._pkg.add(own, b"", _DRAWING_TYPE)
                root = re.search(rb"<(?:\w+:)?wsDr\b[^>]*>", data_of)
                if root is not None and b"xmlns:a=" in root[0]:  # as Excel writes the copy's frame
                    data_of = re.sub(
                        rb"<((?:[\w.-]+:)?cNvGraphicFramePr)\s*/>",
                        rb"<\1><a:graphicFrameLocks/></\1>", data_of,
                    )  # fmt: skip
                images = {}
                for image_rid, image_kind, image, image_external in plan.rels(target):
                    if _kind_of(image_kind) == "chart":
                        image = self._copy_chart(plan, image)
                        copied_charts.append(image)
                    images[image_rid] = self._pkg.relate(
                        own, image, image_kind, external=image_external
                    )
                data_of = _related_again(data_of, images)
                self._pkg.set(own, data_of)
                target = own
            ids[rid] = self._pkg.relate(target_part, target, kind, external=external)
        xml = re.sub(
            rb'(\br:id=")([^"]+)(")',
            lambda m: (
                m.group(1) + ids.get(m.group(2).decode(), m.group(2).decode()).encode() + m.group(3)
            ),
            xml,
        )
        self._pkg.set(target_part, xml)
        workbook_rel = self._pkg.relate(self._pkg.workbook_part, target_part, _WORKSHEET_REL)
        book = self._pkg.read(self._pkg.workbook_part)
        self._pkg.set(
            self._pkg.workbook_part,
            structure.edit_workbook(book, made, relationship=workbook_rel),
        )
        buffer = io.BytesIO()
        self._write_to(buffer)
        self._reopen(buffer.getvalue())
        if copied_charts:  # their references to the sheet name the copy (capture chart_copy)
            _chart_refs.rename_sheet(self._pkg, buffer.getvalue(), copied_charts, actual, new)
        if copies:
            writer = self._pkg.sheet(new)
            for table, (copy_name, down, right) in copies.items():
                writer.copy_table(actual, table, name=copy_name, row=1 + down, column=1 + right)
        if copies or copied_charts:  # written: the charts' caches are changed on top, at the save
            buffer = io.BytesIO()
            self._write_to(buffer)
            self._reopen(buffer.getvalue())
        if activate:
            self._pkg.book.set_active_sheet(new)
        copy = self[new]
        copy.marked.update(self._formula_cells(buffer.getvalue()).get(new, {}))
        self._number_formats = None
        self._edited()
        return copy

    def _fresh_shape_ids(self, vml: bytes, names: list[str]) -> bytes:
        """A copied notes drawing with its shapes in a block of ids no other drawing uses."""
        block = 1 + max(
            (shape_block(self._pkg.read(n)) for n in names if n.endswith(".vml")), default=0
        )
        old = [int(n) for n in re.findall(rb"_x0000_s(\d+)", vml)]
        start = min(old, default=1025) // 1024 * 1024
        vml = re.sub(
            rb"_x0000_s(\d+)",
            lambda m: b"_x0000_s%d" % (int(m.group(1)) - start + block * 1024),
            vml,
        )
        return re.sub(rb'(<o:idmap\b[^>]*\bdata=")[^"]*"', rb'\g<1>%d"' % block, vml)

    @staticmethod
    def _copy_name(name: str, names: list[str]) -> str:
        """The copy's name as Excel gives it: ``Data (2)``, or the next number free."""
        taken = {n.casefold() for n in names}
        n = 2
        while f"{name} ({n})".casefold() in taken:
            n += 1
        new = f"{name} ({n})"
        if len(new) > 31:
            raise UnsupportedError(
                "copy.sheet_name",
                f"the copy of {name!r} would be named {new!r}, past 31 characters, which Excel "
                "shortens in a way xlcraft does not reproduce yet: nothing was changed",
                sheet=name,
            )
        return new

    def move_sheet(
        self,
        name: str,
        *,
        before: str | None = None,
        after: str | None = None,
        activate: bool = True,
    ) -> None:
        """Move a sheet among the tabs, before or after another.

        Route: the object model's ``Worksheet.Move``; dragging a tab and the Move or Copy
        dialog are not captured apart.

        It becomes the active one, as in Excel, unless ``activate`` is false.

        Raises:
            KeyError: A sheet the workbook lacks.
            ValueError: Neither or both of ``before`` and ``after``.
            UnsupportedError: ``chart.feature``: a chart sheet. Nothing is changed.
        """
        actual = self._worksheet(name, "move")
        self._pkg.book.move_sheet(actual, self._place(actual, before, after))
        if activate:
            self._pkg.book.set_active_sheet(actual)
        self._edited()

    def set_sheet_visibility(self, name: str, visibility: SheetState) -> None:
        """Show or hide a sheet: ``"visible"``, ``"hidden"`` or ``"very_hidden"``.

        Route: the object model's ``Worksheet.Visible``; Format > Sheet > Hide and Unhide are
        not captured apart.

        Raises:
            KeyError: A sheet the workbook lacks.
            RefusedError: It would hide the last visible sheet (``sheets.last_visible``), as
                Excel refuses to.
            ValueError: Not one of the three.
            UnsupportedError: ``chart.feature``: a chart sheet. Nothing is changed.
        """
        actual = self._worksheet(name, "hide or show")
        state = file_spelling("visibility", visibility)
        _, _, states = self._tabs()
        if state != "visible" and all(v != "visible" for n, v in states.items() if n != actual):
            raise RefusedError(
                "sheets.last_visible",
                f"{actual!r} is the last visible sheet, which Excel does not hide",
                sheet=actual,
            )
        self._pkg.book.set_sheet_state(actual, state)  # type: ignore[arg-type]
        self._edited()

    def set_active_sheet(self, name: str) -> None:
        """Make a sheet the one Excel shows when it opens the file, alone in the selection.

        Route: the object model's ``Worksheet.Activate``; a click on the tab is not captured apart.

        Raises:
            KeyError: A sheet the workbook lacks.
            ValueError: The sheet is hidden.
        """
        self._pkg.book.set_active_sheet(self._tab(name))
        self._edited()

    # Names -----------------------------------------------------------------------------------

    @property
    def protected(self) -> bool:
        """Whether the workbook's structure or windows are protected (Review > Protect Workbook)."""
        return self._book_protection() is not None

    def protect(
        self, password: str | None = None, *, structure: bool = True, windows: bool = False
    ) -> None:
        """Protect the workbook, as Review > Protect Workbook does.

        Route: the Protect Workbook dialog (structure, the only box Excel for Windows shows
        now); ``windows`` is the object model's ``Workbook.Protect`` argument and the Mac's
        box. Written as Excel writes ``workbookProtection`` (xlio's capture ``protect``, both
        platforms), the password hashed as Excel 2013 and later hash it.

        Args:
            password: The password, or ``None`` for none.
            structure: Lock the structure: sheets cannot be added, moved, renamed, hidden or
                deleted in Excel.
            windows: Lock the workbook's windows.

        Raises:
            RefusedError: ``protection.password``: the workbook is protected with a password
                and ``password`` is missing or wrong: nothing is changed.
        """
        self._check_book_password(password)
        protection = xlio.WorkbookProtection(
            password=None if password is None else xlio.password_hash(password),
            lock_structure=structure,
            lock_windows=windows,
        )
        self._pkg.book.set_protection(protection)
        self._protection_state = [protection]
        self._edited()

    def unprotect(self, password: str | None = None) -> None:
        """Unprotect the workbook; nothing when it is not protected.

        Raises:
            RefusedError: ``protection.password``: the workbook is protected with a password
                and ``password`` is missing or wrong: nothing is changed.
        """
        if self._book_protection() is None:
            return
        self._check_book_password(password)
        self._pkg.book.set_protection(None)
        self._protection_state = [None]
        self._edited()

    def _book_protection(self) -> xlio.WorkbookProtection | None:
        if self._protection_state is None:
            with self._unshared(self._pkg.workbook) as book:
                self._protection_state = [book.protection]
        return self._protection_state[0]

    def _check_book_password(self, password: str | None) -> None:
        current = self._book_protection()
        stored = None if current is None else current.password
        if stored is not None and (password is None or not stored.verify(password)):
            raise RefusedError(
                "protection.password",
                "the workbook is protected with a password: give the workbook's password",
            )

    def define_name(
        self,
        name: str,
        refers_to: str,
        *,
        scope: str | None = None,
        comment: str | None = None,
    ) -> None:
        """Define a name, as Excel's Name Manager does.

        ``refers_to`` is as typed there (``"='Sales data'!$E$20"``); ``scope`` is a sheet's name,
        for a name local to that sheet. A name the scope holds in another case is replaced.
        ``comment`` is the Name Manager's Comment; ``None`` keeps the comment a name has (a new
        name gets none), as Excel's ``Names.Add`` does.

        Raises:
            xlrecalc.FormulaError: ``refers_to`` is not a formula Excel takes.
            KeyError: ``scope`` names no sheet.
            ValueError: A name Excel refuses (one that reads as a cell, ``R``, ``C``, ``TRUE``,
                one with a space).
        """
        if not refers_to.startswith("="):
            raise xlrecalc.FormulaError(
                f"{refers_to!r}: a name refers to a formula: start it with ="
            )
        formula = xlrecalc.file_formula(refers_to, dynamic=False)
        sheet = None if scope is None else self[scope].name
        self._pkg.book.set_name(name, formula, sheet=sheet, comment=comment)
        self._edited()

    def delete_name(self, name: str, *, scope: str | None = None) -> None:
        """Delete a defined name; ``scope`` is the sheet of a local one.

        Route: the object model's ``Name.Delete``; the Name Manager's Delete asks about the name
        alone (capture ``overwrites_5``). Formulas, other names and rules that use it are left
        reading a name that is gone (``#NAME?`` in Excel), and a notice counts them
        (``references.lost``); defining the name again brings them back.

        Raises:
            KeyError: The scope holds no such name, or ``scope`` names no sheet.
        """
        local = None if scope is None else self[scope].name
        data = self._rebase()
        self._pkg.book.remove_name(name, sheet=local)
        self._edited()
        token = re.compile(rf"(?<![\w.!']){re.escape(name)}(?![\w.(!])", re.I)
        counts, cells = _lost.readers(
            data, lambda sheet, text: token.search(text) is not None,
            sheets=None if local is None else [local],
        )  # fmt: skip
        if any(counts.values()):
            self._notice(
                _lost.notice(local, counts, cells, lost=f"the name {name} {{it}} used",
                             error="#NAME?")
            )  # fmt: skip

    # pandas and other frames -----------------------------------------------------------------

    def find_all(
        self,
        what: str,
        *,
        look_in: Literal["formulas", "values", "notes"] = "formulas",
        match_case: bool = False,
        match_entire_cell: bool = False,
    ) -> list[tuple[str, str]]:
        """The cells Find All lists over every sheet ("Within: Workbook"), as (sheet, cell).

        Sheet by sheet in the workbook's order, each as :meth:`Sheet.find_all` searches it.
        """
        return [
            (sheet.name, cell)
            for sheet in self.sheets
            for cell in sheet.find_all(
                what, look_in=look_in, match_case=match_case, match_entire_cell=match_entire_cell
            )
        ]

    def replace_all(
        self,
        what: str,
        replacement: str,
        *,
        match_case: bool = False,
        match_entire_cell: bool = False,
    ) -> int:
        """Replace All over every sheet ("Within: Workbook"); returns how many cells changed.

        Each sheet as :meth:`Sheet.replace_all` replaces; every sheet's cells are checked before
        any is written, so a refusal changes nothing.
        """
        plans = []
        for sheet in self.sheets:
            found = sheet._found(what, None, match_case, match_entire_cell)
            plans.append(
                (sheet, sheet._replacements(found, what, replacement, match_case,
                                            match_entire_cell))
            )  # fmt: skip
        for sheet, changes in plans:
            for row, column, text, prefixed in changes:
                sheet._put_replaced(row, column, text, prefixed)
        return sum(len(changes) for _, changes in plans)

    @property
    def slicers(self) -> tuple[SlicerView, ...]:
        """The workbook's slicers, sheet by sheet, read-only (:class:`SlicerView`).

        A slicer goes by its own name here (``Region``), not its cache's (``Slicer_Region``);
        slicers that share a cache share its choice and its pivot tables.
        """
        return _slicers.slicers(self._engine_snapshot()[1], self._platform)

    @property
    def timelines(self) -> tuple[TimelineView, ...]:
        """The workbook's timelines, sheet by sheet, read-only (:class:`TimelineView`)."""
        return _slicers.timelines(self._engine_snapshot()[1], self._platform)

    @property
    def pivot_tables(self) -> tuple[PivotTableView, ...]:
        """The workbook's pivot tables, sheet by sheet, read-only (:class:`PivotTableView`).

        Each as the edits so far leave it, its fields and options in
        :meth:`Sheet.add_pivot_table`'s words.
        """
        return _pivot_view.views(
            self._engine_snapshot()[1], date1904=self.date1904, viewer=self._viewer
        )

    @property
    def charts(self) -> tuple[ChartView, ...]:
        """The workbook's charts, sheet by sheet, read-only (:class:`ChartView`).

        Each chart a sheet's drawing shows, a chart sheet's included, in z-order, as the edits so
        far leave it: its kind, series with their references and cached values, title, legend and
        axes. ``modeled`` says whether xlcraft reads and changes every element the chart holds,
        and ``reasons`` what keeps it out; a chart outside the model is kept as stored but for its
        references and caches, which edits move and write as Excel does. Of a frame showing one
        of Excel 2016's newer kinds with a chart for older Excel in its stead, the newer kind's is
        listed.
        """
        return _chart_view.views(self._engine_snapshot()[1], self._viewer)

    def refresh_pivots(self) -> dict[tuple[str, str], str]:
        """Refresh every pivot table, as Data > Refresh All refreshes them.

        Each table as :meth:`Sheet.refresh_pivot` refreshes it; every table is checked before
        any is written, so a refusal changes nothing. External data is not refreshed.

        Returns:
            Each table's range now, by (sheet, table name).
        """
        plans = []
        for sheet in self.sheets:
            found = sheet._pivot_plans()
            if found:
                sheet._guard("sheet")
            plans += found
        return self._refresh_pivots(plans)

    def select_slicer_items(self, name: str, items: Sequence[Any]) -> None:
        """Choose a slicer's items, with every pivot table it filters.

        Route: a click in the slicer (the object model's ``SlicerItem.Selected``; xlio's capture
        ``pivot_slicers``, Windows). The tables show the items chosen, over the records their
        cache holds, not refreshed. The choice is the slicer's cache's, and so every slicer's
        sharing it.

        Args:
            name: The slicer's own name (:class:`SlicerView`'s ``name``), case aside.
            items: The items chosen, one at least, by value (a text in any case, ``None`` for the
                blank); the others are left out.

        Raises:
            KeyError: The workbook has no slicer of that name.
            ValueError: No item given, one the slicer does not list, or a slicer connected to no
                pivot table.
            RefusedError: ``protection.sheet``: a pivot table's sheet is protected.
            UnsupportedError: ``slicer.table``, ``slicer.data_model``: a slicer of a table or of a
                data model; what :meth:`Sheet.refresh_pivot` refuses of a table. Nothing is
                changed.
        """
        _slicer_edits.choose(self, "slicer", name, list(items))

    def clear_slicer(self, name: str) -> None:
        """Choose every item of a slicer, as its Clear Filter button does.

        Raises as :meth:`select_slicer_items`.
        """
        _slicer_edits.choose(self, "slicer", name, None)

    def set_timeline_range(self, name: str, start: dt.date, end: dt.date) -> None:
        """Choose a timeline's dates, with every pivot table it filters.

        Route: dragging in the timeline (the object model's ``TimelineState.SetFilterDateRange``;
        xlio's capture ``pivot_slicers``, Windows). The tables keep the records from ``start``
        to ``end``, both days whole. The choice is the timeline's cache's, and so every timeline's
        sharing it.

        Raises:
            KeyError: The workbook has no timeline of that name.
            ValueError: ``end`` before ``start``, or a timeline connected to no pivot table.
            RefusedError, UnsupportedError: As :meth:`select_slicer_items`.
        """
        first, last = (dt.datetime(d.year, d.month, d.day) for d in (start, end))
        if last < first:
            raise ValueError(f"a timeline's dates from {first:%Y-%m-%d} back to {last:%Y-%m-%d}")
        _slicer_edits.choose(self, "timeline", name, (first, last))

    def clear_timeline(self, name: str) -> None:
        """Choose every date of a timeline, as its Clear Filter button does.

        Raises as :meth:`set_timeline_range`.
        """
        _slicer_edits.choose(self, "timeline", name, None)

    def change_slicer(
        self,
        slicer: str,
        *,
        name: str | Unchanged = UNCHANGED,
        caption: str | Unchanged | None = UNCHANGED,
        style: str | Unchanged | None = UNCHANGED,
        columns: int | Unchanged = UNCHANGED,
        show_header: bool | Unchanged = UNCHANGED,
        button_height: float | Unchanged = UNCHANGED,
        cell: str | Unchanged = UNCHANGED,
        width: float | Unchanged = UNCHANGED,
        height: float | Unchanged = UNCHANGED,
        sort: Literal["ascending", "descending"] | Unchanged = UNCHANGED,
        sort_using_custom_lists: bool | Unchanged = UNCHANGED,
        hide_items_with_no_data: bool | Unchanged = UNCHANGED,
        mark_items_with_no_data: bool | Unchanged = UNCHANGED,
        items_with_no_data_last: bool | Unchanged = UNCHANGED,
        show_deleted_items: bool | Unchanged = UNCHANGED,
    ) -> None:
        """Change a slicer's settings: those given, the others as they are.

        Route: the Slicer tab, the Slicer Settings dialog and, for its place, dragging it (xlio's
        capture ``pivot_slicer_settings``, both platforms). No pivot table's cells change, nor the
        items chosen.

        ``sort`` and the five after it are settings of the slicer's cache, as in Excel: they
        change in every slicer that shares its choice, and a notice (``slicer.shared``) names
        those. The others are this slicer's alone.

        Args:
            slicer: The slicer's own name (:class:`SlicerView`'s ``name``), case aside.
            name: Its new name.
            caption: Its header's text; ``None`` for the field's name.
            style: Its slicer style (``"SlicerStyleLight2"``); ``None`` for the workbook's default.
            columns: Its buttons' columns.
            show_header: Show its header.
            button_height: Its buttons' height in points.
            cell: The cell to put its top-left corner at; its size stays.
            width: Its width in points; its top-left corner stays.
            height: Its height in points, likewise.
            sort: The order of its items.
            sort_using_custom_lists: Order them by the workbook's custom lists.
            hide_items_with_no_data: Leave out the items no record shown by the other filters has.
                Hiding them marks them, and shown again they are last (capture ``slicer_settings``,
                both platforms). Excel drops this setting where those items are not marked, so it is
                refused with ``mark_items_with_no_data=False``, and with
                ``items_with_no_data_last=False``, which the dialog turns off then.
            mark_items_with_no_data: Show those items paler. Marked again after they were not, they
                stand in their places, as in Excel, unless ``items_with_no_data_last=True``. Not
                ``False`` while the slicer hides them.
            items_with_no_data_last: Put those items after the others; only where they are marked,
                and not ``False`` while they are hidden.
            show_deleted_items: List the items gone from the source.

        Raises:
            KeyError: The workbook has no slicer of that name.
            ValueError: A name that is empty or another slicer's or timeline's; a number of
                columns or a size that is not positive; items without data hidden but not marked,
                or put last but not marked.
            RefusedError: ``protection.edit_objects``: the slicer's sheet is protected. A protected
                pivot table's sheet refuses none of these settings, as in Excel, only a choice.
            UnsupportedError: ``slicer.table``, ``slicer.data_model``: a slicer of a table or of a
                data model; ``slicer.drawing_group``: moving or sizing one in a group of drawings;
                for the settings of its items, ``pivot.slicer`` (it is connected to no pivot table)
                and what :meth:`Sheet.refresh_pivot` refuses of a table. Nothing is changed.
        """
        _slicer_edits.change(self, "slicer", slicer, _slicer_edits.asked(
            name=name, caption=caption, style=style, columns=columns, show_header=show_header,
            button_height=button_height, cell=cell, width=width, height=height, sort=sort,
            sort_using_custom_lists=sort_using_custom_lists,
            hide_items_with_no_data=hide_items_with_no_data,
            mark_items_with_no_data=mark_items_with_no_data,
            items_with_no_data_last=items_with_no_data_last, show_deleted_items=show_deleted_items,
        ))  # fmt: skip

    def change_timeline(
        self,
        timeline: str,
        *,
        name: str | Unchanged = UNCHANGED,
        caption: str | Unchanged | None = UNCHANGED,
        style: str | Unchanged | None = UNCHANGED,
        level: Literal["years", "quarters", "months", "days"] | Unchanged = UNCHANGED,
        show_header: bool | Unchanged = UNCHANGED,
        show_selection_label: bool | Unchanged = UNCHANGED,
        show_time_level: bool | Unchanged = UNCHANGED,
        show_scrollbar: bool | Unchanged = UNCHANGED,
        cell: str | Unchanged = UNCHANGED,
        width: float | Unchanged = UNCHANGED,
        height: float | Unchanged = UNCHANGED,
    ) -> None:
        """Change a timeline's settings: those given, the others as they are.

        Route: the Timeline tab and, for its place, dragging it (xlio's capture
        ``pivot_slicer_settings``, both platforms). All are this timeline's alone; the dates chosen
        stay (:meth:`set_timeline_range` chooses others).

        Args:
            timeline: The timeline's own name (:class:`TimelineView`'s ``name``), case aside.
            name: Its new name.
            caption: Its header's text; ``None`` for the field's name.
            style: Its timeline style (``"TimeSlicerStyleLight3"``); ``None`` for the workbook's
                default.
            level: The periods it shows.
            show_header: Show its header.
            show_selection_label: Write the dates chosen.
            show_time_level: Show the choice of periods.
            show_scrollbar: Show its scrollbar.
            cell: The cell to put its top-left corner at; its size stays.
            width: Its width in points; its top-left corner stays.
            height: Its height in points, likewise.

        Raises:
            KeyError: The workbook has no timeline of that name.
            ValueError: A name that is empty or another slicer's or timeline's, periods of another
                name, or a size that is not positive.
            RefusedError: ``protection.edit_objects``: its sheet is protected.
            UnsupportedError: ``slicer.drawing_group``: moving or sizing one in a group of drawings;
                ``slicer.data_model``. Nothing is changed.
        """
        _slicer_edits.change(self, "timeline", timeline, _slicer_edits.asked(
            name=name, caption=caption, style=style, level=level, show_header=show_header,
            show_selection_label=show_selection_label, show_time_level=show_time_level,
            show_scrollbar=show_scrollbar, cell=cell, width=width, height=height,
        ))  # fmt: skip

    def delete_slicer(self, name: str) -> None:
        """Delete a slicer, as Delete does with it selected (xlio's capture ``pivot_slicer_edits``).

        That slicer alone: another sharing its choice stays, and keeps it. With the last, each
        pivot table keeps the items shown where the field is on its rows, columns or report
        filters, and shows every record again where it is on none of them.

        Raises:
            KeyError: The workbook has no slicer of that name.
            RefusedError: ``protection.edit_objects``, ``protection.sheet``.
            UnsupportedError: As :meth:`select_slicer_items`.
        """
        _slicer_edits.remove(self, "slicer", name)

    def delete_timeline(self, name: str) -> None:
        """Delete a timeline, as :meth:`delete_slicer` a slicer.

        A pivot table with the field on its rows or columns keeps the dates' filter.
        """
        _slicer_edits.remove(self, "timeline", name)

    def connect_slicer(self, name: str, table: str, *, table_sheet: str) -> None:
        """Connect a slicer to another pivot table on its cache (Report Connections).

        Route: the Report Connections dialog (xlio's capture ``pivot_slicer_edits``, Windows). The
        table shows the slicer's items from now on. The connection is the slicer's cache's, and
        so every slicer's sharing it. One already connected changes nothing.

        Args:
            name: The slicer's own name, case aside.
            table: The pivot table's name.
            table_sheet: The pivot table's sheet.

        Raises:
            KeyError: No such slicer, sheet or pivot table.
            RefusedError: ``pivot.slicer``: the table is on another cache, which the dialog does not
                list. ``protection.sheet``.
            UnsupportedError: ``pivot.slicer``: the table has another slicer on the field, which
                Excel joins with this one; as :meth:`select_slicer_items`.
        """
        _slicer_edits.connect(self, "slicer", name, table_sheet, table, True)

    def disconnect_slicer(self, name: str, table: str, *, table_sheet: str) -> None:
        """Disconnect a slicer from a pivot table (Report Connections).

        The table keeps the items shown where the field is on its rows, columns or report filters,
        and shows every record again where it is on none of them.

        Raises:
            ValueError: The slicer is not connected to the table.
            KeyError, RefusedError, UnsupportedError: As :meth:`connect_slicer`.
        """
        _slicer_edits.connect(self, "slicer", name, table_sheet, table, False)

    def connect_timeline(self, name: str, table: str, *, table_sheet: str) -> None:
        """Connect a timeline to another pivot table, as :meth:`connect_slicer` a slicer."""
        _slicer_edits.connect(self, "timeline", name, table_sheet, table, True)

    def disconnect_timeline(self, name: str, table: str, *, table_sheet: str) -> None:
        """Disconnect a timeline from a pivot table, as :meth:`disconnect_slicer` a slicer.

        The table keeps the dates' filter, which applies where the field is on its rows or columns.
        """
        _slicer_edits.connect(self, "timeline", name, table_sheet, table, False)

    def _read_box(
        self, box: tuple[str, str], book: xlio.Workbook, name: str | None,
        used: dict[str, list[tuple[int, int]]] | None = None,
    ) -> tuple[str, str]:  # fmt: skip
        """The rows of a pivot source a cache keeps (``_pivots.read_box``), as edited so far.

        ``used``: as ``read_box``'s, one dictionary for the calls over one ``book``.
        """
        held = self._sheets.get(box[0])
        return _pivots.read_box(box, book, name, () if held is None else held.entered, used)

    def _pivot_state(self) -> PivotState:
        """The workbook's pivot tables, slicers and timelines as the edits so far leave them."""
        self._rebase()  # the pending cells in, or gone, where xlio looks for a table's room
        return PivotState(self)

    @contextlib.contextmanager
    def _all_or_none(self, state: PivotState) -> Iterator[None]:
        """Several edits as one: where one fails, the workbook is as ``state`` has it."""
        notices, read = list(self._notices), dict(self._sources_read)
        try:
            yield
        except BaseException:
            self._reopen(state.data)
            self._edited()
            self._notices, self._sources_read = notices, read
            raise

    def _refresh_pivots(
        self, plans: list[tuple[Sheet, _pivots.Refresh]]
    ) -> dict[tuple[str, str], str]:
        """Write the planned refreshes in one call, which xlio makes all or nothing.

        xlio refuses a table's formats it does not lay out (format records of shapes not
        captured, settings such as a gradient fill), some while it lays the cells; its call
        leaves the package as it was: ``pivot.formats``.
        """
        if not plans:
            return {}
        return self._written(plans, self._pkg.book.refresh_pivots)

    def _change_pivot(
        self, plans: list[tuple[Sheet, _pivots.Refresh]], wanted: xlio.PivotTable,
        target: Sheet, cell: tuple[str, int, int] | None,
    ) -> str:  # fmt: skip
        """Write the first plan's table as ``wanted``, and the others, in one call.

        ``target``: the sheet the table is on after it, ``cell`` its new place, if any.

        Raises:
            RefusedError: ``pivot.destination``: no room there.
            UnsupportedError: ``pivot.chart``: a PivotChart of a newer kind names the table, or
                what :meth:`_written` refuses.
        """
        sheet, plan = plans[0]
        key = (sheet.name, plan.name)

        def write(given: dict[tuple[str, str], Any]) -> dict[tuple[str, str], str]:
            try:
                return self._pkg.book.set_pivot_table(key, wanted, given, cell=cell)
            except ValueError as exc:
                if "PivotChart" in str(exc):
                    raise UnsupportedError(
                        "pivot.chart", f"pivot table {plan.name!r} has a PivotChart of one of "
                        "Excel 2016's newer kinds, which names it: nothing was changed",
                        sheet=sheet.name,
                    ) from exc  # fmt: skip
                if cell is not None and str(exc).startswith("a pivot table at "):
                    raise RefusedError(
                        "pivot.destination", f"Excel puts no pivot table there: {exc}",
                        sheet=target.name, cells=(address(*cell[1:]),),
                    ) from exc  # fmt: skip
                raise

        return self._written(plans, write, (target, wanted.name))[key]

    def _written(
        self,
        plans: list[tuple[Sheet, _pivots.Refresh]],
        write: Callable[[dict[tuple[str, str], Any]], dict[tuple[str, str], str]],
        first: tuple[Sheet, str] | None = None,
    ) -> dict[tuple[str, str], str]:
        """What ``write``, a call of xlio's, makes of the plans (:meth:`_refresh_pivots`).

        ``first``: the first plan's table after it, its sheet and name.
        """
        given = {(sheet.name, p.name): p.refresh for sheet, p in plans}
        before = self._engine_snapshot()[1]
        boxes = [p.read for _, p in plans if p.read is not None]
        read = _pivot_stale.sources(self, before, boxes) if boxes else {}
        try:
            refs = write(given)
        except ValueError as exc:
            if "filters no pivot table" in str(exc):
                # its choice, on a cache whose other tables are refreshed: not captured
                raise UnsupportedError(
                    "pivot.slicer", "a slicer or timeline that filters, connected to no pivot "
                    f"table, beside the tables of its cache ({exc}): nothing was changed",
                    sheet=plans[0][0].name,
                ) from exc  # fmt: skip
            if _pivots.TOO_MANY.match(str(exc)):
                raise UnsupportedError(
                    "pivot.size", f"{exc}: nothing was changed", sheet=plans[0][0].name
                ) from exc
            with xlio.open(io.BytesIO(before), limits=self._read_limits) as book:
                for sheet, p in plans:
                    table = next(
                        (t for t in book[sheet.name].pivot_tables if t.name == p.name), None
                    )
                    renamed = table and _pivots.renamed_choice(table, book.slicer_caches, p.refresh)
                    if renamed:
                        raise UnsupportedError(
                            "pivot.slicer",
                            f"pivot table {p.name!r}: a slicer chose {renamed[1]!r} of "
                            f"{renamed[0]!r}, which is {renamed[2]!r} under this workbook's "
                            "regional settings, so the file's names are another region's. Opened "
                            "with the settings of the region that saved it (regional_settings="
                            "xlformat.RegionalSettings(...)), the table is refreshed and keeps the "
                            "choice: nothing was changed",
                            sheet=sheet.name,
                        ) from exc
            beyond = [(sheet, p) for sheet, p in plans if p.beyond is not None]
            formatted = [(sheet, p) for sheet, p in plans if p.formats]
            # else a rule of xlio's writer xlcraft does not mirror: a legacy AutoFormat, say
            sheet, plan = (beyond or formatted or plans)[0]
            raise UnsupportedError(
                plan.beyond or "pivot.formats",
                f"pivot table {plan.name!r} is outside the refresh xlcraft makes ({exc})",
                sheet=sheet.name,
            ) from exc
        self._edited()
        out = {}
        laid = []
        for k, (sheet, p) in enumerate(plans):
            on, name = first if first is not None and k == 0 else (sheet, p.name)
            ref = refs[sheet.name, p.name]
            last = self._sources_read.pop((sheet, p.name.casefold()), None)
            seen = last if p.read is None else read[p.read]
            if seen is not None:
                self._sources_read[on, name.casefold()] = seen
            out[sheet.name, p.name] = on._refreshed(dataclasses.replace(p, name=name), ref)
            laid.append((on, name, ref))
        for on, name, ref in laid:
            on._note_uncovered(name, ref, before)
        return out

    def write_dataframe(
        self,
        frame: Any,
        sheet_name: str,
        *,
        if_sheet_exists: IfSheetExists = "error",
        startrow: int = 0,
        startcol: int = 0,
        index: bool = True,
        header: bool = True,
        na_rep: str = "",
        inf_rep: str = "inf",
        index_label: str | None = None,
        columns: Sequence[Any] | None = None,
        freeze_panes: tuple[int, int] | None = None,
        autofilter: bool = False,
    ) -> None:
        """Write a data frame to a sheet, keeping the rest of the workbook as it was.

        The cells are laid out as ``DataFrame.to_excel`` lays them out through
        ``ExcelWriter(mode="a", if_sheet_exists=...)`` (see :meth:`Sheet.write_dataframe`),
        from ``startrow`` and ``startcol`` (counted from 0, as pandas counts them); ``index``,
        ``header``, ``na_rep``, ``inf_rep``, ``index_label``, ``columns``, ``freeze_panes`` and
        ``autofilter`` are
        :meth:`Sheet.write_dataframe`'s, as ``to_excel`` takes them. A sheet of
        that name that does not exist is added after the last sheet, as pandas adds it, without
        becoming the active sheet. When one exists (in any case):

        - ``"error"`` (the default): :class:`ValueError`, as pandas raises.
        - ``"new"``: a new sheet named as pandas' openpyxl engine names it (``Data1``).
        - ``"replace"``: the sheet's cells are cleared in place, as Excel's Clear All clears
          them (values, formats, notes and links), and the frame written there. pandas deletes
          the sheet and adds another; xlcraft keeps it, so formulas elsewhere that name it keep
          working, where deleting it in Excel would turn them into ``#REF!``. Its pivot tables
          go too, each with the notice ``pivot.lost``.
        - ``"overlay"``: the frame is written over the sheet's cells, the rest kept. The frame's
          size is known only when it is written: the cells it covers lose what they held, and
          cells of an earlier, larger frame beyond it stay. ``"replace"`` starts from an empty
          sheet.

        Raises:
            ValueError: A sheet of that name exists and ``if_sheet_exists`` is ``"error"``,
                ``if_sheet_exists`` is not one of the four, a negative start, or
                :meth:`Sheet.write_dataframe`'s.
            KeyError, TypeError, UnsupportedError: As :meth:`Sheet.write_dataframe`.
        """
        if if_sheet_exists not in ("error", "new", "replace", "overlay"):
            raise ValueError(
                f"{if_sheet_exists!r} is not valid for if_sheet_exists: "
                "'error', 'new', 'replace' or 'overlay'"
            )
        if startrow < 0 or startcol < 0:
            raise ValueError(f"startrow and startcol count from 0: {startrow}, {startcol}")
        options: dict[str, Any] = {
            "index": index, "header": header, "na_rep": na_rep, "inf_rep": inf_rep,
            "index_label": index_label, "columns": columns,
        }  # fmt: skip
        height, width, _ = frame_cells(frame, **options)  # checked first
        _frozen(freeze_panes)  # checked first
        if startrow + height > MAX_ROW or startcol + width > MAX_COLUMN:
            raise ValueError("the frame reaches past the sheet's last cell")
        names = list(self._pkg.sheet_names)
        existing = next((n for n in names if n.casefold() == sheet_name.casefold()), None)
        if existing is None or if_sheet_exists == "new":
            name = sheet_name if existing is None else new_sheet_name(sheet_name, names)
            sheet = self.create_sheet(name, after=names[-1], activate=False)
        elif if_sheet_exists == "error":
            raise ValueError(
                f"sheet {existing!r} already exists and if_sheet_exists is set to 'error'"
            )
        else:
            sheet = self[existing]
            if if_sheet_exists == "replace":
                sheet.clear(f"A1:{address(MAX_ROW, MAX_COLUMN)}", "all")
        sheet.write_dataframe(
            frame,
            address(startrow + 1, startcol + 1),
            freeze_panes=freeze_panes,
            autofilter=autofilter,
            **options,
        )

    # Values, notices, saving -----------------------------------------------------------------

    @property
    def notices(self) -> tuple[Notice, ...]:
        """The notices so far, when the workbook was not opened with ``on_notice``."""
        return tuple(self._notices)

    def recalculate(self) -> xlrecalc.Report:
        """Recompute now what :meth:`save` would recompute; returns what could not be."""
        engine, _ = self._engine("excel")
        engine.cached_updates()
        return engine.recalculate()

    def _clock(self) -> dt.datetime:
        """The moment an edit reads: ``now=``, or the system's local time."""
        return self._now if self._now is not None else dt.datetime.now()

    def _when(self) -> dt.datetime | None:
        """A comment's time: ``now=`` in UTC, or ``None`` for the clock at the save."""
        return None if self._now is None else self._now.astimezone(dt.UTC)

    def _utc(self) -> dt.datetime:
        """``now=`` as a time in UTC (the file's timestamps), or the system's clock."""
        if self._now is None:
            return dt.datetime.now(dt.UTC)
        return self._now.astimezone(dt.UTC)

    def _engine(
        self, recalculate: Recalculate, **still: Any
    ) -> tuple[xlrecalc.Workbook, io.BytesIO]:
        """The formula engine over the edited package, and the package it read.

        The engine is told which cells the edits changed. ``still``: the clock standing still
        (``_pivot_stale.still``).
        """
        buffer = io.BytesIO()
        self._write_to(buffer)
        buffer.seek(0)
        engine = xlrecalc.load(
            buffer,
            limits=self._limits,
            quirks=self._quirks,
            recalc_on_load="full" if recalculate == "full" else "excel",
            **self._viewer.options,
            **{"now": self._now, **still},
        )
        changed = [
            f"{_quoted(sheet.name)}!{address(row, column)}"
            for sheet in self._sheets.values()
            for row, column in sorted(sheet.edited | sheet.marked)
            if (row, column) not in sheet.entered
        ]
        if changed:
            engine.mark_changed(changed)
        for sheet in self._sheets.values():  # as typed: the engine decides spill and marker
            for (row, column), formula in sorted(sheet.entered.items()):
                # a column a formula fills is filled when it is entered (Sheet._fill_column)
                engine.set_formula(
                    f"{_quoted(sheet.name)}!{address(row, column)}",
                    formula,
                    fill_table_column=False,
                )
        return engine, buffer

    def save(
        self, path: str | os.PathLike[str] | None = None, *, recalculate: Recalculate = "excel"
    ) -> SaveReport:
        """Write the workbook with its edits, atomically: a failure leaves the target as it was.

        Args:
            path: Where to write; by default the file the workbook was opened from. A file that
                is there already is replaced without asking, as pandas and openpyxl replace it.
            recalculate: ``"excel"`` (the default) recomputes what Excel would recompute after
                the same edits; ``"full"`` every formula; ``"off"`` none, asking Excel to
                recompute every formula when it opens the file. A formula that cannot be
                computed here keeps its value and is marked for Excel to recompute when it
                opens the file, with a ``values.left_to_excel`` notice.

        A pivot table whose source was changed here and that was not refreshed since is reported,
        one notice a sheet: the file holds its old values. ``pivot.stale`` (outcome ``stale``):
        nor does Excel refresh it on opening the file (capture ``pivot_auto_refresh``, both
        platforms), so call :meth:`refresh_pivots` before the save; ``pivot.left_to_excel``: its
        "Refresh data when opening the file" is on, so Excel does, and only another program reads
        the old values. A source counts as changed where an edit made here reaches it, through
        formulas too, and not where only ``NOW``, ``TODAY`` or ``RAND`` gave another value. A source
        whose formulas look up the pivot table itself changes as the table is refreshed: the table
        is reported again after one :meth:`refresh_pivots`, and a second call settles it.

        Each chart series whose cells an edit or the recalculation changed, or whose reference an
        edit moved, has its cached values written again from the cells, as Excel writes them
        (capture ``chart_caches``, both platforms); every other cache is kept as stored, a stale one
        too. A series reading cells through a defined name, or whose cells an edit changed in a
        shape no capture shows Excel's cache for (a single-level reference over rows and columns,
        square multi-level labels), keeps its cache, reported once a sheet: ``chart.cache_kept``
        (outcome ``kept``). A pivot chart whose table an edit or a refresh changed is written as
        Excel writes it after a refresh (captures ``pivot_chart_refresh`` and
        ``pivot_chart_shapes``): a series a value or a column item, over the item rows and the
        grand total row, caches of the items; one of a table of another shape (two row or column
        fields, values on the rows) keeps its caches, reported as ``chart.cache_kept``.

        Columns fitted in another face than their font's own are reported, one notice a sheet and
        code: ``font.fallback`` for a font measured in the face Excel draws where it is not
        installed (where it is, Excel's widths differ), ``font.no_metrics`` for one xlformat does
        not measure, estimated.

        Raises:
            ValueError: No ``path`` for a workbook made by :func:`xlcraft.new` or opened from a
                file object, or ``recalculate`` is not one of the three.
        """
        if recalculate not in _RECALCULATE:
            raise ValueError(f"recalculate must be one of {_RECALCULATE}: {recalculate!r}")
        if path is None and not isinstance(self._source, str | os.PathLike):
            raise ValueError("this workbook has no file of its own: give a path to save to")
        target = Path(path if path is not None else self._source)  # type: ignore[arg-type]
        report: xlrecalc.Report | None = None
        for sheet in self._sheets.values():
            sheet._refit()
            sheet._report_estimates()
        if recalculate != "off":
            engine, edited = self._engine(recalculate)
            updates = engine.cached_updates()
            report = engine.recalculate()
            if self._spilled_over_edits(updates):
                # in one save xlio takes a cell's own edit, its emptying too, over the array's fill
                self._rebase()
                engine, edited = self._engine(recalculate)
                updates = engine.cached_updates()
                report = engine.recalculate()
            self._write_updates(updates, report, edited)
            self._note_stale(engine, edited.getvalue())
            if not self._untouched:
                self._rewrite_chart_caches(edited.getvalue(), engine, updates)
        elif any(sheet.entered for sheet in self._sheets.values()):
            self._write_entered()
        if recalculate == "off" and not self._untouched:
            buffer = io.BytesIO()
            self._write_to(buffer)
            self._rewrite_chart_caches(buffer.getvalue(), None, None)
        if recalculate == "off" and self._has_stale_pivots():
            self._note_stale(*self._engine_snapshot())
        self._set_core_properties()
        self._name_pivot_sources(target.name)
        if self._reads_source and target.exists() and os.path.samefile(target, self._source):  # type: ignore[arg-type]
            # the file is replaced, and xlio would read the parts of later saves from the new one
            buffer = io.BytesIO()
            self._write_to(buffer)
            self._reopen(buffer.getvalue())
        self._unshared(
            lambda: self._pkg.save(target, full_calc_on_load=True if recalculate == "off" else None)
        )
        notices = self.notices
        if notices and self._on_notice is None and any(n.outcome != "kept" for n in notices):
            warnings.warn(
                " ".join(
                    [
                        f"{len(notices)} notice(s) about the save: see SaveReport.notices.",
                        *(f"{n.message}." for n in notices if n.outcome == "stale"),
                    ]
                ),
                EditNoticeWarning,
                stacklevel=2,
            )
        self._unsaved = False
        return SaveReport(target, notices, report)

    def _name_pivot_sources(self, file: str) -> None:
        """Write the saved file's name into each pivot chart's source, as Excel does at a save.

        ``[grow.xlsx]P!PT``: at every save, refreshed or not (captures ``pivot_chart_refresh``,
        ``pivot_chart_shapes`` and ``pivot_whole``, both platforms).
        """
        stored = self._base is not None or self._source is not None  # else a new workbook
        if not stored or not _pivot_stale.has_pivots(self._pkg):
            return
        data = self._base if self._base is not None else _bytes_of(self._source)
        if not _chart_refs.pivot_charts(data):
            return
        if not self._untouched:  # a table removed takes its chart's source with it
            data = self._rebase()
        for part, source in _chart_refs.pivot_charts(data).items():
            named = f"[{file}]{source.rpartition(']')[2]}"
            if named != source:
                self._pkg.chart(part).set_pivot_source(named)

    def _pivot_chart_caches(self, charts: list[xlio.Chart], data: bytes) -> None:
        """Write pivot charts' caches as their tables are now, where an edit changed the tables."""
        current = _chart_caches.Cells(data, None, self._viewer)
        then = (
            _chart_caches.Cells(self._opened, None, self._viewer)
            if self._opened is not None else None
        )  # fmt: skip
        if then is not None and self._opened is not None:
            for chart in charts:
                as_opened = _chart_caches.pivot_chart_as_opened(chart, self._opened)
                _chart_caches._pivot_chart(
                    lambda: self._pkg, chart, current, then if as_opened else None
                )

    def _rewrite_chart_caches(
        self, data: bytes, engine: xlrecalc.Workbook | None, updates: xlrecalc.CachedUpdates | None
    ) -> None:
        """Write again the chart caches an edit or a recalculation reached (``_chart_caches``)."""
        self._notices = [n for n in self._notices if n.code != "chart.cache_kept"]

        def kept(sheet: str, charts: list[str]) -> None:
            self._notice(Notice(
                "chart.cache_kept", "kept",
                f"{', '.join(charts)} read{'s' if len(charts) == 1 else ''} cells through a "
                "defined name, or in a shape whose cache xlcraft does not write (a single-level "
                "reference over rows and columns, square labels, a pivot chart of a table of a "
                "shape no capture shows): the cached values are kept as they were, and Excel "
                "reads the cells again when it draws the chart",
                sheet=sheet, count=len(charts),
            ))  # fmt: skip

        ready = False

        def settled() -> xlio.edit.Package:
            nonlocal ready
            if not ready and self._charts_waiting:  # a chart added, or an earlier save's caches
                self._rebase()
            ready = self._charts_waiting = True
            return self._pkg

        written = _chart_caches.rewrite(
            settled, data, engine, self._opened, kept, self._viewer, updates
        )
        self._note_not_modeled(data, written)

    def _note_not_modeled(self, data: bytes, written: set[str]) -> None:
        """Report the charts outside the model that an edit reached: ``chart.not_modeled``.

        A chart is reached where its part differs from the file as opened (references moved), or
        where the save writes its caches (``written``).
        """
        self._notices = [n for n in self._notices if n.code != "chart.not_modeled"]
        now = _reading.book(data)
        opened = _reading.book(self._opened) if self._opened is not None else None
        reached = set(written)
        for part in _chart_refs.chart_parts(now.parts):
            if opened is None or part not in opened.parts:
                continue
            if now.parts.read(part) != opened.parts.read(part):
                reached.add(part)
        if not reached:
            return
        by_sheet: dict[str, list[str]] = {}
        for sheet, parts in _chart_refs.drawn(now).items():
            outside = [p for p in parts if p in reached and _chart_view.reasons_of(now.chart(p))]
            if outside:
                names_of = _chart_refs.names(now, [sheet])
                by_sheet[sheet] = [names_of.get(p) or p for p in outside]
        for sheet, charts in by_sheet.items():
            names = sorted(set(charts))
            self._notice(Notice(
                "chart.not_modeled", "kept",
                f"{', '.join(names)} {'is' if len(names) == 1 else 'are'} outside what xlcraft "
                "models (Workbook.charts gives the reasons): the references and caches the edits "
                "reached were written as Excel writes them, and every other element kept as "
                "stored",
                sheet=sheet, count=len(names),
            ))  # fmt: skip

    def _has_stale_pivots(self) -> bool:
        """Whether a pivot table may be older than its source: there is one, and an edit."""
        return not self._untouched and _pivot_stale.has_pivots(self._pkg)

    def _note_stale(self, engine: xlrecalc.Workbook, data: bytes) -> None:
        """Report the pivot tables whose source the caller changed and that were not refreshed.

        As the file is saved now: what an earlier save reported is forgotten.
        """
        codes = ("pivot.stale", "pivot.left_to_excel")
        self._notices = [n for n in self._notices if n.code not in codes]
        if not self._has_stale_pivots():
            return
        found: dict[tuple[str, bool], list[_pivot_stale.Stale]] = {}
        for s in _pivot_stale.stale(self, engine, data):
            found.setdefault((s.sheet, s.table.cache.refresh_on_load), []).append(s)
        for (sheet, on_opening), tables in found.items():
            named = ", ".join(f"{s.table.name!r} (of {s.source})" for s in tables)
            one = len(tables) == 1
            old = (
                f"pivot table {named} shows the values from before its source changed" if one
                else f"pivot tables {named} show the values from before their source changed"
            )  # fmt: skip
            them = "it" if one else "them"
            self._notice(Notice(
                "pivot.left_to_excel" if on_opening else "pivot.stale",
                "left_to_excel" if on_opening else "stale",
                f"{old}: Excel refreshes {them} on opening the file, "
                "and any other program reads the old values; refresh_pivots() before the save "
                f"brings {them} up to date" if on_opening else
                f"{old}, and Excel does not refresh {them} on "
                "opening the file: call refresh_pivots() before the save, or have Excel refresh "
                f"{them} on opening with change_pivot_table(refresh_on_open=True)",
                sheet=sheet,
                cells=tuple(s.table.location.ref for s in tables),
                count=len(tables),
                context={"tables": ", ".join(s.table.name for s in tables)},
            ))  # fmt: skip

    def _write_entered(self) -> None:
        """Write entered formulas as Excel stores them, uncomputed (``recalculate="off"``).

        The engine still reads each one, to say whether the file marks it a dynamic array, as
        Excel does; no value is computed or written, and Excel computes them on opening.
        """
        engine, _ = self._engine("off")
        for name, cells in engine.cached_updates().cells.items():
            sheet = self._sheets.get(name)
            if sheet is None:
                continue
            for at, edit in cells.items():
                if at in sheet.entered and edit.formula is not None:
                    self._pkg.sheet(name).set_formula(
                        *at, edit.formula, array_ref=edit.array_ref, dynamic=edit.dynamic,
                        recalculate=True,
                    )  # fmt: skip

    def _set_core_properties(self) -> None:
        """The document properties a save changes, as Excel changes them.

        The modified time, and the last author when ``author`` is given.
        """
        package = self._pkg
        core = next(
            (t for _, kind, t, ext in package.relationships("")
             if kind.endswith("/core-properties") and not ext),
            None,
        )  # fmt: skip
        if core is None or not package.exists(core):
            return
        now = self._utc().strftime("%Y-%m-%dT%H:%M:%SZ").encode()
        data = package.read(core)
        new = re.sub(
            rb"(<(?:[\w.-]+:)?modified\b[^>]*>)[^<]*(</(?:[\w.-]+:)?modified>)",
            lambda m: m[1] + now + m[2],
            data,
            count=1,
        )
        if self._author:
            name = _xml_text(self._author)
            if re.search(rb"<cp:lastModifiedBy\b", new):
                new = re.sub(
                    rb"(<cp:lastModifiedBy\b[^>]*?)(?:/>|>[^<]*</cp:lastModifiedBy>)",
                    lambda m: m[1] + b">" + name + b"</cp:lastModifiedBy>",
                    new,
                    count=1,
                )
            elif b'xmlns:cp="' in new:
                new = re.sub(
                    rb"</cp:coreProperties>",
                    lambda m: b"<cp:lastModifiedBy>" + name + b"</cp:lastModifiedBy>" + m[0],
                    new,
                    count=1,
                )
        if new != data:
            package.set(core, new)

    def _spilled_over_edits(self, updates: Any) -> bool:
        """Whether a formula's results spill over a cell edited, and so emptied, before."""
        for name, fills in updates.fills.items():
            spills = _held.Boxes((f.r1, f.c1, f.r2, f.c2) for f in fills)
            for at in self._sheets[name].edited if spills and name in self._sheets else ():
                box = spills.at(*at)
                if box is not None and at != box[:2]:
                    return True
        return False

    def _write_updates(self, updates: Any, report: xlrecalc.Report, edited: io.BytesIO) -> None:
        package = self._pkg
        for name, cells in updates.cells.items():
            sheet = package.sheet(name)
            for (row, column), edit in cells.items():
                if edit.formula is None:
                    sheet.set(row, column, edit.value)
                else:
                    sheet.set_formula(
                        row, column, edit.formula, value=edit.value,
                        array_ref=edit.array_ref, dynamic=edit.dynamic,
                    )  # fmt: skip
        with _reading.shared(edited.getvalue(), _io_limits(self._limits)) as book:
            formulas = {
                name: [(f.row, f.column) for f in book.sheet(name).formulas()]
                for name in updates.cached
            }
        for name, lookup in updates.cached.items():
            sheet = package.sheet(name)
            for row, column in formulas[name]:
                value = lookup(row, column)
                spread = (name, row, column) in self._spread and (
                    (row, column) not in self[name].edited
                )
                if value is not None and spread:
                    sheet.set_formula(row, column, self._spread[name, row, column], value=value)
                elif value is not None:
                    sheet.set_cached(row, column, value)
        for name, fills in updates.fills.items():
            for fill in fills:
                package.sheet(name).set_fill(fill)
        for name, marked in updates.recalculate.items():
            for row, column in marked:
                package.sheet(name).mark_recalculate(row, column)
        left: dict[str, list[str]] = {}
        for ref in report.uncomputed:
            package.sheet(ref.sheet).mark_recalculate(ref.row, ref.col)
            left.setdefault(ref.sheet, []).append(address(ref.row, ref.col))
        for name, cells in left.items():
            self._notice(
                Notice(
                    "values.left_to_excel",
                    "left_to_excel",
                    f"{len(cells)} formula cell(s) on {name!r} could not be computed here: they "
                    "keep their values and are marked for Excel to recompute on opening",
                    sheet=name,
                    cells=tuple(cells[:1000]),
                    count=len(cells),
                )
            )

    def close(self) -> None:
        """Release the source file and temporary files. Never saves.

        The bytes of the file as opened, which the first edit of a workbook with charts or pivot
        tables keeps in memory to tell what later edits and saves reach, go too, and so do the
        edited package's bytes and the formula engine read from them.

        The readings of workbooks that edits share, kept by each thread (up to four), go with it:
        all of the calling thread's. Those of a thread where no workbook is closed stay for the
        thread's life.
        """
        if self._package is not None:
            self._package = None
            if self._closing is not None:
                self._closing.close()
            self._opened = None  # read by edits and saves, refused from here on
            # what was read from the package: each read again would need it, which is gone
            self._base = None
            self._snapshot = None
            self._units = None
            self._tables = None
            self._sources_read = {}
            _reading.clear()

    def __enter__(self) -> Self:
        return self

    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        exc: BaseException | None,
        tb: TracebackType | None,
    ) -> None:
        unsaved = exc_type is None and self._package is not None and self._unsaved
        self.close()
        if unsaved:
            warnings.warn(
                "the workbook was closed with edits that were never saved: call save() before "
                "the with block ends (nothing was saved)",
                UnsavedChangesWarning,
                stacklevel=2,
            )


_SHARED_LEFT = re.compile(
    r"(\S+): the master of shared formula (\d+) is replaced while ([A-Z]+\d+) keeps it"
)


def _bytes_of(source: str | os.PathLike[str] | BinaryIO | None) -> bytes:
    """The file a workbook was opened from, whole; a file object is left where it was."""
    assert source is not None
    if isinstance(source, str | os.PathLike):
        return Path(source).read_bytes()
    at = source.tell()
    source.seek(0)
    try:
        return source.read()
    finally:
        source.seek(at)


_SHEET_NAME_CHARACTERS = set("\\/?*[]:")


def _check_sheet_name(name: str, others: list[str]) -> None:
    """Refuse a name Excel does not give a sheet."""
    if (
        not isinstance(name, str)
        or not name
        or len(name) > 31
        or _SHEET_NAME_CHARACTERS & set(name)
        or name.startswith("'")
        or name.endswith("'")
        or name.casefold() == "history"
    ):
        raise RefusedError("sheets.name_invalid", f"Excel gives no sheet the name {name!r}")
    if name.casefold() in {n.casefold() for n in others}:
        raise RefusedError("sheets.name_taken", f"a sheet is already named {name!r}")


def _xml_text(text: str) -> bytes:
    """``text`` as XML character data."""
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").encode("utf-8")


# A table part's name, on its opening tag.
_TABLE_NAME = re.compile(rb"<(?:[\w.-]+:)?table\b[^>]*?\sname=\"([^\"]*)\"")


def _built_from(cache: bytes, table: str) -> bool:
    """Whether a pivot cache's source is the table, by its name."""
    found = re.search(rb'<(?:\w+:)?worksheetSource\b[^>]*?\sname="([^"]*)"', cache)
    return found is not None and unescape(
        found[1].decode(), {"&quot;": '"', "&apos;": "'"}
    ).casefold() == table.casefold()  # fmt: skip


def _within(at: tuple[int, int], box: Box) -> bool:
    return box[0] <= at[0] <= box[2] and box[1] <= at[1] <= box[3]


def _cell_places(cells: dict[str, str | None]) -> set[tuple[int, int]]:
    """The places of the cells an edit sets, by address."""
    return {cell_position(ref) for ref in cells}


def _quoted(name: str) -> str:
    """A sheet's name as a reference writes it, quoted where Excel quotes it."""
    if name.replace("_", "a").isalnum() and not name[0].isdigit():
        return name
    return "'" + name.replace("'", "''") + "'"


def _naive_now(now: dt.datetime | None) -> None:
    """Refuse a clock with a time zone: the edits read local time, as Excel does."""
    if now is not None and now.tzinfo is not None:
        raise ValueError("the clock holds no time zone: give now= as a naive datetime")


def _another_format(
    source: str | os.PathLike[str] | BinaryIO, limits: xlrecalc.ReadLimits | None
) -> str | None:
    """Why a file xlio reads and does not edit is refused; ``None`` for any other file."""
    try:
        with xlio.open(source, limits=_io_limits(limits)) as book:
            form: str = book.format
    except xlio.PackageError:
        return None
    if form == "xlsx":
        return None
    kind = "a binary workbook (.xlsb)" if form == "xlsb" else f"a workbook of the format {form!r}"
    return (
        f"{kind}, which xlcraft does not edit: save it as an Excel Workbook (.xlsx) in Excel "
        "first, then open that file"
    )


def open(  # noqa: A001 - the module's verb, as xlio.open
    source: str | os.PathLike[str] | BinaryIO,
    *,
    platform: PlatformName = None,
    regional_settings: xlformat.RegionalSettings | None = None,
    limits: xlrecalc.ReadLimits | None = None,
    quirks: xlrecalc.Quirks | None = None,
    on_notice: OnNotice = None,
    refit_rows: bool = True,
    refit_columns: bool = True,
    fill_table_columns: bool = True,
    author: str = "",
    now: dt.datetime | None = None,
) -> Workbook:
    """Open an xlsx file to edit it.

    Args:
        source: The file, as a path or a binary file object.
        platform: Which Excel the edits follow: ``"windows"`` (the default) or ``"mac"``.
        regional_settings: The settings of the region Excel runs in, an
            ``xlformat.RegionalSettings`` (``RegionalSettings("de-DE")`` for Germany); ``None`` (the
            default) is the platform's en-US. What :meth:`Sheet.enter` and :meth:`Sheet.write_text`
            type is read by them, and shown and recomputed texts, fitted widths and the labels of
            pivot tables follow them. A formula given to :meth:`Sheet.set_formula`, a number format
            given to :meth:`Sheet.format`, and the formulas, numbers and number formats the file
            stores stay in their en-US form.
        limits: What reading and recomputing the file may cost; ``ReadLimits.UNTRUSTED`` for
            files from people you do not trust.
        quirks: Which of Excel's quirks recalculation, the values read and pivot tables reproduce
            (:class:`Quirks`); ``None`` (the default): all, the values Excel gives.
            Two are pivot tables'. ``Quirks(pivot_wrong_subtotals=False)`` gives the right figure
            where Excel's tables give a wrong one; ``Quirks(pivot_incomplete_totals=False)`` counts
            every row in the totals of a table that shows a maximum, a minimum or a product, where
            Excel leaves rows out (the grand total of a count of names is empty there).
        on_notice: Called with each notice; ``"ignore"`` drops them; ``None`` collects them in
            :attr:`Workbook.notices`.
        refit_rows: Refit a row without a height set by hand when a line break is typed into
            it with :meth:`Sheet.enter`, as Excel does.
        refit_columns: Widen a column not sized by hand when a number or date typed with
            :meth:`Sheet.enter` does not fit, as Excel does. A value written by
            :meth:`Sheet.set` never widens one, as a script's write in Excel does not.
        fill_table_columns: A formula entered in a table's data row fills its column, as
            Excel's "Fill formulas in tables to create calculated columns" (on by default, an
            application setting): through :meth:`Sheet.set_formula` and :meth:`Sheet.enter`,
            in a column whose other data cells are empty or in a calculated column. ``False``
            sets the one cell, as Excel with the setting off.
        author: The name written wherever Excel writes who edited the workbook: the last
            author on saving (``cp:lastModifiedBy``), and, as they come, a new workbook's
            creator, a new note's author and a new threaded comment's person. Excel takes these
            from two places that can differ: its "User name" option for a note's author, and
            the signed-in account's name for the creator, the last author and a threaded
            comment's person. xlcraft writes this one name in all of them, as Excel does when the
            two are the same. Never read from the system. Empty (the default): no name is
            written, and the file keeps the names it has.
        now: The clock the edits read, a ``datetime`` in local time as Excel reads it:
            ``TODAY`` and ``NOW`` when formulas are recomputed, and a date filter's period
            (:class:`filters.DateDynamic`); ``None`` (the default) reads the system's clock
            each time, as Excel does. It is also the time the file records: when the workbook
            was created (:func:`new`) and saved (``dcterms:modified``), and when a comment or
            reply was written, and when a pivot table was refreshed. Give one for values that do
            not change from run to run; the ids Excel makes anew (a new workbook's GUIDs, revision
            and thread ids) stay random, as Excel's are. It holds no time zone, as a cell's time
            holds none: a naive ``datetime``.

    Raises:
        xlio.PackageError: The file is refused (not a workbook, encrypted, past the limits, or a
            binary workbook, ``.xlsb``: save it as ``.xlsx`` in Excel first).
        TypeError: ``regional_settings`` is no ``xlformat.RegionalSettings``; nothing is opened.
        ValueError: ``now`` with a time zone, or ``platform`` neither Excel's; nothing is opened.
    """
    _naive_now(now)
    viewer = Viewer.of(platform, regional_settings)
    closing = contextlib.ExitStack()
    try:
        package = closing.enter_context(
            xlio.edit.open(
                source,
                limits=_io_limits(limits),
                platform=platform,
                builtin_formats=viewer.currency_codes,
            )
        )
    except xlio.PackageError as exc:
        if (refusal := _another_format(source, limits)) is not None:
            raise xlio.PackageError(refusal) from exc
        raise
    return Workbook(
        package,
        source,
        platform=platform,
        regional_settings=viewer.regional_settings,
        limits=limits,
        quirks=quirks,
        on_notice=on_notice,
        closing=closing,
        author=author,
        refit_rows=refit_rows,
        refit_columns=refit_columns,
        fill_table_columns=fill_table_columns,
        now=now,
    )


def new(
    *,
    platform: PlatformName = None,
    regional_settings: xlformat.RegionalSettings | None = None,
    quirks: xlrecalc.Quirks | None = None,
    on_notice: OnNotice = None,
    refit_rows: bool = True,
    refit_columns: bool = True,
    fill_table_columns: bool = True,
    author: str = "",
    now: dt.datetime | None = None,
) -> Workbook:
    """A new workbook, as Excel's File > New makes it on ``platform``; save it with a path.

    One sheet, ``Sheet1``, in the workbook Excel makes on that platform (capture
    ``new_workbook``: Excel for Windows writes an 11-point Normal font and 15-point rows, Excel
    for Mac a 12-point font and 16-point rows). ``author`` is written as the creator and the
    last author, as Excel writes the signed-in name; empty, neither is written. The other
    arguments are :func:`open`'s.

    Raises:
        ValueError: ``platform`` is neither Excel's, or ``now`` has a time zone.
    """
    _naive_now(now)
    name = str(getattr(platform, "name", platform or "windows")).lower()
    if name not in ("windows", "mac"):
        raise ValueError(f"platform must be 'windows' or 'mac': {platform!r}")
    viewer = Viewer.of(platform, regional_settings)
    closing = contextlib.ExitStack()
    package = closing.enter_context(
        xlio.edit.open(
            io.BytesIO(blank_workbook(name, author, now.astimezone(dt.UTC) if now else None)),
            limits=None,
            platform=name,
            builtin_formats=viewer.currency_codes,
        )
    )
    return Workbook(
        package,
        None,
        platform=platform,
        regional_settings=viewer.regional_settings,
        quirks=quirks,
        on_notice=on_notice,
        closing=closing,
        author=author,
        refit_rows=refit_rows,
        refit_columns=refit_columns,
        fill_table_columns=fill_table_columns,
        now=now,
    )


LineOwn = dict[int, xlio.edit.ColumnChange | xlio.edit.RowChange]


def _own_lines(data: bytes, sheet: str, box: Box, rows: bool) -> LineOwn:
    """The whole lines of ``box`` with a size, hiding, format or outline level of their own.

    Each as the change that gives another line the same.
    """
    out: LineOwn = {}
    with _reading.shared(data) as book:
        read = book.sheet(sheet)
        if rows:
            for n, f in read.rows.items():
                if box[0] <= n <= box[2] and (
                    f.custom_height or f.hidden or f.custom_format or f.outline_level
                ):
                    out[n] = xlio.edit.RowChange(
                        height=f.height if f.custom_height or f.hidden else None,
                        custom_height=f.custom_height or None,
                        hidden=f.hidden or None,
                        style=f.style if f.custom_format and f.style else None,
                        outline_level=f.outline_level or None,
                        collapsed=f.collapsed or None,
                    )  # fmt: skip
        else:
            for span in read.columns:
                for n in range(max(span.min, box[1]), min(span.max, box[3]) + 1):
                    out[n] = xlio.edit.ColumnChange(
                        width=span.width if span.raw_width is not None else None,
                        custom_width=span.custom_width if span.raw_width is not None else None,
                        best_fit=span.best_fit or None,
                        hidden=span.hidden or None,
                        style=span.style or None,
                        outline_level=span.outline_level or None,
                        collapsed=span.collapsed or None,
                    )  # fmt: skip
    return out


def _reset_lines(
    writer: xlio.edit.Sheet, own: LineOwn, box: Box, to: tuple[int, int], rows: bool
) -> None:
    """Whole lines cut and pasted on their sheet, first step: both ends to the defaults.

    The source lines and the destination lines go back to the sheet's defaults (capture
    ``line_sizes``, both platforms; xlio's ``line_reset``).
    """
    first, last = (box[0], box[2]) if rows else (box[1], box[3])
    offset = (to[0] if rows else to[1]) - first
    for n in range(first, last + 1):
        for line in (n, n + offset):
            if rows:
                writer.reset_rows(line, line)
            else:
                writer.reset_columns(line, line)


def _set_lines(
    writer: xlio.edit.Sheet, own: LineOwn, box: Box, to: tuple[int, int], rows: bool
) -> None:
    """Second step: each destination line takes the source line's own size and format.

    Its size, hiding, format and outline level; a source line leaves its outline level (Excel's
    cut moves it).
    """
    offset = (to[0] if rows else to[1]) - (box[0] if rows else box[1])
    for n, change in own.items():
        if isinstance(change, xlio.edit.RowChange):
            if change.outline_level:
                writer.set_rows(n, n, xlio.edit.RowChange(outline_level=0))
            writer.set_rows(n + offset, n + offset, change)
        else:
            if change.outline_level:
                writer.set_columns(n, n, xlio.edit.ColumnChange(outline_level=0))
            writer.set_columns(n + offset, n + offset, change)
