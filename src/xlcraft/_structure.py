"""Structural edits: rows and columns inserted or deleted, cells shifted, sheets renamed or deleted.

Every part an edit changes is changed through ``xlrecalc.structure`` (formulas, cells, merges,
conditional formats, validation, tables, notes, drawings' anchors, charts' series, pivot tables
and caches, a sheet's own places, defined names) and written through ``xlio.edit``'s part layer.
A part whose places the edit would have to move and that neither moves yet (slicers, custom
views, ...) refuses the edit with an ``UnsupportedError`` before anything
changes: nothing is left in place silently.
"""

from __future__ import annotations

import html
import io
import re
import zipfile
from collections.abc import Collection, Iterable
from dataclasses import dataclass

import xlio
from xlrecalc import structure

from xlcraft import _chart_refs, _reading
from xlcraft._errors import RefusedError, UnsupportedError
from xlcraft._held import pivot_boxes
from xlcraft._held import within as _within
from xlcraft._layout import Layout, LineSizes, drawn_box, picture_box
from xlcraft._measure import LARGEST
from xlcraft._refs import MAX_COLUMN, MAX_ROW, PlatformName, address, area

# A sheet's relationships, by the last segment of their type, for an edit of its rows or columns.
# Kept: nothing in them depends on a cell's place. Tables move (``edit_table``).
_KEPT = {"printerSettings", "hyperlink", "image", "package", "oleObject"}
# A slicer's and a timeline's parts name their caches and hold no cell, so an edit of rows or
# columns keeps them; their shapes move in the drawing, as every object's.
_SLICERS = {"slicer", "timeline"}
# A form control's properties: its links move (``edit_control_properties``) on every sheet.
_CONTROLS = {"ctrlProp"}
# Moved with the sheet's notes (``edit_notes``, ``edit_note_shapes``, ``edit_threaded_comments``).
_NOTES = {"comments", "vmlDrawing", "threadedComment"}
# Moved by xlrecalc's calls for them: the drawing (edit_drawing) and pivot tables
# (edit_pivot_table) of the edited sheet.
_MOVED = {"drawing", "pivotTable"}
# Refused by copies and moves, which do not move them yet.
_LATER = {
    "drawing": "structure.drawing",
    "pivotTable": "structure.pivot_table",
}
_PIVOT_NAME = re.compile(rb'<(?:\w+:)?pivotTableDefinition\b[^>]*?\sname="([^"]*)"')
_PIVOT_CACHE = re.compile(r"xl/pivotCache/pivotCacheDefinition\d*\.xml")
# Parts anywhere in the package that may name a sheet, and must change when that sheet's rows or
# columns move, or when it is renamed or deleted. Pivot caches are moved (edit_pivot_cache), and
# charts a drawing shows through xlio's chart model (_chart_refs): neither is listed here.
_NAMING = [
    (re.compile(r"xl/slicerCaches/.*\.xml"), "structure.slicer"),
    (re.compile(r"xl/timelineCaches/.*\.xml"), "structure.timeline"),
    (re.compile(r"xl/queryTables/.*\.xml"), "structure.query_table"),
    (re.compile(r"xl/connections\.xml"), "structure.connection"),
    (re.compile(r"xl/xmlMaps\.xml|xl/tables/tableSingleCells\d*\.xml"), "structure.xml_map"),
]
# Elements of a sheet that hold places.
_PLACES = [
    (re.compile(rb"<(?:\w+:)?autoFilter\b"), "structure.auto_filter"),
    (re.compile(rb"<(?:\w+:)?sortState\b"), "structure.sort_state"),
    (re.compile(rb"<(?:\w+:)?(?:rowBreaks|colBreaks)\b"), "structure.page_breaks"),
    (re.compile(rb"<(?:\w+:)?sparklineGroups\b"), "structure.sparklines"),
    (re.compile(rb"<(?:\w+:)?ignoredErrors\b"), "structure.ignored_errors"),
    (re.compile(rb"<(?:\w+:)?protectedRanges\b"), "structure.protected_ranges"),
    (re.compile(rb"<(?:\w+:)?scenarios\b"), "structure.scenarios"),
    (re.compile(rb"<(?:\w+:)?dataConsolidate\b"), "structure.data_consolidate"),
    (re.compile(rb"<(?:\w+:)?cellWatches\b"), "structure.cell_watches"),
    (re.compile(rb"<(?:\w+:)?customSheetViews\b"), "structure.custom_views"),
    (re.compile(rb"<(?:\w+:)?oleObjects\b"), "structure.ole_objects"),
    (re.compile(rb"<(?:\w+:)?controls\b"), "structure.controls"),
    (re.compile(rb"<(?:\w+:)?webPublishItems\b"), "structure.web_publish"),
]
# Elements of the edited sheet that hold places xlrecalc's edit_sheet does not move yet; the rest
# of the list above it moves (captures structure_sheet, structure_ranges, structure_extras,
# structure_sort in xlrecalc; structure_objects here).
_SHEET_PLACES = [
    (pattern, code)
    for pattern, code in _PLACES
    if code
    in (
        "structure.sort_state",  # not exercised by structure_objects (Excel drops its sort)
        "structure.web_publish",  # not in structure_objects
        "structure.data_consolidate",
        "structure.custom_views",
    )
]
# What a move of cells refuses on its sheet and in the controls' links, which xlrecalc's capture
# of OLE objects and controls (structure_controls) does not cover for copies and moves.
_CONTROL_PARTS = re.compile(r"xl/ctrlProps/.*\.xml")
_CONTROL_PLACES = [
    (pattern, code)
    for pattern, code in _PLACES
    if code in ("structure.ole_objects", "structure.controls")
]
# What a deleted sheet's own parts may be, to be removed with it.
_REMOVABLE = {
    "table",
    "printerSettings",
    "hyperlink",
    "image",
    "comments",
    "vmlDrawing",
    "threadedComment",
    "drawing",
    "chart",
    "chartUserShapes",
    "chartStyle",
    "chartColorStyle",
}


@dataclass(frozen=True, slots=True)
class Lines:
    """Where a row or column edit moves a cell: ``count`` signed (negative: deleted)."""

    rows: bool
    at: int
    count: int
    span: tuple[int, int] | None = None

    def line(self, n: int) -> int | None:
        """A row (or column) number after the edit; ``None``: deleted."""
        if self.count > 0:
            return n + self.count if n >= self.at else n
        gone = -self.count
        if self.at <= n < self.at + gone:
            return None
        return n - gone if n >= self.at + gone else n

    def cell(self, row: int, column: int) -> tuple[int, int] | None:
        """A cell's place after the edit; ``None``: deleted."""
        along, across = (row, column) if self.rows else (column, row)
        if self.span is not None and not self.span[0] <= across <= self.span[1]:
            return row, column
        moved = self.line(along)
        if moved is None:
            return None
        return (moved, column) if self.rows else (row, moved)

    @property
    def whole(self) -> bool:
        return self.span is None


def _kind(rel_type: str) -> str:
    return rel_type.rsplit("/", 1)[-1]


def _mentions(data: bytes, name: str) -> bool:
    """Whether a part's text may name sheet ``name`` (a false yes only refuses an edit)."""
    text = data.decode("utf-8", "replace").casefold()
    forms = {name, name.replace("&", "&amp;"), name.replace("'", "''"), name.replace("'", "&apos;")}
    return any(form.casefold() in text for form in forms)


class Plan:
    """A structural edit on the package as it stands, checked and then applied."""

    def __init__(
        self, package: xlio.edit.Package, data: bytes, limits: xlio.ReadLimits | None = None
    ) -> None:
        self._pkg = package
        self._data = data
        self._limits = limits
        self._charts: dict[str, list[xlio.Chart]] | None = None
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            self.names = z.namelist()
        self.sheets = {name: package.sheet(name).part for name in package.sheet_names}
        self._chart_sheets: dict[str, str] | None = None

    def part_of(self, sheet: str) -> str:
        """A sheet's part, a chart sheet's too (``sheets``: the worksheets' alone)."""
        if sheet in self.sheets:
            return self.sheets[sheet]
        if self._chart_sheets is None:
            self._chart_sheets = {
                s.name: s.part.lstrip("/") for s in _reading.book(self._data, self._limits)
            }
        return self._chart_sheets[sheet]

    def rels(self, part: str) -> list[tuple[str, str, str, bool]]:
        folder, _, base = part.rpartition("/")
        name = f"{folder}/_rels/{base}.rels" if folder else f"_rels/{base}.rels"
        return self._pkg.relationships(part) if name in self.names else []

    def tables(self, sheet: str) -> list[tuple[str, bytes]]:
        return [
            (target, self._pkg.read(target))
            for _, kind, target, external in self.rels(self.part_of(sheet))
            if not external and _kind(kind) == "table"
        ]

    def table_copies(self, sheet: str, box: Box) -> dict[str, tuple[str, int, int]]:
        """The tables ``box`` holds whole, each with the name, row and column offsets of its copy.

        Excel gives a copy an id one past the workbook's highest and the source's name with that
        id plus one after it (capture ``table_copy_names``, both platforms: ``Sales`` with one
        table in the workbook is copied as ``Sales3``; a copy of ``Sales3`` is ``Sales34``).
        """
        ids = [
            int(m[1])
            for name in self.sheets
            for _, data in self.tables(name)
            for m in [re.search(rb'<table\b[^>]*?\sid="(\d+)"', data)]
            if m
        ]
        highest = max(ids, default=0)
        out = {}
        for _, data in self.tables(sheet):
            name = re.search(rb'<table\b[^>]*?\sdisplayName="([^"]+)"', data)
            ref = re.search(rb'<table\b[^>]*?\sref="([^"]+)"', data)
            if name is None or ref is None:
                continue
            r1, c1, r2, c2 = area(ref[1].decode())
            if box[0] <= r1 and r2 <= box[2] and box[1] <= c1 and c2 <= box[3]:
                highest += 1
                out[name[1].decode()] = (
                    f"{name[1].decode()}{highest + 1}",
                    r1 - box[0],
                    c1 - box[1],
                )
        return out

    def pivot_parts(self, sheet: str) -> list[str]:
        return [
            target
            for _, kind, target, external in self.rels(self.part_of(sheet))
            if not external and _kind(kind) == "pivotTable"
        ]

    def pivots(self, sheet: str) -> list[bytes]:
        """The sheet's pivot tables' parts."""
        return [
            self._pkg.read(target)
            for _, kind, target, external in self.rels(self.part_of(sheet))
            if not external and _kind(kind) == "pivotTable"
        ]

    def unsupported(self, code: str, sheet: str, what: str) -> UnsupportedError:
        return UnsupportedError(
            code, f"{what}, which xlcraft does not move yet: nothing was changed", sheet=sheet
        )

    @property
    def charts(self) -> dict[str, list[xlio.Chart]]:
        """Each sheet's charts, as its drawing shows them, before the edit."""
        if self._charts is None:
            parts = _chart_refs.chart_parts(self.names)
            self._charts = _chart_refs.shown(self._data, self._limits) if parts else {}
        return self._charts

    def check_naming(self, sheet: str, why: str) -> None:
        """Refuse when a part that may name ``sheet`` would have to change."""
        for part in self.names:
            for pattern, code in _NAMING:
                if pattern.fullmatch(part) and _mentions(self._pkg.read(part), sheet):
                    raise self.unsupported(code, sheet, f"{why} would change {part}")

    def whole_pivots(self, sheet: str, lines: Lines) -> list[str]:
        """The pivot tables of ``sheet`` a deletion of ``lines`` takes whole, report filters too.

        Excel removes them, as Clear All over each, then deletes the lines (capture
        ``pivot_whole``, both platforms). xlrecalc's ``refusal`` refuses a deletion through part
        of a table (``rows.pivot_table``), as Excel makes none.
        """
        if lines.count >= 0:
            return []
        out = []
        for xml in self.pivots(sheet):
            name, boxes = pivot_boxes(xml)
            if boxes and all(
                lines.cell(r, c) is None
                for r1, c1, r2, c2 in boxes for r in (r1, r2) for c in (c1, c2)
            ):  # fmt: skip
                out.append(name)
        return out

    def check_lines(self, sheet: str, edit: structure.Edit) -> None:
        """Excel's refusals, then the parts a row or column edit of ``sheet`` cannot move yet."""
        part = self.sheets[sheet]
        xml = self._pkg.read(part)
        tables = [data for _, data in self.tables(sheet)]
        reason = structure.refusal(edit, xml, tables, self.pivots(sheet))
        if reason is not None:
            raise RefusedError(reason.code, f"Excel makes no such edit: {reason}", sheet=sheet)
        for _, kind, target, external in self.rels(part):
            k = _kind(kind)
            if external or k in (_KEPT | _NOTES | _MOVED | _CONTROLS | _SLICERS) or k == "table":
                continue
            raise self.unsupported(f"structure.{k}", sheet, f"the edit would move {target}")
        for table, _ in self.tables(sheet):
            for _, kind, sub, external in self.rels(table):
                if not external:
                    raise self.unsupported(
                        f"structure.{_kind(kind)}", sheet, f"the edit would move {sub}"
                    )
        for pattern, code in _SHEET_PLACES:
            if pattern.search(xml):
                raise self.unsupported(code, sheet, "the edit would move places on the sheet")
        self.check_naming(sheet, "the edit")

    def made(
        self, edit: structure.Edit, tables_of: str | None, *, deleting: bool = False
    ) -> tuple[structure.Edit, dict[str, str | None], list[tuple[str, bytes, bytes | None]]]:
        """The edit as Excel makes it, the cells it sets, and the edited sheet's tables moved.

        A table the edit removes comes with ``None``.
        """
        tables = self.tables(tables_of) if tables_of is not None else []
        made, cells = structure.effective_edit(edit, [data for _, data in tables])
        moved = []
        if tables_of is not None and not deleting:
            for target, data in tables:
                moved.append((target, data, structure.edit_table(data, made)))
        return made, cells, moved

    def apply(
        self,
        made: structure.Edit,
        cells: dict[str, str | None],
        tables: list[tuple[str, bytes, bytes | None]],
        *,
        edited: str | None,
        deleted: str | None = None,
        made_lines: bool = False,
        notes_moved: bool = False,
        platform: object = None,
        charts: bool = True,
        unlinked: Collection[str] = (),
    ) -> None:
        """Make the edit on every part it changes, in xlrecalc's documented order.

        Every worksheet, the edited sheet's tables, drawing and pivot tables, every sheet's
        legacy drawing and form controls' properties, every chart and pivot cache, and the
        workbook part. ``charts=False``: the charts are left as they are (a sort moves cells
        alone, none of the ranges a chart reads). ``unlinked``: the chart parts of pivot charts
        whose tables this edit removed first: what references they still have, those of charts
        without caches, stay as stored (xlio's capture ``pivot_chart_unlink``).
        """
        sizes = None
        if edited is not None and (made_lines or notes_moved):
            sizes = self._sizes(edited, platform)
        if edited is not None and made_lines and sizes is not None:
            self._move_objects(edited, made, sizes)
        # the deleted sheet's own names the other sheets' formulas read, before they are edited:
        # those stay as the workbook's, reading #REF!, and Excel deletes the rest
        in_use: set[str] | None = None
        if deleted is not None:
            in_use = set()
            for name, part in self.sheets.items():
                if name != deleted:
                    in_use |= structure.names_read(self._pkg.read(part), deleted)
        for name, part in self.sheets.items():
            if name == deleted:
                continue  # its part goes
            here = name == edited
            old = self._pkg.read(part)
            new = structure.edit_sheet(
                old, made, sheet=name, edited=here, cells=cells if here else None,
                sizes=sizes if here else None,
            )  # fmt: skip
            if new != old:
                self._pkg.set(part, new)
        for target, old_table, new_table in tables:
            if new_table is None:
                self._pkg.remove(target)  # with the sheet's <tablePart> for it
            elif new_table != old_table:
                self._pkg.set(target, new_table)
        for name in self.sheets:
            if name == deleted:
                continue
            here = name == edited
            moved = here and (made_lines or notes_moved)
            self._move_notes(name, made, notes=moved, sizes=sizes if here else None)
        if charts:
            _chart_refs.move(
                self._pkg, self.charts, made, deleted=deleted,
                kept=self._taken_pivots(made, edited, deleted),
                unshown=self._unshown_charts(), kept_parts=unlinked,
            )  # fmt: skip
        for part in self.names:
            if not _PIVOT_CACHE.fullmatch(part):
                continue
            if not self._pkg.exists(part):
                continue  # a deleted sheet's
            old_part = self._pkg.read(part)
            new_part = structure.edit_pivot_cache(old_part, made)
            if new_part != old_part:
                self._pkg.set(part, new_part)
        workbook = self._pkg.workbook_part
        old = self._pkg.read(workbook)
        new = structure.edit_workbook(old, made, names_in_use=in_use)
        if new != old:
            self._pkg.set(workbook, new)

    def _unshown_charts(self) -> list[xlio.Chart]:
        """The chart parts no sheet's drawing shows, read by their names."""
        parts = _chart_refs.chart_parts(self.names)
        return _chart_refs.unshown(self._data, self.charts, self._limits) if parts else []

    def _taken_pivots(
        self, made: structure.Edit, edited: str | None, deleted: str | None
    ) -> set[tuple[str, str]]:
        """The pivot tables the edit takes whole, as (sheet, name), each case aside."""
        out = set()
        for sheet in {s for s in (edited, deleted) if s is not None}:
            for target in self.pivot_parts(sheet):
                xml = self._pkg.read(target)
                if sheet == deleted or structure.edit_pivot_table(xml, made) is None:
                    name = _PIVOT_NAME.search(xml)
                    if name is not None:
                        out.add((sheet.casefold(), html.unescape(name[1].decode()).casefold()))
        return out

    def _sizes(self, sheet: str, platform: object) -> structure.Sizes:
        """The sheet's row and column sizes before the edit, on ``platform``, to lay out anchors."""
        styles = next(
            (t for _, k, t, ext in self.rels(self._pkg.workbook_part)
             if not ext and _kind(k) == "styles"),
            None,
        )  # fmt: skip
        xml = self._pkg.read(self.sheets[sheet])
        given = self._pkg.read(styles) if styles is not None else None
        try:
            return structure.sheet_sizes(xml, given, platform=platform)
        except LookupError:  # a Normal font that is not measured: the face to measure it in
            buffer = io.BytesIO()
            self._pkg.save_to(buffer)
            layout = Layout(buffer.getvalue(), sheet, platform)  # type: ignore[arg-type]
            size = layout.normal.size
            if layout.default_height is None:  # its rows are measured too
                size = min(size, LARGEST)
            drawn = (
                '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f'<fonts><font><sz val="{size:g}"/><name val="{layout.normal.name}"/></font>'
                "</fonts>"
                '<cellStyleXfs><xf fontId="0"/></cellStyleXfs><cellXfs><xf fontId="0" xfId="0"/>'
                '</cellXfs><cellStyles><cellStyle name="Normal" xfId="0" builtinId="0"/>'
                "</cellStyles></styleSheet>"
            )
            return structure.sheet_sizes(xml, drawn.encode(), platform=platform)

    def _move_objects(self, sheet: str, made: structure.Edit, sizes: structure.Sizes) -> None:
        """The edited sheet's drawing anchors and pivot tables, moved with its rows and columns."""
        part = self.sheets[sheet]
        for _, kind, target, external in self.rels(part):
            k = _kind(kind)
            if external or k not in _MOVED:
                continue
            old = self._pkg.read(target)
            if k == "drawing":
                new = structure.edit_drawing(old, made, sizes=sizes)
            else:
                moved = structure.edit_pivot_table(old, made)
                # a table the edit takes whole was removed before it (Workbook._structural)
                assert moved is not None, target
                new = moved
            if new != old:
                self._pkg.set(target, new)

    def _move_notes(
        self, sheet: str, made: structure.Edit, *, notes: bool, sizes: structure.Sizes | None
    ) -> None:
        """A sheet's legacy drawing and its controls' properties after the edit.

        With ``notes`` (the edited sheet, its rows or columns changed), its notes and threaded
        comments move with their cells, and its notes' and controls' shapes with them, laid out
        through ``sizes``; on every sheet the controls' links move as references.
        """
        part = self.sheets[sheet]
        xml = self._pkg.read(part)
        boxes = set(re.findall(rb'<(?:\w+:)?legacyDrawing\b[^>]*?r:id="([^"]+)"', xml))
        for rid, kind, target, external in self.rels(part):
            k = _kind(kind)
            if external:
                continue
            old = self._pkg.read(target)
            if k == "vmlDrawing" and rid.encode() in boxes:
                new = structure.edit_note_shapes(old, made, sizes=sizes, sheet=sheet)
            elif k in _CONTROLS:
                new = structure.edit_control_properties(old, made, sheet=sheet)
            elif notes and k == "comments":
                new = structure.edit_notes(old, made)
            elif notes and k == "threadedComment":
                new = structure.edit_threaded_comments(old, made)
            else:
                continue
            if new != old:
                self._pkg.set(target, new)

    def deleted_parts(self, sheet: str) -> list[str]:
        """The parts only ``sheet`` uses, which go with it; refuses one it cannot remove."""
        part = self.part_of(sheet)
        closure: list[str] = []
        todo = [part]
        while todo:
            source = todo.pop()
            for _, kind, target, external in self.rels(source):
                if external or target in closure:
                    continue
                k = _kind(kind)
                if k not in _REMOVABLE:
                    raise self.unsupported(
                        _LATER.get(k, f"structure.{k}"), sheet, f"deleting it would remove {target}"
                    )
                closure.append(target)
                todo.append(target)
        outside = [name for name in self.names if name not in closure and name != part]
        used = {
            target
            for source in outside
            if not source.endswith(".rels")
            for _, _, target, external in self.rels(source)
            if not external
        }
        return [target for target in closure if target not in used]


Box = tuple[int, int, int, int]
# a drawing a block takes along: its part, its anchor, the corner it starts at, the cells it covers
_Going = tuple[str, re.Match[bytes], re.Match[bytes], Box | None]


_REF = re.compile(rb'\bref="([A-Z]+[0-9]+(?::[A-Z]+[0-9]+)?)"')
_EMPTY_NOTES = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns='
    b'"http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors/><commentList/>'
    b"</comments>"
)


def _empty_shapes(like: bytes) -> bytes:
    """A notes drawing with no shape, declaring the block of shape ids ``like`` declares."""
    found = _IDMAP.search(like)
    block = found.group(2) if found else b"1"
    return (
        b'<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:'
        b'office:office"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="'
        + block
        + b'"/></o:shapelayout></xml>'
    )


_SHAPE_ID = re.compile(rb"_x0000_s(\d+)")
_IDMAP = re.compile(rb'(<o:idmap\b[^>]*\bdata=")([^"]*)"')


def shape_block(vml: bytes) -> int:
    """The highest block of shape ids a notes drawing declares or uses (1024 ids a block)."""
    found = _IDMAP.search(vml)
    declared = [int(n) for n in found.group(2).split(b",") if n.strip()] if found else []
    used = [int(n) // 1024 for n in _SHAPE_ID.findall(vml)]
    return max([*declared, *used], default=0)


class Paste:
    """A copy or move of a block of cells, checked and then applied on a :class:`Plan`."""

    def __init__(
        self, plan: Plan, kind: str, sheet: str, box: Box, to_sheet: str, targets: list[Box],
        platform: PlatformName,
    ) -> None:  # fmt: skip
        self.plan, self.kind, self.sheet, self.box = plan, kind, sheet, box
        self.to_sheet, self.targets = to_sheet, targets
        self.across = to_sheet != sheet
        self._platform = platform
        self._sizes: Layout | None = None
        self._going: list[_Going] | None = None
        self._by_copy: bool | None = None

    @property
    def _lines(self) -> Layout:
        """The sheet's columns and rows, read when a drawing's place first needs them."""
        if self._sizes is None:
            self._sizes = Layout(self.plan._data, self.sheet, self._platform)
        return self._sizes

    def _related(self, sheet: str, kind: str) -> list[tuple[str, str]]:
        part = self.plan.sheets[sheet]
        return [
            (rid, target)
            for rid, k, target, external in self.plan.rels(part)
            if not external and _kind(k) == kind
        ]

    def check(self, edit: structure.Edit, handled: Collection[str] = ()) -> None:
        """Refuse what Excel refuses and what xlcraft does not write yet, before any change.

        Excel's refusals and the parts the paste would make that are not written yet, both
        coded by xlrecalc; then, for a move, a part naming the sheet not rewritten yet.
        """
        plan = self.plan
        xml = plan._pkg.read(plan.sheets[self.sheet])
        tables = [data for _, data in plan.tables(self.sheet)]
        there = plan._pkg.read(plan.sheets[self.to_sheet]) if self.across else None
        there_tables = [data for _, data in plan.tables(self.to_sheet)] if self.across else []
        threads = [plan._pkg.read(t) for _, t in self._related(self.sheet, "threadedComment")]
        drawings = [plan._pkg.read(t) for _, t in self._related(self.sheet, "drawing")]
        reason = structure.refusal(
            edit, xml, tables, plan.pivots(self.sheet),
            destination=there, destination_tables=there_tables,
            threaded_comments=threads[0] if threads else None,
            drawing=drawings[0] if drawings else None, handled=handled,
        )  # fmt: skip
        if reason is not None:
            if reason.code.startswith("copy."):
                raise UnsupportedError(
                    reason.code, f"{reason}, which xlcraft does not write yet: nothing was changed",
                    sheet=self.sheet,
                )  # fmt: skip
            raise RefusedError(reason.code, f"Excel makes no such edit: {reason}", sheet=self.sheet)
        if self._drawings_by_xlio and "copy.drawing" not in handled:
            raise UnsupportedError(  # one whose corner is outside the block goes with it too
                "copy.drawing",
                "the block takes a drawing along that xlcraft does not copy yet (a slicer or a "
                "timeline, a chart of a newer kind): nothing was changed",
                sheet=self.sheet,
            )  # fmt: skip
        if self.kind == "move":
            plan.check_naming(self.sheet, "moving its cells")
            for part in plan.names:
                if _CONTROL_PARTS.fullmatch(part) and _mentions(plan._pkg.read(part), self.sheet):
                    raise plan.unsupported(
                        "structure.form_control",
                        self.sheet,
                        f"moving its cells would change {part}",
                    )
        source_xml = plan._pkg.read(plan.sheets[self.sheet])
        for pattern, code in _CONTROL_PLACES:
            if pattern.search(source_xml):  # Excel copies or moves the objects inside the block
                raise plan.unsupported(code, self.sheet, "the paste would copy or move them")

    def comments_by_copy(self) -> bool:
        """Whether xlio's ``copy_comments`` copies the block's notes and threads.

        For a copy whose tiles leave the block's own cells alone (xlio reads the source as it
        is at the save); a copy onto its own block keeps xlrecalc's notes and refuses threads.
        """
        if self.kind != "copy":
            return False
        if self.across:
            return True
        return not any(_meets(tile, self.box) for tile in self.targets)

    def drawings_by_copy(self) -> bool:
        """Whether xlio copies, or takes to the other sheet, every drawing the block takes along.

        Tried on a package of its own, so that a drawing it does not write (a slicer, a chart of
        Excel 2016's newer kinds, an object related to anything but an image or a chart) is
        refused before any change.
        """
        if self._by_copy is None:
            self._by_copy = self._taken() == [] or self._drawings_tried()
        return self._by_copy

    def _drawings_tried(self) -> bool:
        tried = xlio.edit.open(io.BytesIO(self.plan._data), limits=self.plan._limits)
        with tried as package:
            try:
                self.copy_drawings(package)
                package.save_to(io.BytesIO())  # what xlio checks as it writes a drawing
            except ValueError:
                return False
        return True

    def copy_drawings(self, package: xlio.edit.Package) -> dict[str, str]:
        """Copy the drawings the block takes along, or move them to the other sheet, by xlio.

        Gives each chart part that went with its new part (a cut's, or the last tile's).
        """
        charts: dict[str, str] = {}
        if not self._taken():
            return charts
        writer = package.sheet(self.to_sheet)
        goes = writer.copy_drawings if self.kind == "copy" else writer.move_drawings
        box = self.box
        sizes = LineSizes(self.plan._data, self._platform)
        for tile in self.targets:
            charts = goes(
                self.sheet, address(box[0], box[1]) + ":" + address(box[2], box[3]),
                rows=tile[0] - box[0], columns=tile[1] - box[1],
                column_width=sizes.column_width, row_height=sizes.row_height,
            )  # fmt: skip
        return charts

    @property
    def _drawings_by_xlio(self) -> bool:
        """Whether the block's drawings become new parts: copied, or cut to another sheet."""
        return self.kind == "copy" or self.across

    def handled(self, tables: bool) -> set[str]:
        """The ``copy.`` codes whose parts xlio makes for this paste."""
        out = {"copy.table"} if tables else set()
        if not tables and self.inside_tables():
            out.add("copy.table_growth")
        if self.comments_by_copy():
            out.add("copy.threaded_comments")
        if self._drawings_by_xlio and self.drawings_by_copy():
            out.add("copy.drawing")
        return out

    def _taken(self) -> list[_Going]:
        """The drawings a block copied or cut takes along, whatever they are.

        Each with its part, its anchor, the corner it starts at, and for a two-cell anchor the
        cells it covers. One goes where the block reaches to within one cell of each of its
        edges, unless it is fixed to the sheet (capture ``drawing_cut``; a chart
        too, copied too, as in xlio's ``chart_copy_edges`` and ``drawing_move``).
        """
        if self._going is not None:
            return self._going
        out = []
        box = self.box
        near = (box[0] - 1, box[1] - 1, box[2] + 1, box[3] + 1)
        for _, part in self._related(self.sheet, "drawing"):
            for anchor in _ANY_ANCHOR.finditer(self.plan._pkg.read(part)):
                start = _CORNER_FROM.search(anchor[0])
                if start is None or b'editAs="absolute"' in anchor[0][: anchor[0].index(b">")]:
                    continue
                c1, x1, r1, y1 = (int(n) for n in start.groups()[1:])
                end = _CORNER_TO.search(anchor[0])
                if end is not None:
                    c2, x2, r2, y2 = (int(n) for n in end.groups()[1:])
                else:
                    ext = _EXTENT.search(anchor[0])
                    if ext is None:
                        continue
                    to = picture_box(
                        self._lines, r1 + 1, c1 + 1, int(ext[1]), int(ext[2]), (x1, y1)
                    ).anchor.to
                    assert to is not None
                    c2, x2, r2, y2 = to.column, to.column_offset, to.row, to.row_offset
                # an edge on a line's start ends in the line before it
                covered = (
                    r1 + 1, c1 + 1, max(r2 + (y2 > 0), r1 + 1), max(c2 + (x2 > 0), c1 + 1),
                )  # fmt: skip
                if _inside(near, *covered[:2]) and _inside(near, *covered[2:]):
                    out.append((part, anchor, start, None if end is None else covered))
        self._going = out
        return out

    def _move_drawings(self) -> None:
        """Move the drawings the block takes along, their place in z-order kept.

        One that sizes with its cells covers as many of them where it lands; one that does not
        keeps its size (capture ``drawing_cut``).
        """
        down, right = self.targets[0][0] - self.box[0], self.targets[0][1] - self.box[1]
        whole_lines = (self.box[0], self.box[2]) == (1, MAX_ROW) or (
            self.box[1], self.box[3]) == (1, MAX_COLUMN)  # fmt: skip
        taken = self._taken()
        if not taken:
            return
        sizes = self._lines
        for part, anchor, start, covered in reversed(taken):

            def corner(m: re.Match[bytes], row: int, column: int, *at: int) -> bytes:
                p = m[1]
                x, y = at or (int(m[3]), int(m[5]))
                return (
                    b"<%scol>%d</%scol><%scolOff>%d</%scolOff><%srow>%d</%srow><%srowOff>%d</%srowOff>"
                    % (p, column, p, p, x, p, p, row, p, p, y, p)
                )

            old = anchor[0]
            head = old[: old.index(b">")]
            c1, x1, r1, y1 = (int(n) for n in start.groups()[1:])
            new = old
            if covered is not None:
                end = _CORNER_TO.search(old)
                assert end is not None
                c2, x2, r2, y2 = (int(n) for n in end.groups()[1:])
                at = (r2 + down, c2 + right, x2, y2)
                if b'editAs="oneCell"' in head and not whole_lines:
                    size = drawn_box(sizes, xlio.Anchor(
                        "twoCell", from_=xlio.Marker(c1, x1, r1, y1),
                        to=xlio.Marker(c2, x2, r2, y2),
                    ))  # fmt: skip
                    assert size is not None
                    to = picture_box(
                        sizes, r1 + down + 1, c1 + right + 1, size[2], size[3], (x1, y1)
                    ).anchor.to
                    assert to is not None
                    at = (to.row, to.column, to.column_offset, to.row_offset)
                new = new[: end.start()] + corner(end, *at) + new[end.end() :]
            moved = corner(start, r1 + down, c1 + right)
            new = new[: start.start()] + moved + new[start.end() :]
            xml = self.plan._pkg.read(part)
            self.plan._pkg.set(part, xml[: anchor.start()] + new + xml[anchor.end() :])

    def inside_tables(self) -> bool:
        """Whether every table the paste meets, or lands beside, holds each tile it meets.

        Cells pasted onto a table's header or body leave the table as it was, its header
        naming the columns anew (captures ``overwrites`` and ``overwrites_2``, both
        platforms); a paste onto the row below or the column after one, and one onto a
        totals row, are not captured. A table moved whole with its block
        is no obstacle.
        """
        found = False
        for _, data in self.plan.tables(self.to_sheet):
            ref = re.search(rb'<(?:\w+:)?table\b[^>]*?\sref="([A-Z]+\d+:[A-Z]+\d+)"', data)
            if ref is None:
                return False
            box = area(ref[1].decode())
            if self.kind == "move" and not self.across and _within(box, self.box):
                continue
            totals = re.search(rb'<(?:\w+:)?table\b[^>]*?\stotalsRowCount="(\d+)"', data)
            body = (*box[:2], box[2] - (int(totals[1]) if totals else 0), box[3])
            for tile in self.targets:
                if _meets((*box[:2], box[2] + 1, box[3] + 1), tile):
                    if not _within(tile, body):
                        return False
                    found = True
        return found

    def notes_written_over(self) -> bool:
        """Whether a note (a thread's placeholder too) is on a cell the copy writes."""
        notes = [
            area(ref.decode())
            for _, target in self._related(self.to_sheet, "comments")
            for ref in _REF.findall(self.plan._pkg.read(target))
        ]
        return any(_meets(n, tile) for n in notes for tile in self.targets)

    def notes_needed(self) -> bool:
        """Whether notes go to another sheet that has no notes part yet."""
        if not self.across:
            return False
        notes = [
            area(ref.decode())
            for _, target in self._related(self.sheet, "comments")
            for ref in _REF.findall(self.plan._pkg.read(target))
        ]
        box = self.box
        inside = any(
            n[0] <= box[2] and box[0] <= n[2] and n[1] <= box[3] and box[1] <= n[3] for n in notes
        )
        return inside and not self._related(self.to_sheet, "comments")

    def apply(
        self, made: structure.Edit, cells: dict[str, str | None], *, notes: bool = True
    ) -> None:
        """Make the copy or move on every worksheet, the notes, charts, caches and names.

        ``notes=False``: the notes and threads are left to the caller (xlio's copies).
        """
        plan, package = self.plan, self.plan._pkg
        source = package.read(plan.sheets[self.sheet])
        for name, part in plan.sheets.items():
            old = package.read(part)
            here = name == self.sheet
            new = structure.edit_sheet(
                old, made, sheet=name, edited=here, cells=cells if here else None,
                source=source if self.across and name == self.to_sheet else None,
            )  # fmt: skip
            if new != old:
                package.set(part, new)
        if notes:
            self._notes(made)
        if self.kind == "move" and not self.across:
            self._move_drawings()
        if self.kind == "move":
            _chart_refs.move(package, plan.charts, made, unshown=plan._unshown_charts())
            for part in plan.names:
                if not _PIVOT_CACHE.fullmatch(part):
                    continue
                old = package.read(part)
                new = structure.edit_pivot_cache(old, made)
                if new != old:
                    package.set(part, new)
        old = package.read(package.workbook_part)
        new = structure.edit_workbook(old, made)
        if new != old:
            package.set(package.workbook_part, new)

    def _notes(self, made: structure.Edit) -> None:
        """Notes, their boxes and threads of both sheets (a note written over goes)."""
        package = self.plan._pkg
        boxes_of = {}
        for sheet in {self.sheet, self.to_sheet}:
            xml = package.read(self.plan.sheets[sheet])
            boxes_of[sheet] = set(
                re.findall(rb'<(?:\w+:)?legacyDrawing\b[^>]*?r:id="([^"]+)"', xml)
            )
        source_parts = {
            k: next((package.read(t) for rid, t in self._related(self.sheet, k)
                     if k != "vmlDrawing" or rid.encode() in boxes_of[self.sheet]), None)
            for k in ("comments", "vmlDrawing")
        }  # fmt: skip
        for sheet in {self.sheet, self.to_sheet}:
            for rid, kind, target, external in self.plan.rels(self.plan.sheets[sheet]):
                k = _kind(kind)
                if external:
                    continue
                given = None
                if self.across and sheet == self.to_sheet:
                    given = source_parts.get(k) or (_EMPTY_NOTES if k == "comments" else None)
                old = package.read(target)
                if k == "comments":
                    new = structure.edit_notes(old, made, source=given)
                elif k == "vmlDrawing" and rid.encode() in boxes_of[sheet]:
                    if self.across and sheet == self.to_sheet and given is None:
                        given = _empty_shapes(old)
                    new = structure.edit_note_shapes(old, made, source=given)
                elif k == "threadedComment":
                    new = structure.edit_threaded_comments(old, made)
                else:
                    continue
                if new != old:
                    package.set(target, new)


# an anchor of a drawing whatever its root's prefix, and its corners' cells and offsets
_ANY_ANCHOR = re.compile(rb"<((?:[\w.-]+:)?)(twoCellAnchor|oneCellAnchor)\b[^>]*>.*?</\1\2>", re.S)
_PLACE = (
    rb"\s*<((?:[\w.-]+:)?)col>(\d+)</\1col>\s*<\1colOff>(-?\d+)</\1colOff>"
    rb"\s*<\1row>(\d+)</\1row>\s*<\1rowOff>(-?\d+)</\1rowOff>"
)
_CORNER_FROM = re.compile(rb"(?<=from>)" + _PLACE)
_CORNER_TO = re.compile(rb"(?<=[<:]to>)" + _PLACE)
_EXTENT = re.compile(rb'<(?:[\w.-]+:)?ext cx="(\d+)" cy="(\d+)"')


def _inside(box: Box, row: int, column: int) -> bool:
    return box[0] <= row <= box[2] and box[1] <= column <= box[3]


def _meets(a: Box, b: Box) -> bool:
    return a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]


def shifted(cells: Iterable[tuple[int, int]], lines: Lines) -> set[tuple[int, int]]:
    out = set()
    for row, column in cells:
        moved = lines.cell(row, column)
        if moved is not None:
            out.add(moved)
    return out
