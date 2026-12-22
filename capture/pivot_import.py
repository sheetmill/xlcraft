"""xlio's pivot captures, copied for the end-to-end tests of ``Sheet.refresh_pivot`` and
``Sheet.add_pivot_table`` (``tests/test_pivot*.py``; CAPTURING.md names each suite's test):
``pivot_import``.

    uv run python -m capture.pivot_import extract XLIO   # tests/captures/xlio/ from ../xlio
    git -C ../xlio archive main | tar -x -C XLIO
    uv run python -m capture.pivot_import tabular XLIO   # the tabular bases, built in XLIO
    uv run python -m capture.pivot_import options XLIO   # pivot_options' bases, built in XLIO
    uv run python -m capture.pivot_import tabular-functions XLIO  # pivot_tabular_functions'
    uv run python -m capture.pivot_import shapes XLIO    # pivot_shapes' bases, built in XLIO
    uv run python -m capture.pivot_import pages XLIO     # pivot_pages' workbooks, copied
    uv run python -m capture.pivot_import group XLIO     # pivot_group's workbooks, copied
    uv run python -m capture.pivot_import areas XLIO     # AREAS_BUILT built, AREAS_COPIED copied
    uv run python -m capture.pivot_import build-options XLIO  # pivot_build_options' builds, bases
    uv run python -m capture.pivot_import source-change XLIO  # pivot_source_change's bases
    uv run python -m capture.pivot_import group-changes XLIO  # pivot_group_changes' bases
    uv run python -m capture.pivot_import layouts XLIO   # the bases of LAID, built in XLIO
    uv run python -m capture.pivot_import gone XLIO      # the bases of GONE, built in XLIO
    uv run python -m capture.pivot_import changes XLIO   # pivot_changes' bases, built in XLIO
    uv run python -m capture.pivot_import moved XLIO     # pivot_moved's bases, built in XLIO
    uv run python -m capture.pivot_import field-moves XLIO  # pivot_field_moves' workbooks, copied
    uv run python -m capture.pivot_import regroup XLIO   # pivot_regroup's workbooks, copied
    uv run python -m capture.pivot_import remove XLIO    # pivot_remove's bases, built in XLIO
    uv run python -m capture.pivot_import source XLIO    # pivot_source's bases, built in XLIO
    uv run python -m capture.pivot_import slicer-settings XLIO  # pivot_slicer_settings, copied
    uv run python -m capture.pivot_import grouped-slicers XLIO  # pivot_grouped_slicers, copied
    uv run python -m capture.pivot_import conditions XLIO  # pivot_conditions, copied
    uv run python -m capture.pivot_import driven XLIO    # the bases of DRIVEN, built in XLIO
    uv run python -m capture.pivot_import forms XLIO     # pivot_outline's and FORMS' bases, built
    uv run python -m capture.pivot_import sliced XLIO    # the bases of SLICED, built in XLIO
    uv run python -m capture.pivot_import chart-unlink XLIO  # pivot_chart_unlink, copied
    uv run python -m capture.pivot_import chart-features XLIO  # chart_features, copied
    uv run python -m capture.pivot_import chart-format XLIO  # chart_format, copied
    uv run python -m capture.pivot_import chart-edges XLIO  # chart_copy_edges, built and copied
    uv run python -m capture.pivot_import drawing-move XLIO  # drawing_move, copied
    uv run python -m capture.pivot_import chart-moved XLIO  # pivot_chart_moved, copied
    uv run python -m capture.pivot_import chart-additions XLIO  # chart_additions, copied
    uv run python -m capture.pivot_import chart-series-color XLIO  # chart_series_color, copied
    uv run python -m capture.pivot_import chart-insert-bare XLIO  # chart_insert_bare, copied

Nothing is driven here. xlio's captures ``pivot_refresh`` and ``pivot_spill`` (Excel for Windows by
a job, Excel for Mac by AppleScript) keep each case's workbook before the refresh, Excel's
workbook after it (Windows), and both platforms' recordings: the pivot cache definition, its
records, the pivot table part and each cell of sheet ``Pivot``. Its capture ``pivot_widths``
records the columns Excel fits refreshing ``pivot_refresh``'s ``basic`` table with a long text
above it or a narrower source (:data:`WIDTHS_LONG`, :data:`WIDTHS_NARROW`); its capture
``pivot_fit`` the columns Excel fits refreshing that table with longer labels (:data:`FIT_LONG`)
after one change to its definition (:data:`FIT_CHANGES`: another style, headers off; its tabular
case is left out), and building it on them (Windows). ``extract`` copies them byte for byte from
an xlio checkout (its ``tests/files/pivot_refresh``, ``tests/files/pivot_spill``,
``tests/captures/pivot_*.tsv`` and ``tests/captures/windows/pivot_*.tsv``) into
``tests/captures/xlio/``. ``tabular`` imports xlio's captures ``pivot_tabular`` and
``pivot_tabular_formats`` (tables in tabular form, the latter with dates and numbers on the
rows): xlio builds their bases at test time, so it runs xlio's own ``_base`` for every case in
xlio's own environment (``uv run --locked`` in XLIO, an archive of xlio's main), writes each base
with its times fixed and revision ids numbered, without the document's names, into
``tests/captures/xlio/files/<suite>/<case>.xlsx`` with the range each case copies from ``Next``
(``<case>.ref``), and copies both platforms' recordings and the Windows jobs byte for byte.
``options`` imports xlio's capture ``pivot_options`` (values shown as another value, subtotals by
function, items sorted by a data field's values, each a change to one of five tables Excel
built) the same way: each case's base as xlio's ``_base`` makes it, into
``tests/captures/xlio/files/pivot_options/<case>.xlsx``, and the recordings and Windows job;
:func:`format_records` is that capture's second record step (``capture/pivot_formats.py``,
``cells``). ``tabular-functions`` imports xlio's capture ``pivot_tabular_functions`` (subtotals by
function in tabular form, over ``pivot_options``' tables) the same way, and ``shapes`` xlio's
capture ``pivot_shapes`` (several items chosen on a page field, tables without row or column
fields, format records on a grand column, the values on the rows under two compact row fields).
``pages`` copies xlio's capture ``pivot_pages`` (tables with page fields, report filters, every
item shown) byte for byte: each case's workbook Excel for Windows built (``<case>.before.xlsx``)
and refreshed (``<case>.after.xlsx``), both platforms' recordings and the Windows job. ``group``
copies xlio's capture ``pivot_group`` the same way: each case's workbook Excel for Mac grouped
(``<case>.grouped.xlsx``: dates by periods or days, numbers by a step, fixed bounds, three items
grouped by hand), and the recordings of both platforms' refreshes; with them xlio's capture
``pivot_autogroup`` (Windows: the grouping Excel gives a date field ticked in the field list,
``auto.grouped.xlsx``, refreshed). ``areas`` imports the rest of the captures xlio's chain test
refreshes through ``compute``:
:data:`AREAS_BUILT` as ``options`` does (grand totals and subtotals changed, fields sorted by
their items and other field settings, items filtered out, outline and other layouts with
formats, formats on page fields, the values field before a column field, the values field anywhere
among the row or column fields, formats on tables with two column fields), :data:`AREAS_COPIED`
as ``pages`` does (row, column and data field combinations; data functions).
``build-options`` imports xlio's capture ``pivot_build_options`` (Excel for Windows building a
pivot table with one setting each, 33 cases): Excel's builds (``<case>.before.xlsx``) byte for
byte, each case's base (the workbook before the build, made by xlio's own ``bases`` in xlio's own
environment, as ``options`` makes them: ``<case>.base.xlsx``), the recordings and the job.
``source-change`` imports xlio's capture ``pivot_source_change`` (a source whose headers were
renamed or which gained a column, refreshed: 13 cases) as ``options`` does.
:func:`records` and
:func:`widths_records` are xlio's record steps (``capture/pivot_refresh.py`` and
``capture/pivot_widths.py``, ``records``), so a workbook xlcraft refreshes is read the way
Excel's were.
Each suite of three workbooks or more is then packed (:mod:`capture.archives`): a workbook "copied
byte for byte" has its parts so.
"""

from __future__ import annotations

import argparse
import io
import itertools
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

from capture import archives

TARGET = Path(__file__).resolve().parents[1] / "tests" / "captures" / "xlio"
_REFRESHED_BY = re.compile(rb'(\brefreshedBy=")[^"]*(")')


# xlio's capture pivot_widths (capture/pivot_widths.py): a long text put above the table, and the
# refresh's source narrowed to one product (``basic``'s rows with every Product Apple)
WIDTHS_LONG = "a text far wider than any of the pivot table's own cells"
WIDTHS_NARROW = [
    ["Region", "Product", "Amount", "Units"],
    *[[region, "Apple", amount, units] for region, amount, units in (
        ("East", 10, 1), ("East", 20, 2), ("West", 30, 3), ("West", 40, 4), ("North", 50, 5),
        ("North", 60, 6), ("East", 70, 7), ("West", 80, 8))],
]  # fmt: skip


# xlio's capture pivot_fit (capture/pivot_fit.py): pivot_refresh's BASIC_AFTER with longer labels,
# and each refresh case's change to the table's pivotTableStyleInfo
FIT_LONG = [
    ["Region", "Product", "Amount", "Units"],
    ["Eastern seaboard region", "Apple (Granny Smith)", 11, 1],
    ["Eastern seaboard region", "Banana", 20, 2],
    ["Western mountain region", "Apple (Granny Smith)", 30, 3],
    ["Western mountain region", "Avocado", 40, 4],
    ["South", "Banana", 50, 5],
    ["South", "Cherry, sour", 60, 6],
    ["Eastern seaboard region", "Cherry, sour", 70, 7],
    ["Western mountain region", "Banana", 80, 8],
]
FIT_CHANGES: dict[str, dict[str, str]] = {
    "long": {},
    "medium9": {"name": "PivotStyleMedium9"},
    "dark2": {"name": "PivotStyleDark2"},
    "light1": {"name": "PivotStyleLight1"},
    "headers_off": {"showRowHeaders": "0", "showColHeaders": "0"},
}


def fit_base(data: bytes, case: str) -> bytes:
    """``data``, a package, its pivot table's style info changed as ``pivot_fit``'s ``case``."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                for attr, value in FIT_CHANGES[case].items():
                    pattern = rb"(<pivotTableStyleInfo\b[^>]*?\s" + attr.encode() + rb')="[^"]*"'
                    part, n = re.subn(pattern, rb'\1="' + value.encode() + b'"', part)
                    assert n == 1
            dst.writestr(info, part, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def widths_records(data: bytes) -> list[list[str]]:
    """Sheet ``Pivot``'s columns and the pivot table's location (xlio's ``pivot_widths``)."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        book = z.read("xl/workbook.xml").decode()
        rels = z.read("xl/_rels/workbook.xml.rels").decode()
        rid = re.search(r'<sheet name="Pivot"[^>]*r:id="([^"]+)"', book)
        assert rid is not None
        target = re.search(rf'<Relationship\b[^>]*Id="{rid[1]}"[^>]*>', rels)
        assert target is not None
        name = re.search(r'Target="([^"]+)"', target[0])
        assert name is not None
        sheet = z.read("xl/" + name[1].removeprefix("/xl/")).decode()
        tables = [n for n in z.namelist() if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)]
        location = re.search(r"<location\b[^>]*>", z.read(tables[0]).decode()) if tables else None
    out = [["location", "", location[0] if location else "none"]]
    out += [["col", m[1], m[0]] for m in re.finditer(r'<col min="(\d+)"[^>]*/>', sheet)]
    return out


def extract(xlio: Path) -> list[Path]:
    """Copy xlio's pivot refresh files and recordings into ``tests/captures/xlio``."""
    made = []
    (TARGET / "windows").mkdir(parents=True, exist_ok=True)
    for sub, suite in itertools.product(("", "windows"), ("pivot_widths", "pivot_fit")):
        source = xlio / "tests" / "captures" / sub / f"{suite}.tsv"
        made.append(Path(shutil.copyfile(source, TARGET / sub / f"{suite}.tsv")))
    for suite in ("pivot_refresh", "pivot_spill"):
        files = TARGET / "files" / suite
        files.mkdir(parents=True, exist_ok=True)
        for path in sorted((xlio / "tests" / "files" / suite).glob("*.xlsx")):
            made.append(Path(shutil.copyfile(path, files / path.name)))
        (TARGET / "windows").mkdir(parents=True, exist_ok=True)
        for sub in ("", "windows"):
            source = xlio / "tests" / "captures" / sub / f"{suite}.tsv"
            made.append(Path(shutil.copyfile(source, TARGET / sub / f"{suite}.tsv")))
    return made


TABULAR = ("pivot_tabular", "pivot_tabular_formats")
_TABULAR_BUILD = """
import sys
from pathlib import Path
from capture import pivot_tabular, pivot_tabular_formats
out = Path(sys.argv[1])
for suite, refs in ((pivot_tabular, pivot_tabular._ref),
                    (pivot_tabular_formats, lambda case: pivot_tabular_formats.REF)):
    folder = out / suite.SUITE
    folder.mkdir(parents=True, exist_ok=True)
    for case in suite.CASES:
        (folder / f"{case}.xlsx").write_bytes(suite._base(case))
        (folder / f"{case}.ref").write_text(refs(case) + "\\n")
"""


_UID = re.compile(rb'(\bxr\d*:uid=")\{[0-9A-F-]{36}\}(")')


def _steady(data: bytes) -> bytes:
    """``data``, a package, with its revision ids numbered in order of first use and its times
    fixed, its parts' in the archive too (``copies_import``'s ids, apart from an extension's
    own ``uri``)."""
    from capture.copies_import import _TIMES

    with zipfile.ZipFile(io.BytesIO(data)) as src:
        infos = src.infolist()
        bodies = {i.filename: src.read(i) for i in infos}
    count = itertools.count(1)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as dst:
        for info in infos:
            body = _UID.sub(lambda m: m[1] + b"{00000000-0000-4000-8000-%012d}" % next(count)
                            + m[2], bodies[info.filename])  # fmt: skip
            for pattern, fixed in _TIMES:
                body = pattern.sub(fixed, body)
            info.date_time = (1980, 1, 1, 0, 0, 0)  # the parts xlio adds carry the clock's
            dst.writestr(info, body)
    return out.getvalue()


def _unnamed(data: bytes) -> bytes:
    """``data``, a package, without the document's creator and last author; its caches are
    refreshed by ``user``, the placeholder xlio's builder writes and the recordings hold."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == "docProps/core.xml":
                body = re.sub(rb"<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>", b"", body)
                body = re.sub(rb"<dc:creator>[^<]*</dc:creator>", b"", body)
            elif info.filename.startswith("xl/pivotCache/pivotCacheDefinition"):
                body = _REFRESHED_BY.sub(rb"\1user\2", body)
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


_SUITE_BUILD = """
import importlib
import sys
from pathlib import Path
suite = importlib.import_module("capture." + sys.argv[2])
folder = Path(sys.argv[1]) / sys.argv[2]
folder.mkdir(parents=True, exist_ok=True)
for case in suite.CASES:
    (folder / f"{case}.xlsx").write_bytes(suite._base(case))
"""


_MOVES = """
import importlib, sys
suite = importlib.import_module("capture." + sys.argv[1])
print("case\\tworkbook\\tsteps")
for case, (layout, *_, steps) in suite.CASES.items():
    name = layout if isinstance(layout, str) else case
    print(case, f"{name}.xlsx", " ".join(s["op"] for s in steps), sep="\\t")
"""


def options(xlio: Path, suite: str = "pivot_options") -> list[Path]:
    """Build ``suite``'s bases in xlio's own tree and copy its recordings and job."""
    made = []
    with tempfile.TemporaryDirectory() as scratch:
        subprocess.run(["uv", "run", "-q", "--locked", "python", "-c", _SUITE_BUILD, scratch,
                        suite], cwd=xlio, check=True)  # fmt: skip
        target = TARGET / "files" / suite
        target.mkdir(parents=True, exist_ok=True)
        for built in sorted((Path(scratch) / suite).glob("*.xlsx")):
            (target / built.name).write_bytes(_unnamed(_steady(built.read_bytes())))
            made.append(target / built.name)
    for name in (f"{suite}.tsv", f"windows/{suite}.tsv", f"windows/{suite}.job.json"):
        made.append(Path(shutil.copyfile(xlio / "tests" / "captures" / name, TARGET / name)))
    return made


def changes(xlio: Path) -> list[Path]:
    """Import xlio's capture ``pivot_changes``: an existing table's settings, values, items and
    source changed, and each copy then refreshed on the other platform. Many cases open the same
    workbook: each is written once, named for the first that opens it, ``cases.tsv`` naming every
    case's."""
    suite = "pivot_changes"
    made = []
    with tempfile.TemporaryDirectory() as scratch:
        subprocess.run(["uv", "run", "-q", "--locked", "python", "-c", _SUITE_BUILD, scratch,
                        suite], cwd=xlio, check=True)  # fmt: skip
        target = TARGET / "files" / suite
        target.mkdir(parents=True, exist_ok=True)
        named: dict[bytes, str] = {}
        rows = []
        for built in sorted((Path(scratch) / suite).glob("*.xlsx")):
            data = _unnamed(_steady(built.read_bytes()))
            if data not in named:
                named[data] = built.name
                (target / built.name).write_bytes(data)
                made.append(target / built.name)
            rows.append(f"{built.stem}\t{named[data]}")
        (target / "cases.tsv").write_text("\n".join(["case\tworkbook", *rows]) + "\n")
        made.append(target / "cases.tsv")
    for name in (suite, f"{suite}_refreshed"):
        for path in (f"{name}.tsv", f"windows/{name}.tsv", f"windows/{name}.job.json"):
            source = xlio / "tests" / "captures" / path
            made.append(Path(shutil.copyfile(source, TARGET / path)))
    return made


def field_moves(xlio: Path, suite: str = "pivot_field_moves") -> list[Path]:
    """Copy xlio's capture ``pivot_field_moves``, or ``pivot_regroup``, Windows: each workbook
    before the steps, without the document's names, the recording and its job. ``cases.tsv`` names
    each case's workbook and its steps."""
    target = TARGET / "files" / suite
    target.mkdir(parents=True, exist_ok=True)
    made = []
    for path in sorted((xlio / "tests" / "files" / suite).glob("*.xlsx")):
        (target / path.name).write_bytes(_unnamed(path.read_bytes()))
        made.append(target / path.name)
    listed = subprocess.run(
        ["uv", "run", "-q", "--locked", "python", "-c", _MOVES, suite], cwd=xlio, check=True,
        capture_output=True, text=True,
    ).stdout  # fmt: skip
    (target / "cases.tsv").write_text(listed, encoding="utf-8")
    made.append(target / "cases.tsv")
    for name in (f"windows/{suite}.tsv", f"windows/{suite}.job.json"):
        made.append(Path(shutil.copyfile(xlio / "tests" / "captures" / name, TARGET / name)))
    return made


def copied(xlio: Path, suite: str) -> list[Path]:
    """Copy ``suite``'s workbooks, recordings and job from xlio's tree byte for byte."""
    target = TARGET / "files" / suite
    target.mkdir(parents=True, exist_ok=True)
    made = [
        Path(shutil.copyfile(path, target / path.name))
        for path in sorted((xlio / "tests" / "files" / suite).glob("*.xlsx"))
    ]
    for name in (f"{suite}.tsv", f"windows/{suite}.tsv", f"windows/{suite}.job.json"):
        made.append(Path(shutil.copyfile(xlio / "tests" / "captures" / name, TARGET / name)))
    return made


_EDGES_BUILD = """
import sys
from pathlib import Path
from capture import chart_copy_edges as suite
suite.RESULT[:] = [Path()]
NS = 'xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle"'
suite.chart_template.excel_part = lambda _, part, __: (
    f"<cs:{'chartStyle' if 'style' in part else 'colorStyle'} {NS}/>".encode())
for case in suite.CASES:
    (Path(sys.argv[1]) / f"{case}.xlsx").write_bytes(suite.base(case))
"""


def chart_edges(xlio: Path) -> list[Path]:
    """Import xlio's capture ``chart_copy_edges``: its bases built in xlio's own tree, each once
    (``cases.tsv`` names every case's), and its recordings and job. Excel's style and colors
    parts, which xlio does not ship, are an empty element in the ``styled`` bases."""
    suite = "chart_copy_edges"
    target = TARGET / "files" / suite
    target.mkdir(parents=True, exist_ok=True)
    made = []
    with tempfile.TemporaryDirectory() as scratch:
        subprocess.run(["uv", "run", "-q", "--locked", "python", "-c", _EDGES_BUILD, scratch],
                       cwd=xlio, check=True)  # fmt: skip
        named: dict[bytes, str] = {}
        rows = []
        for built in sorted(Path(scratch).glob("*.xlsx")):
            data = _alike(_unnamed(_steady(built.read_bytes())))
            if data not in named:
                named[data] = built.name
                (target / built.name).write_bytes(data)
                made.append(target / built.name)
            rows.append(f"{built.stem}\t{named[data]}")
    (target / "cases.tsv").write_text("\n".join(["case\tworkbook", *rows]) + "\n")
    return [*made, target / "cases.tsv", *recordings(xlio, suite)]


def _alike(data: bytes) -> bytes:
    """``data`` with its random ids (``creationId``) numbered, so that two builds agree."""
    count = itertools.count(1)
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = re.sub(
                rb'(creationId\b[^>]*?\bid="|uniqueId val="\{[0-9A-F]{8}-)[^"]*(")',
                lambda m: m[1] + (b"{00000000-0000-4000-9000-%012d}" % next(count)
                                  if m[1].startswith(b"creation")
                                  else b"0000-4000-9000-000000000000}") + m[2],
                src.read(info),
            )  # fmt: skip
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def recordings(xlio: Path, suite: str) -> list[Path]:
    """Copy ``suite``'s recordings and job alone, byte for byte: its base is this repository's."""
    return [
        Path(shutil.copyfile(xlio / "tests" / "captures" / name, TARGET / name))
        for name in (f"{suite}.tsv", f"windows/{suite}.tsv", f"windows/{suite}.job.json")
    ]


AREAS_BUILT = ("pivot_totals", "pivot_fields", "pivot_filters", "pivot_layouts",
               "pivot_page_formats", "pivot_values_first", "pivot_values_rows",
               "pivot_col_formats")  # fmt: skip
AREAS_COPIED = ("pivot_combos", "pivot_functions")


def areas(xlio: Path) -> list[Path]:
    """Import :data:`AREAS_BUILT` (bases built in xlio's tree) and :data:`AREAS_COPIED`."""
    made = []
    for suite in AREAS_BUILT:
        made += options(xlio, suite)
    for suite in AREAS_COPIED:
        made += copied(xlio, suite)
    return made


_BUILD_OPTIONS = """
import sys
from pathlib import Path
from capture import pivot_build_options
for case, path in pivot_build_options.bases(Path(sys.argv[1])).items():
    path.rename(Path(sys.argv[1]) / f"{case}.base.xlsx")
"""


def build_options(xlio: Path) -> list[Path]:
    """Import xlio's capture ``pivot_build_options``: Excel's builds and their bases."""
    suite = "pivot_build_options"
    made = copied(xlio, suite)
    target = TARGET / "files" / suite
    with tempfile.TemporaryDirectory() as scratch:
        subprocess.run(["uv", "run", "-q", "--locked", "python", "-c", _BUILD_OPTIONS, scratch],
                       cwd=xlio, check=True)  # fmt: skip
        for built in sorted(Path(scratch).glob("*.base.xlsx")):
            (target / built.name).write_bytes(_unnamed(_steady(built.read_bytes())))
            made.append(target / built.name)
    return made


DRIVEN = ("pivot_slicers", "pivot_slicer_states", "pivot_calc_items")
_DRIVEN_BUILD = """
import importlib, sys
from pathlib import Path
out = Path(sys.argv[1])
for suite in sys.argv[2:]:
    module = importlib.import_module(f"capture.{suite}")
    (out / suite).mkdir()
    names = None if suite == "pivot_slicer_edits" else getattr(module, "NAMES", None)
    for case in names or module.CASES:
        before = getattr(module, "before", None)
        data = before(case) if before else (module.FILES / f"{case}.before.xlsx").read_bytes()
        (out / suite / f"{case}.xlsx").write_bytes(data)
        ref = module.ref(case) if hasattr(module, "ref") else getattr(module, "REF", "")
        (out / suite / f"{case}.ref").write_text((ref or "") + "\\n")
"""


# the values field anywhere on the rows in every form, other rare layouts, report filters across
LAID = ("pivot_values_form", "pivot_more_layouts", "pivot_page_columns")
# items gone beside what names them, labels of dates and numbers, formats with the values field on
# the rows, and a source whose columns changed beside groups, filters, slicers and sorts
GONE = ("pivot_items_gone", "pivot_label_formats", "pivot_formats_rows", "pivot_source_driven")
FORMS = ("pivot_header_labels", "pivot_three_fields")
# slicers and timelines added, removed and connected, and beside other filters; calculated fields
# and items added, changed and deleted (Windows alone: Excel for Mac's AppleScript reaches neither
# a slicer nor the two dialogs)
SLICED = ("pivot_slicer_edits", "pivot_slicer_filters", "pivot_calc_edits")


def driven(xlio: Path, suites: tuple[str, ...] = DRIVEN) -> list[Path]:
    """Import :data:`DRIVEN`: tables slicers and timelines filter, and calculated items.

    With ``suites``, others whose refresh reads a changed source (:data:`FORMS`: tables Excel
    built with outline, tabular and compact fields mixed, and with three fields on an axis;
    :data:`SLICED`).

    Each case's workbook as its refresh opens it, with the range of ``Next`` copied over
    ``Data`` before (``.ref``, empty where none is); the recordings and jobs byte for byte.
    """
    made = []
    with tempfile.TemporaryDirectory() as scratch:
        subprocess.run(["uv", "run", "-q", "--locked", "python", "-c", _DRIVEN_BUILD, scratch,
                        *suites], cwd=xlio, check=True)  # fmt: skip
        for suite in suites:
            target = TARGET / "files" / suite
            target.mkdir(parents=True, exist_ok=True)
            for built in sorted((Path(scratch) / suite).glob("*.xlsx")):
                (target / built.name).write_bytes(_unnamed(_steady(built.read_bytes())))
                ref = built.with_suffix(".ref")
                made += [target / built.name, Path(shutil.copyfile(ref, target / ref.name))]
            for name in (f"{suite}.tsv", f"windows/{suite}.tsv", f"windows/{suite}.job.json"):
                source = xlio / "tests" / "captures" / name
                if suite in SLICED and not source.exists():
                    continue
                made.append(Path(shutil.copyfile(source, TARGET / name)))
    return made


def autogroup(xlio: Path) -> list[Path]:
    """Copy xlio's capture ``pivot_autogroup`` (Windows): the recording and job of Excel
    refreshing the grouping a ticked date field gets (its workbook is ``pivot_group``'s
    ``auto.grouped.xlsx``)."""
    names = ("windows/pivot_autogroup.tsv", "windows/pivot_autogroup.job.json")
    return [Path(shutil.copyfile(xlio / "tests" / "captures" / n, TARGET / n)) for n in names]


def slicer_settings(xlio: Path) -> list[Path]:
    """Copy xlio's capture ``pivot_slicer_settings``, both platforms: the recordings and the job.

    Its workbooks are ``pivot_slicers``', with settings written into their slicers."""
    names = ("pivot_slicer_settings.tsv", "windows/pivot_slicer_settings.tsv",
             "windows/pivot_slicer_settings.job.json")  # fmt: skip
    return [Path(shutil.copyfile(xlio / "tests" / "captures" / n, TARGET / n)) for n in names]


def _list(styles: str, name: str, tag: str) -> list[str]:
    m = re.search(rf"<{name}\b[^>]*?(?:/>|>(.*?)</{name}>)", styles, re.S)
    body = (m[1] or "") if m else ""
    return re.findall(rf"<{tag}\b[^>]*?/>|<{tag}\b[^>]*?>.*?</{tag}>", body, re.S)


def format_records(data: bytes) -> list[list[str]]:
    """Sheet ``Pivot``'s cells: each value and its format resolved (xlio's
    ``capture/pivot_formats.py``, ``records``)."""
    import xlio

    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
    xfs = _list(styles, "cellXfs", "xf")
    fonts, fills = _list(styles, "fonts", "font"), _list(styles, "fills", "fill")
    codes = dict(re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"', styles))
    out = []
    for c in xlio.open(io.BytesIO(data))["Pivot"].cells():
        xf = xfs[c.style]
        a = dict(re.findall(r'(\w+)="([^"]*)"', xf.split(">")[0]))
        align = re.search(r"<alignment[^>]*/>", xf)
        number = a.get("numFmtId", "0")
        flags = " ".join(sorted(k for k in a if k.startswith("apply") or k == "pivotButton"))
        out.append(["cell", f"{c.column},{c.row}", repr(c.value), codes.get(number, number),
                    fonts[int(a.get("fontId", 0))], fills[int(a.get("fillId", 0))],
                    align[0] if align else "", flags])  # fmt: skip
    return out


def tabular(xlio: Path) -> list[Path]:
    """Build the tabular captures' bases in xlio's own tree and copy their recordings."""

    made = []
    with tempfile.TemporaryDirectory() as scratch:
        subprocess.run(["uv", "run", "-q", "--locked", "python", "-c", _TABULAR_BUILD, scratch],
                       cwd=xlio, check=True)  # fmt: skip
        for suite in TABULAR:
            target = TARGET / "files" / suite
            target.mkdir(parents=True, exist_ok=True)
            for built in sorted((Path(scratch) / suite).glob("*.xlsx")):
                (target / built.name).write_bytes(_unnamed(_steady(built.read_bytes())))
                ref = built.with_suffix(".ref")
                made += [target / built.name, Path(shutil.copyfile(ref, target / ref.name))]
    for suite in TABULAR:
        for name in (f"{suite}.tsv", f"windows/{suite}.tsv", f"windows/{suite}.job.json"):
            made.append(Path(shutil.copyfile(xlio / "tests" / "captures" / name, TARGET / name)))
    return made


def _one_line(text: str) -> str:
    return text.replace("\r", "\\r").replace("\n", "\\n").replace("\t", "\\t")


def anonymous(data: bytes) -> bytes:
    """``data``, a package, with every pivot cache's ``refreshedBy`` set to ``user``."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename.startswith("xl/pivotCache/pivotCacheDefinition"):
                body = _REFRESHED_BY.sub(rb"\1user\2", body)
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def _xfs(data: bytes) -> list[str]:
    """The package's cell formats, each as its ``<xf>`` element's text, in index order."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
    block = re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", styles, re.S)
    if block is None:
        return []
    return re.findall(r"<xf\b[^>]*/>|<xf\b[^>]*>.*?</xf>", block[1], re.S)


def _xf(xfs: list[str], index: int) -> str:
    return xfs[index] if index < len(xfs) else ""


def records(data: bytes) -> list[list[str]]:
    """The cache definition, its records, the pivot table part and sheet ``Pivot``'s cells."""
    import xlio

    out = []
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        for name in sorted(z.namelist()):
            if name.startswith(("xl/pivotCache/", "xl/pivotTables/pivotTable")) and not (
                name.endswith(".rels")
            ):
                text = z.read(name).decode()
                text = re.sub(r'\brefreshedDate="[^"]*"', 'refreshedDate="*"', text)
                out.append(["part", re.sub(r"\d+\.xml$", ".xml", name), _one_line(text)])
    with xlio.open(io.BytesIO(data)) as book:
        styles = book.styles
        xfs = _xfs(data)
        for cell in book["Pivot"].cells():
            xf = styles.cell_formats[cell.style] if cell.style < len(styles.cell_formats) else None
            form = "" if xf is None else f"{xf.number_format_id}:{xf.number_format or ''}"
            xml = _xf(xfs, cell.style)
            value = f"{cell.value!r}\t{cell.type}\t{form}\t{xml}"
            out.append(["cell", f"{cell.column},{cell.row}", value])
    return out


_DRIVEN_PARTS = ("xl/pivotCache/", "xl/pivotTables/", "xl/slicerCaches/", "xl/timelineCaches/",
                 "xl/slicers/", "xl/timelines/")  # fmt: skip


def driven_records(data: bytes) -> list[str]:
    """What xlio's capture ``pivot_slicers`` records: the pivot, slicer and timeline parts by name,
    and the cells of the sheets whose names start with ``Pivot``."""
    import xlio

    out = []
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        for name in sorted(z.namelist()):
            if name.startswith(_DRIVEN_PARTS) and not name.endswith(".rels"):
                text = re.sub(
                    r'\brefreshedDate="[^"]*"', 'refreshedDate="*"', z.read(name).decode()
                )
                out.append(f"part\t{name}\t{_one_line(text)}")
    with xlio.open(io.BytesIO(data)) as book:
        formats = book.styles.cell_formats
        xfs = _xfs(data)
        for sheet in book:
            if not sheet.name.startswith("Pivot"):
                continue
            for cell in sheet.cells():
                xf = formats[cell.style] if cell.style < len(formats) else None
                form = "" if xf is None else f"{xf.number_format_id}:{xf.number_format or ''}"
                out.append(f"cell\t{sheet.name}!{cell.column},{cell.row}\t{cell.value!r}\t"
                           f"{cell.type}\t{form}\t{_xf(xfs, cell.style)}")  # fmt: skip
    return out


def slicer_records(data: bytes) -> list[str]:
    """What xlio's capture ``pivot_slicer_edits`` records: :func:`driven_records`, the drawings, the
    workbook's names and the workbook's and sheets' extensions, and the lists of the parts."""
    out = driven_records(data)
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        for name in sorted(z.namelist()):
            text = z.read(name).decode() if name.endswith((".xml", ".rels")) else ""
            if re.fullmatch(r"xl/drawings/drawing\d+\.xml", name):
                out.append(f"part\t{name}\t{_one_line(text)}")
            elif name == "xl/workbook.xml" or re.fullmatch(r"xl/worksheets/\w+\.xml", name):
                found = re.search(r"<extLst>.*</extLst>", text, re.S)
                if name == "xl/workbook.xml":
                    names = re.search(r"<definedNames>.*?</definedNames>", text, re.S)
                    out.append(f"names\t{name}\t{_one_line(names[0]) if names else ''}")
                if found is not None or name == "xl/workbook.xml":
                    out.append(f"extensions\t{name}\t{_one_line(found[0]) if found else ''}")
            elif name == "[Content_Types].xml" or name.endswith(".rels"):
                out.append(f"package\t{name}\t{_one_line(text)}")
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "action",
        choices=[
            "extract",
            "tabular",
            "options",
            "tabular-functions",
            "shapes",
            "pages",
            "group",
            "areas",
            "build-options",
            "group-changes",
            "layouts",
            "gone",
            "changes",
            "moved",
            "field-moves",
            "regroup",
            "remove",
            "source",
            "source-change",
            "driven",
            "forms",
            "sliced",
            "slicer-settings",
            "grouped-slicers",
            "conditions",
            "chart-unlink",
            "chart-features",
            "chart-format",
            "chart-edges",
            "drawing-move",
            "chart-moved",
            "chart-additions",
            "chart-series-color",
            "chart-insert-bare",
        ],
    )
    parser.add_argument("xlio", help="an xlio checkout (tabular: an archive of its main)")
    args = parser.parse_args()
    run = {
        "extract": extract,
        "tabular": tabular,
        "options": options,
        "tabular-functions": lambda xlio: options(xlio, "pivot_tabular_functions"),
        "shapes": lambda xlio: options(xlio, "pivot_shapes"),
        "pages": lambda xlio: copied(xlio, "pivot_pages"),
        "group": lambda xlio: copied(xlio, "pivot_group") + autogroup(xlio),
        "areas": areas,
        "build-options": build_options,
        "layouts": lambda xlio: [p for s in LAID for p in options(xlio, s)],
        "gone": lambda xlio: [p for s in GONE for p in options(xlio, s)],
        "changes": changes,
        "field-moves": field_moves,
        "regroup": lambda xlio: field_moves(xlio, "pivot_regroup"),
        "moved": lambda xlio: options(xlio, "pivot_moved"),
        "group-changes": lambda xlio: options(xlio, "pivot_group_changes"),
        "remove": lambda xlio: options(xlio, "pivot_remove"),
        "source": lambda xlio: options(xlio, "pivot_source"),
        "source-change": lambda xlio: options(xlio, "pivot_source_change"),
        "driven": driven,
        "forms": lambda xlio: options(xlio, "pivot_outline") + driven(xlio, FORMS),
        "sliced": lambda xlio: driven(xlio, SLICED),
        "slicer-settings": slicer_settings,
        "grouped-slicers": lambda xlio: copied(xlio, "pivot_grouped_slicers"),
        "conditions": lambda xlio: copied(xlio, "pivot_conditions"),
        "chart-unlink": lambda xlio: copied(xlio, "pivot_chart_unlink"),
        "chart-features": lambda xlio: copied(xlio, "chart_features"),
        "chart-format": lambda xlio: recordings(xlio, "chart_format"),
        "chart-edges": chart_edges,
        "chart-moved": lambda xlio: recordings(xlio, "pivot_chart_moved"),
        "chart-additions": lambda xlio: recordings(xlio, "chart_additions"),
        "chart-series-color": lambda xlio: recordings(xlio, "chart_series_color"),
        "chart-insert-bare": lambda xlio: recordings(xlio, "chart_insert_bare"),
        "drawing-move": lambda xlio: recordings(xlio, "drawing_move"),
    }[args.action]
    for path in archives.settled(run(Path(args.xlio))):
        print(path)


if __name__ == "__main__":
    main()
