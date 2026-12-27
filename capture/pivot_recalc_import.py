"""xlrecalc's pivot captures of calculated fields, groups by hand and grand totals, copied for
the end-to-end tests of ``Sheet.refresh_pivot`` (``tests/test_pivot_recalc.py``) and, for the
grand totals, ``Sheet.add_pivot_table`` (``tests/test_pivot_grand_totals.py``):
``pivot_recalc_import``.

    git -C ../xlrecalc archive main | tar -x -C XLRECALC
    uv run python -m capture.pivot_recalc_import build XLRECALC   # tests/captures/xlrecalc/
    uv run python -m capture.pivot_recalc_import grand-totals XLRECALC
    uv run python -m capture.pivot_recalc_import filter-codes XLRECALC
    uv run python -m capture.pivot_recalc_import hours XLRECALC

Nothing is driven here. xlrecalc's capture ``pivot_calc`` (``capture/pivot_calc_probe.py``)
refreshes pivot tables with calculated fields (24 cases, Excel for Windows by a job, Excel for
Mac by AppleScript): each case's workbook is one of five tables Excel built, its calculated
fields written in file form (its ``case_file``). Its capture ``pivot_discrete``
(``capture/pivot_discrete_probe.py``) groups items by hand and refreshes the groups: each case
of its ``REFRESHES`` (17) opens one of Windows' grouped copies, changed in file form with the
changed records written into ``Data`` (its ``refresh_file``), and refreshes it; four of its
cases (``GROUPED``) were refreshed from Windows' grouped copies themselves (the templates
``g_<case>``) after ``Next`` was copied over ``Data``. Its capture ``pivot_show_all``
(``capture/pivot_show_all_probe.py``, 22 cases) refreshes tables with "Show items with no data"
on and grouped fields sorted descending, and its capture ``pivot_filter``
(``capture/pivot_filter_probe.py``) tables with label, value, Top 10 and date filters. Its
capture ``pivot_whole_day`` (``capture/pivot_whole_day_probe.py``, 135 cases) refreshes tables with
date filters by whole days and by the moment, over dates with times; a case ``made:<name>`` is
the file ``made-<name>``. Its capture ``pivot_filter_axes`` (``capture/pivot_filter_axes_probe.py``,
82 cases) refreshes tables with filters on column fields and beside calculated items, its capture
``pivot_citem_dates`` (``capture/pivot_citem_dates_probe.py``, 47 cases) tables with date filters
beside calculated items, and its capture ``pivot_group_filters``
(``capture/pivot_group_filters_probe.py``, 64 cases) tables with filters on grouped fields: 52 set
by Excel for Windows itself (``PivotFilters.Add2``), whose copies are those cases' workbooks;
its captures ``pivot_number_format`` (293 cases) label filters on formatted numbers, dates and
renamed items, ``pivot_rest`` (56) grouped fields sorted, value filters by computed values and
filters on mixed kinds, ``pivot_group_breaks`` (22) groupings a refresh removes,
``pivot_group_kinds`` (46) the kinds of values a grouped column holds before and after, and
``pivot_gone`` items gone that the table points at. Each records
every cell of sheet ``Pivot`` of the refreshed copy, among other rows.

``build`` runs xlrecalc's own ``case_file`` or ``refresh_file`` for every case in xlrecalc's
own environment (``uv run --locked`` in XLRECALC, an archive of xlrecalc's main), writes each
workbook with its times fixed and without the document's names (``pivot_import``'s ``_steady``
and ``_unnamed``) into ``tests/captures/xlrecalc/files/<suite>/<case>.xlsx``, copies the four
grouped templates byte for byte into ``tests/captures/xlrecalc/files/pivot_discrete/``, the ten
tables to which xlrecalc's capture ``pivot_citem_build`` (``capture/pivot_citem_build_probe.py``, 18
cases) adds calculated items, written the same way, into ``files/pivot_citem_build/``, and both
platforms' recordings and the Windows jobs byte for byte. :func:`cells` is the record step's
reading of sheet ``Pivot``'s cells (xlrecalc's ``capture/pivot_probe.py``, ``_value``), so a
workbook xlcraft refreshes is read the way Excel's copies were.

``grand-totals`` copies byte for byte xlrecalc's capture ``pivot_grand_totals``
(``capture/pivot_grand_totals_probe.py``: the Grand Totals menu's choices and the PivotTable
Options dialog's check boxes by key presses, ``RowGrand`` and ``ColumnGrand``; Windows, and the
Mac's scripting dictionary): both recordings, the job, and the workbook every case opens
(``pivot_calc_templates/rc.xlsx``).

``filter-codes`` copies byte for byte xlrecalc's capture ``filter_codes``
(``capture/filter_codes_probe.py``: an AutoFilter by texts such as ``5 A``, some of which read as
times), both recordings and the job, for ``tests/test_autofilter.py``.

``hours`` copies byte for byte xlrecalc's captures ``german_pivot_numbers``, ``spanish_hours``,
``mexican_hours`` and ``german_kept_groups`` (``capture/pivot_numbers_probe.py``: pivot tables
grouped by dates, refreshed under a region's settings; both platforms). The workbooks have their
times fixed and the document's names removed, as ``build``'s: the table grouped by hours, and the
three tables of ``german_kept_groups``, a group hidden and one moved to the front, which
xlrecalc's own ``_kept_file`` makes. For ``tests/test_region_groups.py``.
"""

from __future__ import annotations

import argparse
import io
import os
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from capture import archives
from capture.pivot_import import _steady, _unnamed

TARGET = Path(__file__).resolve().parents[1] / "tests" / "captures" / "xlrecalc"
SUITES = (
    "pivot_calc", "pivot_discrete", "pivot_show_all", "pivot_filter", "pivot_whole_day",
    "pivot_filter_axes", "pivot_citem_dates", "pivot_group_filters",
    "pivot_number_format", "pivot_rest", "pivot_group_breaks", "pivot_group_kinds", "pivot_gone",
)  # fmt: skip
ADDED = "pivot_citem_build"  # tables as built, to which each case adds calculated items
GROUPED = ("t_mid", "n_mid", "tc_cols", "t_rename")  # xlrecalc's pivot_discrete GROUPED
_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
_BUILD = """
import sys
from pathlib import Path
from capture import pivot_calc_probe, pivot_discrete_probe, pivot_filter_probe
from capture import pivot_show_all_probe, pivot_whole_day_probe
from capture import pivot_citem_dates_probe, pivot_filter_axes_probe, pivot_group_filters_probe
from capture import pivot_group_breaks_probe, pivot_number_format_probe, pivot_rest_probe
from capture import pivot_gone_probe, pivot_group_kinds_probe
out = Path(sys.argv[1])
for suite, cases, make in (
    ("pivot_calc", pivot_calc_probe.CASES, pivot_calc_probe.case_file),
    ("pivot_discrete", pivot_discrete_probe.REFRESHES, pivot_discrete_probe.refresh_file),
    ("pivot_show_all", pivot_show_all_probe.CASES, pivot_show_all_probe.case_file),
    ("pivot_filter", pivot_filter_probe.CASES, pivot_filter_probe.case_file),
    ("pivot_whole_day", pivot_whole_day_probe.CASES, pivot_whole_day_probe.case_file),
    ("pivot_filter_axes", pivot_filter_axes_probe.CASES, pivot_filter_axes_probe.case_file),
    ("pivot_citem_dates", pivot_citem_dates_probe.CASES, pivot_citem_dates_probe.case_file),
    ("pivot_group_filters", pivot_group_filters_probe.CASES, pivot_group_filters_probe.case_file),
    ("pivot_number_format", pivot_number_format_probe.CASES, pivot_number_format_probe.case_file),
    ("pivot_rest", pivot_rest_probe.CASES, pivot_rest_probe.case_file),
    ("pivot_group_breaks", pivot_group_breaks_probe.CASES, pivot_group_breaks_probe.case_file),
    ("pivot_group_kinds", pivot_group_kinds_probe.CASES, pivot_group_kinds_probe.case_file),
    ("pivot_gone", pivot_gone_probe.CASES, pivot_gone_probe.case_file),
):
    (out / suite).mkdir(parents=True, exist_ok=True)
    for case in cases:
        make(case, out / suite / f"{case.replace(':', '-')}.xlsx")
"""


def build(xlrecalc: Path) -> list[Path]:
    """Build both suites' workbooks in xlrecalc's tree; copy the templates and recordings."""
    made = []
    with tempfile.TemporaryDirectory() as scratch:
        subprocess.run(["uv", "run", "-q", "--locked", "python", "-c", _BUILD, scratch],
                       cwd=xlrecalc, check=True)  # fmt: skip
        for suite in SUITES:
            target = TARGET / "files" / suite
            target.mkdir(parents=True, exist_ok=True)
            for built in sorted((Path(scratch) / suite).glob("*.xlsx")):
                (target / built.name).write_bytes(_unnamed(_steady(built.read_bytes())))
                made.append(target / built.name)
    captures = xlrecalc / "tests" / "captures"
    for case in GROUPED:
        name = f"g_{case}.xlsx"
        source = captures / "pivot_discrete_templates" / name
        made.append(Path(shutil.copyfile(source, TARGET / "files" / "pivot_discrete" / name)))
    tables = TARGET / "files" / ADDED
    tables.mkdir(parents=True, exist_ok=True)
    for source in sorted((captures / f"{ADDED}_templates").glob("*.xlsx")):
        (tables / source.name).write_bytes(_unnamed(_steady(source.read_bytes())))
        made.append(tables / source.name)
    (TARGET / "windows").mkdir(parents=True, exist_ok=True)
    for suite in (*SUITES, ADDED):
        for name in (f"{suite}_mac.tsv", f"windows/{suite}.tsv", f"windows/{suite}.job.json"):
            made.append(Path(shutil.copyfile(captures / name, TARGET / name)))
    return made


def grand_totals(xlrecalc: Path) -> list[Path]:
    """Copy the capture ``pivot_grand_totals`` and its workbook."""
    captures = xlrecalc / "tests" / "captures"
    target = TARGET / "files" / "pivot_grand_totals"
    target.mkdir(parents=True, exist_ok=True)
    made = [Path(shutil.copyfile(captures / "pivot_calc_templates/rc.xlsx", target / "rc.xlsx"))]
    suite = "pivot_grand_totals"
    for name in (f"{suite}_mac.tsv", f"windows/{suite}.tsv", f"windows/{suite}.job.json"):
        made.append(Path(shutil.copyfile(captures / name, TARGET / name)))
    return made


def filter_codes(xlrecalc: Path) -> list[Path]:
    """The recordings and the job of ``filter_codes``, byte for byte."""
    out = []
    for name in ("filter_codes.tsv", "windows/filter_codes.tsv", "windows/filter_codes.job.json"):
        target = TARGET / name
        target.write_bytes((xlrecalc / "tests" / "captures" / name).read_bytes())
        out.append(target)
    return out


_KEPT = """
import sys
from pathlib import Path
from capture import pivot_numbers_probe as probe
for case in probe.KEPT:
    probe._kept_file(case, Path(sys.argv[1]) / f"{case}.xlsx")
"""
HOURS = ("german_pivot_numbers", "spanish_hours", "mexican_hours", "german_kept_groups")


def hours(xlrecalc: Path) -> list[Path]:
    """The captures of groups under a region's settings, and the workbooks they refresh."""
    captures = xlrecalc / "tests" / "captures"
    target = TARGET / "files" / "pivot_hours"
    target.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as scratch:
        shutil.copyfile(captures / "pivot_number_books/by_hours.xlsx", f"{scratch}/by_hours.xlsx")
        subprocess.run([sys.executable, "-c", _KEPT, scratch], cwd=xlrecalc, check=True,
                       env={**os.environ, "PYTHONPATH": str(xlrecalc.resolve())})  # fmt: skip
        made = []
        for built in sorted(Path(scratch).glob("*.xlsx")):
            (target / built.name).write_bytes(_unnamed(_steady(built.read_bytes())))
            made.append(target / built.name)
    for suite in HOURS:
        for name in (f"{suite}_mac.tsv", f"windows/{suite}.tsv", f"windows/{suite}.job.json"):
            made.append(Path(shutil.copyfile(captures / name, TARGET / name)))
    return made


def _strings(z: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    return [
        "".join(t.text or "" for t in si.iterfind(".//m:t", _NS))
        for si in root.iterfind("m:si", _NS)
    ]


def _sheet_part(z: zipfile.ZipFile, title: str) -> str:
    book = ET.fromstring(z.read("xl/workbook.xml"))
    rel_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    rid = next(s.get(rel_ns) for s in book.iterfind(".//m:sheet", _NS) if s.get("name") == title)
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    target = next(r.get("Target") for r in rels if r.get("Id") == rid)
    return "xl/" + str(target).lstrip("/").removeprefix("xl/")


def _value(c: ET.Element, strings: list[str]) -> tuple[str, object]:
    v = c.find("m:v", _NS)
    t = c.get("t", "n")
    if t == "inlineStr":
        return "s", "".join(x.text or "" for x in c.iterfind(".//m:t", _NS))
    if v is None or v.text is None:
        return "", None
    if t == "s":
        return "s", strings[int(v.text)]
    if t in ("str", "e"):
        return t, v.text
    if t == "b":
        return "b", v.text == "1"
    return "n", float(v.text)


def cells(data: bytes) -> list[str]:
    """Sheet ``Pivot``'s cells as the record step writes them: ``cell``, the reference, the
    value's kind and its Python repr, tab-separated."""
    out = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        strings = _strings(z)
        root = ET.fromstring(z.read(_sheet_part(z, "Pivot")))
        for c in root.iterfind(".//m:sheetData/m:row/m:c", _NS):
            kind, value = _value(c, strings)
            if kind:
                out.append(f"cell\t{c.get('r')}\t{kind}\t{value!r}")
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["build", "grand-totals", "filter-codes", "hours"])
    parser.add_argument("xlrecalc", help="an archive of xlrecalc's main")
    args = parser.parse_args()
    run = {"build": build, "grand-totals": grand_totals, "filter-codes": filter_codes,
           "hours": hours}[args.action]  # fmt: skip
    for path in archives.settled(run(Path(args.xlrecalc))):
        print(path)


if __name__ == "__main__":
    main()
