"""What Excel makes showing the records behind a pivot table's value: ``pivot_drill``.

    uv run python -m capture.pivot_drill job OUT_DIR           # the Windows job's folder
    uv run python -m capture.pivot_drill record RESULTS        # windows/pivot_drill.tsv
    uv run python -m capture.pivot_drill mac                   # Excel for Mac: drives it
    uv run python -m capture.pivot_drill mac-record BUILD      # pivot_drill_mac.tsv

Excel is driven only by the job and the ``mac`` action. Show Details (a double click on a value
or total cell; the object model's ``Range.ShowDetail``) makes a new sheet of the records behind
the cell. Each case's workbook is a pivot table Excel built, or one changed in file form or
through xlcraft (:data:`CASES`, :func:`base`), sheet ``Pivot`` made the active one:

- ``basic``: xlio's ``pivot_refresh`` ``basic`` (``Data!A1:D9``: Region, Product, Amount, Units;
  ``PT`` at ``Pivot!A3:E8``, rows Region, columns Product, the sum of Amount): a value with one
  record (``B5``), a row's and a column's total (``E5``, ``C8``), the grand total (``E8``), an
  empty value cell (``B6``), two drills in turn (``B5``, then ``E8``);
- the same table with its source's Amount as ``$#,##0.00`` and Units as ``0.0`` (``formats``),
  with a source value changed and the table not refreshed (``stale``), with drilling turned off
  (``enableDrill="0"``, ``disabled``), with the workbook's default table style
  ``TableStyleLight9`` (``table_style``), with sheets ``Sheet1`` and ``Sheet3`` already there
  (``named``);
- xlio's ``pivot_group`` ``dates_ymq`` (dates grouped by years, quarters and months): a month
  (``B9``) and a quarter (``B8``);
- xlio's ``pivot_pages`` ``page`` (a report filter, every item shown): a region (``B4``);
- xlrecalc's ``pivot_calc`` ``w_r`` (calculated fields), refreshed first: a calculated field's
  value (``C4``);
- ``basic`` with Region and Product sorted descending, refreshed first (``order``): the grand
  total (``E8``), whose records' order tells the row items' order (West, North, East), the
  items of every axis field sorted, and the cache's order apart;
- ``basic`` whose cache gives Amount the format ``#,##0.00`` and Units ``0.00`` (``numFmtId`` 4
  and 2, the source's cells so formatted: ``cache_formats``): the grand total;
- for the columns' widths, the source changed and the table refreshed first (:data:`EDITS`):
  ``dates``' first quarter of 2024 with dates of eight characters (``d_short``), with one date
  of nine (``d_one_long``), with eight-character dates and long numbers (``d_num_long``), and
  ``basic`` with a long region (``b_long``) or long amounts (``b_num_long``); ``d_one_long`` with
  the Num column's header short (``o_num_short``) or long (``o_num_long``), or a long Num value
  (``o_num_values``), and ``d_short`` with a long Num header (``c_num_long``); ``b_long``'s long
  region drilled where the refresh puts it, after the others (``b_long_row``), and ``basic`` with
  a long Units header (``h_units_long``);
- tables whose items are filtered, hidden or calculated, refreshed first (:data:`TABLES`, each
  the base of a refresh capture): under label, value, Top 10 and date filters (``f_*``: xlrecalc's
  ``pivot_filter``, ``f_times`` with other names and dates; ``f_periods``: ``dates`` with a date
  filter written into it; ``f_week``'s counts from the day of the run, which the recording's header
  names), with items hidden on the rows, the columns and a report filter (``h_*``: xlio's
  ``pivot_filters``), filtered by a slicer or a timeline (``s_*``, ``t_*``: xlio's
  ``pivot_slicers``), and with calculated items (``c_*``: xlio's ``pivot_calc_items``; a cell of
  one in a workbook of its own, since Excel may refuse it).

Windows: the job format's ``drill_down`` (``Range.ShowDetail = True``; runner 0.1.99), then an
``.xlsx`` copy saved. Mac: AppleScript's ``show detail`` of the range set true, then the copy
saved. Recorded per case: each step's status; the copy's sheets in order and the active one; for
each sheet the case's workbook lacked, its cells (value, type and number format), columns, sheet
view and the table parts it relates, whole, with the format each table column names; the
workbook's defined names.
"""

from __future__ import annotations

import argparse
import datetime as dt
import io
import json
import re
import shutil
import zipfile
from pathlib import Path
from typing import Any

from capture import archives

ROOT = Path(__file__).resolve().parents[1]
FILES = {
    "basic": ROOT / "tests/captures/xlio/files/pivot_refresh/basic.before.xlsx",
    "dates": ROOT / "tests/captures/xlio/files/pivot_group/dates_ymq.grouped.xlsx",
    "page": ROOT / "tests/captures/xlio/files/pivot_pages/page.before.xlsx",
    "calc": ROOT / "tests/captures/xlrecalc/files/pivot_calc/w_r.xlsx",
}
# the tables with filtered, hidden or calculated items: case -> (its capture's workbook, the cells)
_FILTER, _HIDDEN = "xlrecalc/files/pivot_filter", "xlio/files/pivot_filters"
_SLICER, _CALCULATED = "xlio/files/pivot_slicers", "xlio/files/pivot_calc_items"
TABLES: dict[str, tuple[str, tuple[str, ...]]] = {
    # a label filter: an item's value, the grand total
    "f_label": (f"{_FILTER}/l_begins", ("B7", "B9")),
    # the top 1 Name of each Cat: a Cat's total, its Name, the grand total
    "f_inner_top": (f"{_FILTER}/n_inner_top1", ("B4", "B5", "B8")),
    # a value filter beside a column field: a value, an empty one, a row's, a column's, the grand
    "f_value": (f"{_FILTER}/c_gt", ("B5", "C6", "D6", "B9", "D9")),
    "f_date": (f"{_FILTER}/d_eq", ("B5", "B7")),
    # dates grouped by months, filtered by the day
    "f_months": (f"{_FILTER}/g_between", ("B4", "B5")),
    "f_two_fields": (f"{_FILTER}/h_two_fields", ("B4", "B7")),
    "f_label_top": (f"{_FILTER}/h_m_label_top", ("B6",)),
    # a filter on a field on no axis, which a refresh does not apply
    "f_off_axis": (f"{_FILTER}/n_date_between", ("B9", "B20")),
    # a label filter beside items hidden by hand
    "f_hidden": (f"{_FILTER}/r_hidden_new", ("B8",)),
    "f_week": (f"{_FILTER}/d_thisweek", ("B4", "B11")),
    "h_rows": (f"{_HIDDEN}/row_hidden", ("B7", "E7")),
    "h_columns": (f"{_HIDDEN}/column_hidden", ("D5", "D8")),
    "h_inner": (f"{_HIDDEN}/inner_hidden", ("B6", "B10")),
    "h_page": (f"{_HIDDEN}/page_item", ("B4", "B7")),
    "s_off_axis": (f"{_SLICER}/off_axis", ("B4", "B7")),
    "s_columns": (f"{_SLICER}/columns", ("D5", "D9")),
    "s_page": (f"{_SLICER}/page_chosen", ("B7",)),
    "t_off_axis": (f"{_SLICER}/timeline", ("B5", "B7")),
    "t_rows": (f"{_SLICER}/timeline_rows", ("B4", "B8")),
    # Region's EW (East and West added) over Item: beside it, its item, its total, the grand total
    "c_beside": (f"{_CALCULATED}/c_outer", ("B4", "B6", "B8")),
    "c_item": (f"{_CALCULATED}/c_outer", ("B12",)),
    "c_item_total": (f"{_CALCULATED}/c_outer", ("B11",)),
    "c_grand": (f"{_CALCULATED}/c_outer", ("B14",)),
    # Region's EW and Product's AB: a value, an empty one, each one's cells and totals
    "c_both_beside": (f"{_CALCULATED}/both_fields", ("B5", "B6")),
    "c_both_row": (f"{_CALCULATED}/both_fields", ("B8",)),
    "c_both_column": (f"{_CALCULATED}/both_fields", ("E5",)),
    "c_both_cross": (f"{_CALCULATED}/both_fields", ("E8",)),
    "c_both_row_total": (f"{_CALCULATED}/both_fields", ("F5",)),
    "c_both_column_total": (f"{_CALCULATED}/both_fields", ("B9",)),
    "c_both_grand": (f"{_CALCULATED}/both_fields", ("F9",)),
    # East hidden, which EW adds
    "c_hidden": (f"{_CALCULATED}/a_hide", ("B5",)),
    "c_hidden_item": (f"{_CALCULATED}/a_hide", ("B6",)),
    "c_hidden_grand": (f"{_CALCULATED}/a_hide", ("B7",)),
}
# dates by years, quarters and months under a filter of some of their days: a year, a quarter, two
# months, the grand total
TABLES["f_periods"] = ("xlio/files/pivot_group/dates_ymq.grouped", ("B4", "B5", "B6", "B9", "B11"))
# the same, the filter from February 15 and a record of February 2: a month kept in part
TABLES["f_periods_cut"] = (
    "xlio/files/pivot_group/dates_ymq.grouped", ("B4", "B5", "B6", "B7", "B11"))  # fmt: skip
# months alone, whose date filters leave part of December out beside whole months, or cut it short
TABLES["f_months_not"] = ("xlrecalc/files/pivot_whole_day/g_ne_off", ("B4", "B12", "B13"))
TABLES["f_months_before"] = ("xlrecalc/files/pivot_whole_day/g_before_off", ("B4", "B11", "B12"))
# names whose dates are with and without a time of day, scattered over the records: 1 of 5 without
# one, 2 of 4, 2 of 5, 1 of 3 and none of 3; then every record
TABLES["f_times"] = (f"{_FILTER}/n_date_between", ("B4", "B5", "B6", "B7", "B8", "B9"))
FILES |= {name: ROOT / f"tests/captures/{name}.xlsx" for name, _ in TABLES.values()}
FILES = {name: archives.workbook(path) for name, path in FILES.items()}
# case -> (base, the change made to it, the cells drilled in turn, refreshed first)
CASES: dict[str, tuple[str, str | None, tuple[str, ...], bool]] = {
    "value": ("basic", None, ("B5",), False),
    "row_total": ("basic", None, ("E5",), False),
    "column_total": ("basic", None, ("C8",), False),
    "grand_total": ("basic", None, ("E8",), False),
    "empty": ("basic", None, ("B6",), False),
    "twice": ("basic", None, ("B5", "E8"), False),
    "formats": ("basic", "formats", ("E8",), False),
    "stale": ("basic", "stale", ("B5",), False),
    "disabled": ("basic", "disabled", ("B5",), False),
    "table_style": ("basic", "table_style", ("B5",), False),
    "named": ("basic", "named", ("B5",), False),
    "month": ("dates", None, ("B9",), False),
    "quarter": ("dates", None, ("B8",), False),
    "page": ("page", None, ("B4",), False),
    "calculated": ("calc", None, ("C4",), True),
    "order": ("basic", "descending", ("E8",), True),
    "cache_formats": ("basic", "cache_formats", ("E8",), False),
    "d_short": ("dates", "d_short", ("B8",), True),
    "d_one_long": ("dates", "d_one_long", ("B8",), True),
    "d_num_long": ("dates", "d_num_long", ("B8",), True),
    "b_long": ("basic", "b_long", ("E5",), True),
    "b_num_long": ("basic", "b_num_long", ("E5",), True),
    "o_num_short": ("dates", "o_num_short", ("B8",), True),
    "o_num_long": ("dates", "o_num_long", ("B8",), True),
    "o_num_values": ("dates", "o_num_values", ("B8",), True),
    "c_num_long": ("dates", "c_num_long", ("B8",), True),
    "b_long_row": ("basic", "b_long", ("E7",), True),
    "h_units_long": ("basic", "h_units_long", ("E5",), True),
    **{
        case: (
            name,
            case if case in ("f_periods", "f_periods_cut", "f_times") else None,
            cells,
            True,
        )
        for case, (name, cells) in TABLES.items()
    },
}
_D = dt.datetime
# the source's cells each width case sets before its refresh
EDITS: dict[str, dict[str, Any]] = {
    "d_short": {"A4": _D(2024, 2, 9), "A7": _D(2024, 3, 9)},
    "d_one_long": {"A3": _D(2024, 4, 6), "A7": _D(2024, 4, 9)},
    "d_num_long": {"A4": _D(2024, 2, 9), "A7": _D(2024, 3, 9), "B3": 123456.789,
                   "B4": 234567.891, "B7": 345678.912},
    "b_long": {"A2": "Eastern seaboard region", "A3": "Eastern seaboard region",
               "A8": "Eastern seaboard region"},
    "b_num_long": {"C2": 1234567.891, "C3": 2345678.912, "C8": 3456789.123},
}  # fmt: skip
_ONE_LONG = EDITS["d_one_long"]
EDITS |= {
    "o_num_short": {**_ONE_LONG, "B1": "N"},
    "o_num_long": {**_ONE_LONG, "B1": "Number of units sold"},
    "o_num_values": {**_ONE_LONG, "B4": 123456.789},
    "c_num_long": {**EDITS["d_short"], "B1": "Number of units sold"},
    "h_units_long": {"D1": "Units in stock each"},
}


_NAMES = "PQRPSTRQPRSTQRPSTQRP"  # f_times: each record's name, and whether its date has a time
_TIMES = "..|||||||..||.|||.||"
EDITS["f_times"] = {
    **{f"B{k}": f"name {n}" for k, n in enumerate(_NAMES, start=2)},
    **{f"D{k}": _D(2026, 3, k, 9 if t == "|" else 0, 0) for k, t in enumerate(_TIMES, start=2)},
}
EDITS["f_periods_cut"] = {"A3": _D(2024, 2, 2)}
# February to June 2024, of whole days, as Excel writes it
_PERIODS = (
    b'<filters count="1"><filter fld="0" type="dateBetween" evalOrder="-1" id="1">'
    b'<autoFilter ref="A1"><filterColumn colId="0"><customFilters and="1">'
    b'<customFilter operator="greaterThanOrEqual" val="45323"/>'
    b'<customFilter operator="lessThanOrEqual" val="45473"/></customFilters></filterColumn>'
    b'</autoFilter><extLst><ext uri="{0605FD5F-26C8-4aeb-8148-2DB25E43C511}" '
    b'xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">'
    b'<x15:pivotFilter useWholeDay="1"/></ext></extLst></filter></filters>'
)


def _parts(data: bytes, change: Any) -> bytes:
    """``data``, a package, each part ``change(name, body)`` gives anew."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = change(info.filename, src.read(info))
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def _pivot_active(data: bytes) -> bytes:
    """``data`` with sheet ``Pivot`` the active and only selected sheet, as a person drilling
    leaves it."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheets = _sheets(z)
    index = [n for n, _ in sheets].index("Pivot")
    parts = {part: name for name, part in sheets}

    def change(part: str, body: bytes) -> bytes:
        if part == "xl/workbook.xml":
            body = re.sub(rb'\sactiveTab="\d+"', b"", body)
            body, n = re.subn(rb"<workbookView\b", rb'\g<0> activeTab="%d"' % index, body)
            assert n == 1
        elif part in parts:
            body = re.sub(rb'\stabSelected="[^"]*"', b"", body)
            if parts[part] == "Pivot":
                body, n = re.subn(rb"<sheetView\b", rb'\g<0> tabSelected="1"', body, count=1)
                assert n == 1
        return body

    return _parts(data, change)


def base(path: Path, case: str) -> None:
    """Write ``case``'s workbook at ``path``."""
    name, change, _, _ = CASES[case]
    data = FILES[name].read_bytes()
    if change == "disabled":

        def off(part: str, body: bytes) -> bytes:
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", part):
                body, n = re.subn(rb"<pivotTableDefinition\b", b'\\g<0> enableDrill="0"', body)
                assert n == 1
            return body

        data = _parts(data, off)
    elif change == "descending":

        def down(part: str, body: bytes) -> bytes:
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", part):
                body, n = re.subn(rb'<pivotField axis="axis(Row|Col)"',
                                  rb'\g<0> sortType="descending"', body)  # fmt: skip
                assert n == 2
            return body

        data = _parts(data, down)
    elif change in ("f_periods", "f_periods_cut"):
        dates = _PERIODS
        if change == "f_periods_cut":
            dates = dates.replace(b"45323", b"45337")

        def filtered(part: str, body: bytes) -> bytes:
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", part):
                body, n = re.subn(rb"<pivotTableStyleInfo\b[^>]*/>",
                                  lambda m: m[0] + dates, body)  # fmt: skip
                assert n == 1
            return body

        data = _parts(data, filtered)
    elif change == "cache_formats":

        def formatted(part: str, body: bytes) -> bytes:
            if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", part):
                for name, fmt in ((b"Amount", b"4"), (b"Units", b"2")):
                    body, n = re.subn(rb'(<cacheField name="' + name + rb'" numFmtId=")0"',
                                      rb'\g<1>' + fmt + b'"', body)  # fmt: skip
                    assert n == 1
            return body

        data = _parts(data, formatted)
    elif change == "table_style":

        def style(part: str, body: bytes) -> bytes:
            if part == "xl/styles.xml":
                body, n = re.subn(rb'defaultTableStyle="[^"]*"',
                                  b'defaultTableStyle="TableStyleLight9"', body)  # fmt: skip
                assert n == 1
            return body

        data = _parts(data, style)
    path.write_bytes(data)
    if change in ("formats", "stale", "named", "cache_formats", *EDITS):
        import xlcraft

        with xlcraft.open(path) as book:
            if change in EDITS:
                for ref, value in EDITS[change].items():
                    book["Data"].set(ref, value)
            elif change == "cache_formats":  # the source's cells as the cache's formats say
                for row in range(2, 10):
                    for column, code in (("C", "#,##0.00"), ("D", "0.00")):
                        ref = f"{column}{row}"
                        value = book["Data"].values(ref)[0][0]
                        book["Data"].set(ref, value, number_format=code)
            elif change == "formats":
                for row in range(2, 10):
                    for column, code in (("C", "$#,##0.00"), ("D", "0.0")):
                        ref = f"{column}{row}"
                        value = book["Data"].values(ref)[0][0]
                        book["Data"].set(ref, value, number_format=code)
            elif change == "stale":
                book["Data"].set("C2", 999)
            else:
                book.create_sheet("Sheet1", activate=False)
                book.create_sheet("Sheet3", activate=False)
            book.save(path, recalculate="off")
    path.write_bytes(_pivot_active(path.read_bytes()))


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-drill"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for case, (_, _, cells, refresh) in CASES.items():
        base(out / "files" / f"{case}.xlsx", case)
        steps: list[dict[str, Any]] = [{"op": "open"}]
        if refresh:
            steps.append({"op": "refresh_pivot", "pivot": "PT"})
        steps += [
            {"op": "drill_down", "id": f"{case}__{k + 1}", "range": f"Pivot!{cell}"}
            for k, cell in enumerate(cells)
        ]
        steps += [
            {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": f"{case}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: Show Details, the sheet of records behind a value",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def _one_line(text: str) -> str:
    return text.replace("\r", "\\r").replace("\n", "\\n").replace("\t", "\\t")


def _sheets(z: zipfile.ZipFile) -> list[tuple[str, str]]:
    """Each sheet's name and part, in the workbook's order."""
    book = z.read("xl/workbook.xml").decode()
    rels = z.read("xl/_rels/workbook.xml.rels").decode()
    out = []
    for m in re.finditer(r"<sheet\b[^>]*>", book):
        name = re.search(r'\sname="([^"]*)"', m[0])
        rid = re.search(r'\sr:id="([^"]*)"', m[0])
        assert name is not None
        assert rid is not None
        rel = next(r for r in re.findall(r"<Relationship\b[^>]*>", rels) if f'Id="{rid[1]}"' in r)
        target = re.search(r'Target="([^"]*)"', rel)
        assert target is not None
        out.append((name[1], "xl/" + target[1].lstrip("/").removeprefix("xl/")))
    return out


def records(data: bytes, before: list[str]) -> list[str]:
    """The copy's sheets and the active one; each sheet ``before`` lacks, whole; the names."""
    import xlio

    out = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheets = _sheets(z)
        book = z.read("xl/workbook.xml").decode()
        active = re.search(r'<workbookView\b[^>]*\sactiveTab="(\d+)"', book)
        out.append("sheets\t" + "\t".join(n for n, _ in sheets))
        out.append(f"active\t{sheets[int(active[1]) if active else 0][0]}")
        names = re.search(r"<definedNames>.*?</definedNames>", book, re.S)
        out.append(f"names\t{_one_line(names[0]) if names else ''}")
        dxfs = re.findall(r"<dxf>.*?</dxf>", z.read("xl/styles.xml").decode(), re.S)
        for name, part in sheets:
            if name in before:
                continue
            xml = z.read(part).decode()
            for tag in ("dimension", "sheetView", "sheetFormatPr"):
                m = re.search(rf"<{tag}\b[^>]*>", xml)
                out.append(f"sheet\t{name}\t{tag}\t{m[0] if m else ''}")
            out += [f"sheet\t{name}\tcol\t{m}" for m in re.findall(r"<col\b[^>]*/>", xml)]
            rels_name = part.replace("worksheets/", "worksheets/_rels/") + ".rels"
            rels = z.read(rels_name).decode() if rels_name in z.namelist() else ""
            for target in re.findall(r'Target="([^"]*tables/table\d+\.xml)"', rels):
                table = "xl/" + re.sub(r"^(\.\./|/xl/)", "", target)
                body = z.read(table).decode()
                out.append(f"sheet\t{name}\ttable\t{_one_line(body)}")
                for column in re.findall(r"<tableColumn\b[^>]*>", body):
                    of = re.search(r'\sname="([^"]*)"', column)
                    dxf = re.search(r'\sdataDxfId="(\d+)"', column)
                    if of is not None and dxf is not None:
                        out.append(f"sheet\t{name}\tdxf\t{of[1]}\t{dxfs[int(dxf[1])]}")
    with xlio.open(io.BytesIO(data)) as read:
        styles = read.styles
        for name in [n for n, _ in sheets if n not in before]:
            for c in read.sheet(name).cells():
                xf = styles.cell_formats[c.style] if c.style < len(styles.cell_formats) else None
                form = "" if xf is None else f"{xf.number_format_id}:{xf.number_format or ''}"
                out.append(f"cell\t{name}\t{c.column},{c.row}\t{c.value!r}\t{c.type}\t{form}")
    return out


def _before(case: str) -> list[str]:
    import xlio

    path = ROOT / "capture" / "build" / f"pivot_drill_{case}.base.xlsx"
    path.parent.mkdir(parents=True, exist_ok=True)
    base(path, case)
    with xlio.open(path) as book:
        return [s.name for s in book]


def _week_day(saved: Path) -> str:
    """The day Excel refreshed ``f_week``'s table, from which its filter counts."""
    with zipfile.ZipFile(saved) as z:
        cache = next(n for n in z.namelist() if re.search(r"pivotCacheDefinition\d+\.xml$", n))
        found = re.search(rb'\srefreshedDate="([^"]*)"', z.read(cache))
    assert found is not None
    return str(dt.date(1899, 12, 30) + dt.timedelta(days=int(float(found[1]))))


def record(results: Path) -> Path:
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/pivot_drill.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}; f_week's filter counts from "
        f"{_week_day(results / 'artifacts' / 'f_week.win.xlsx')}"
    ]
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for case, (_, _, cells, _) in CASES.items():
        for k in range(len(cells)):
            step = steps.get(f"{case}__{k + 1}", {})
            error = step.get("error") or {}
            why = str(error.get("description") or error.get("message") or "")[:160]
            got = json.dumps(step.get("result"), sort_keys=True)
            lines.append(f"{case}\tstep\t{k + 1}\t{step.get('status', 'absent')}\t{why}\t{got}")
        saved = results / "artifacts" / f"{case}.win.xlsx"
        found = records(saved.read_bytes(), _before(case)) if saved.exists() else ["absent"]
        lines += [f"{case}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / "pivot_drill.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Each case by AppleScript's ``show detail``; the copies and the log into ``capture/build``."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def tell(*lines: str) -> str:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        return "ok" if r.returncode == 0 else f"error {' '.join(r.stderr.split())[:160]}"

    tell("activate", "set display alerts to false")
    for case, (_, _, cells, refresh) in CASES.items():
        src = CONTAINER / f"drill_{case}.xlsx"
        saved = CONTAINER / f"drill_{case}.mac.xlsx"
        for p in (src, saved):
            p.unlink(missing_ok=True)
        base(src, case)
        steps = log["steps"][case] = {}
        steps["open"] = tell(
            f'open workbook workbook file name "{src}" update links do not update links'
        )
        ws = f'worksheet "Pivot" of workbook "{src.name}"'
        if refresh:
            steps["refresh"] = tell(f'refresh table (pivot table "PT" of {ws})')
        for k, cell in enumerate(cells):
            steps[str(k + 1)] = tell(f'set show detail of range "{cell}" of {ws} to true')
        steps["save"] = tell(
            f'save workbook as workbook "{src.name}" filename "{saved}" '
            "file format workbook normal file format"
        )
        steps["close"] = tell(f'close workbook "{saved.name}" saving no')
        if saved.exists():
            shutil.copyfile(saved, BUILD / f"pivot_drill_{case}.mac.xlsx")
    tell("set display alerts to true")
    (BUILD / "pivot_drill_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_record(build: Path) -> Path:
    log = json.loads((build / "pivot_drill_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/pivot_drill.py mac; Excel for Mac {log['excel']}, AppleScript's show detail "
        "of a range set true, then save workbook as; f_week's filter counts from "
        f"{_week_day(build / 'pivot_drill_f_week.mac.xlsx')}"
    ]
    for case, (_, _, cells, _) in CASES.items():
        steps = log["steps"].get(case, {})
        for k in range(len(cells)):
            lines.append(f"{case}\tstep\t{k + 1}\t{steps.get(str(k + 1), 'absent')}")
        saved = build / f"pivot_drill_{case}.mac.xlsx"
        found = records(saved.read_bytes(), _before(case)) if saved.exists() else ["absent"]
        lines += [f"{case}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "pivot_drill_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record", "mac", "mac-record"])
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "job":
        print(job(Path(args.path), dt.datetime.now().strftime("%Y%m%d-%H%M%S")))
    elif args.action == "record":
        print(record(Path(args.path)))
    elif args.action == "mac":
        mac()
    else:
        print(mac_record(Path(args.path)))


if __name__ == "__main__":
    main()
