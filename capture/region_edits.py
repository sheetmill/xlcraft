"""What Excel makes of edits under Germany's regional settings: ``region_edits``.

    uv run python -m capture.region_edits base               # files/region_edits_base.xlsx
    uv run python -m capture.region_edits job OUT_DIR        # the Windows job's folder
    uv run python -m capture.region_edits record RESULTS     # windows/region_edits.tsv
    uv run python -m capture.region_edits mac                # Excel for Mac: drives it
    uv run python -m capture.region_edits mac-record BUILD   # region_edits_mac.tsv

Excel is driven only by the job and the ``mac`` action. The job names the region (``de-DE``) in its
manifest; on the Mac, whoever runs this script starts Excel under it and gives the settings in
``CAPTURE_LOCALE``. The language of Excel stays English. The base is made under en-US: openpyxl's
sheets and charts (the codes beside the currency formats' ids added), and xlcraft's two pivot tables
of ``Data``, one of its dates and one of their months, May hidden.

Each case (:data:`CASES`) edits a copy of the base as a person does, or by the object model where
its texts are read alike: texts typed into cells that have a format already and into checked cells,
dates and amounts typed into narrow columns, columns fitted, filters given by the Custom AutoFilter
box (Windows) and by the object model, filters a file holds reapplied, a list sorted, Replace All,
a cell a chart reads changed, a pivot table grouped by dates, refreshed and its details shown. A
Windows copy is saved by Ctrl+S, since a job's own save writes the currency formats in en-US's
layout. Recorded, as saved: the cells the case names, columns' widths, each filter with the rows it
hides, the charts' caches and the pivot tables' parts; and the boxes Excel showed.
"""

from __future__ import annotations

import argparse
import datetime as dt
import io
import json
import re
import shutil
import subprocess
import zipfile
from pathlib import Path
from typing import Any

from capture.excel import BUILD, CONTAINER, ROOT, headed, mac_head, note_run

SUITE = "region_edits"
BASE = ROOT / "tests" / "captures" / "files" / f"{SUITE}_base.xlsx"
DOLLAR6 = '"$"#,##0_);[Red]\\("$"#,##0\\)'
DOLLAR44 = '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)'
# a column of sheet Typed each: the format its cells have, each holding 7
TARGETS = {
    "A": "General", "B": DOLLAR6, "C": DOLLAR44, "D": "[$$-409]#,##0.00", "E": '#,##0.00\\ "€"',
    "F": "mm-dd-yy", "G": "yyyy\\-mm\\-dd", "H": "#,##0.00", "I": "0%",
}  # fmt: skip
TEXTS = ("5 €", "1,50 €", "$5", "1,5", "1.5", "1.2.2026", "1.234", "13:45")
WIDE = ("31.12.2026 13:45", "1234567,89 €", "31. Dezember 2026", "12345678901,5", "31.12.2026")
FITTED = [  # a column of sheet Fit each, from G: its values and format
    ([46387], "mm-dd-yy"), ([46387.5729166667], "m/d/yy h:mm"), ([46387], "dddd, d. mmmm yyyy"),
    ([1234.5], "General"), ([1234567.891], "#,##0.00"), ([-1234.5], DOLLAR6),
    (["Müller-Österreich"], "General"), ([46387], "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy"),
]  # fmt: skip
LIST = [  # name, date, amount, amount under #,##0.00, text
    ("Zöller", dt.date(2026, 2, 1), 1.5, 1234.5, "1,5"),
    ("Ärger", dt.date(2026, 1, 2), 2.5, 1.5, "1.5"),
    ("Müller", dt.date(2026, 5, 13), 1234.5, 2.25, "Mai"),
    ("Adam", dt.date(2026, 3, 4), 46143, 1000, "März"),
    ("Zebra", dt.date(2025, 12, 31), 3, 99, "1.2.2026"),
    ("Österreich", dt.date(2026, 5, 1), 15, 15, "3"),
]
# the columns of Data a chart takes its labels from
HEAD_OF = {1: "Date", 2: "Month", 3: "Amount", 4: "Euro", 5: "Time", 6: "Own"}
HEAD = ("Name", "Date", "Amount", "Shown", "Text")
# case -> the column filtered and the record of the file's filter
HELD: dict[str, tuple[int, dict[str, Any]]] = {
    "gt_point": (3, {"custom": [("greaterThan", "2.5")]}),
    "gt_comma": (3, {"custom": [("greaterThan", "2,5")]}),
    "eq_point": (3, {"custom": [("equal", "1.5")]}),
    "eq_comma": (3, {"custom": [("equal", "1,5")]}),
    "ne_point": (3, {"custom": [("notEqual", "1.5")]}),
    "ne_comma": (3, {"custom": [("notEqual", "1,5")]}),
    "list_point": (3, {"values": ["1.5"]}),
    "list_comma": (3, {"values": ["1,5"]}),
    "list_shown": (4, {"values": ["1.234,50"]}),
    "list_shown_us": (4, {"values": ["1,234.50"]}),
    "list_date": (2, {"values": ["01.02.2026", "01.02.26"]}),
    "list_date_us": (2, {"values": ["2/1/2026", "2/1/26"]}),
    "gt_date": (2, {"custom": [("greaterThan", "46054")]}),
    "gt_date_text": (2, {"custom": [("greaterThan", "1.2.2026")]}),
}
Act = tuple[Any, ...]


def _filter(field: int, *keys: Any) -> Act:
    return ("filter_box", field, list(keys))


CASES: dict[str, list[Act]] = {
    "typed": [("type", f"Typed!{c}{r}", text) for c in TARGETS
              for r, text in enumerate(TEXTS, 2)],
    "checked": [("type", f"Checked!A{r}", text) for r, text in enumerate(
        ("1,5", "1.5", "2,5", "2.5", "Ja"), 1)]
    + [("type", f"Checked!B{r}", text) for r, text in enumerate(("1,5", "0,5", "1.5"), 1)],
    "fit": [("type", f"Fit!{c}2", text) for c, text in zip("ABCDE", WIDE, strict=True)]
    + [("autofit", "Fit", "G:N")],
    "box_gt": [_filter(3, "G", "2,5")],
    "box_gt_point": [_filter(3, "G", "2.5")],
    "box_eq": [_filter(3, "E", "1,5")],
    "box_eq_shown": [_filter(4, "E", "1.234,50")],
    "box_eq_plain": [_filter(4, "E", "1234,5")],
    "box_date_after": [_filter(2, "A", "1.2.2026")],
    "box_date_eq": [_filter(2, "E", "1.2.2026")],
    "box_text": [_filter(1, "I", "Ä")],
    "om_gt": [("filter", 3, ">2.5", None)],
    "om_eq": [("filter", 3, "=1.5", None)],
    "om_eq_comma": [("filter", 3, "=1,5", None)],
    "om_date": [("filter", 2, ">2/1/2026", None)],
    "om_values": [("filter", 3, None, ["1,5", "3"])],
    "om_values_shown": [("filter", 4, None, ["1.234,50"])],
    "held": [("reapply", name) for name in HELD],
    "sort_name": [("sort", "A")],
    "sort_date": [("sort", "B")],
    "sort_text": [("sort", "E")],
    "replace_comma": [("replace", "Bar!A1:A6", ",", ".")],
    "replace_date": [("replace", "Bar!A1:A6", "1.2.", "3.4.")],
    "replace_zero": [("replace", "Bar!A1:A6", "2026", "2025")],
    "replace_point": [("replace", "Bar!A1:A6", "1.5", "2.5")],
    "replace_in_formula": [("replace", "Bar!A1:A6", "1,5", "2,5")],
    "replace_list": [("replace", "Bar!A1:A6", ";", "+")],
    "chart": [("write", "Data!C3", 7.5)],
    "group_months": [("group", "Pivot!A4", [{"key": "enter"}], (4,)), ("drill", "Pivot!B4")],
    "group_years": [("group", "Pivot!A4", [{"chord": ["alt", "b"]}, {"key": "down"},
                                           {"key": "down"}, {"key": "space"}, {"key": "enter"}],
                     (4, 6)), ("refresh", "Pivot", "PT")],
    "group_days": [("group", "Pivot!A4", [{"chord": ["alt", "b"]}, {"key": "space"}, {"key": "up"},
                                          {"key": "space"}, {"key": "tab"}, "7", {"key": "enter"}],
                    (3,))],
    "refresh": [("refresh", "Pivot", "PT")],
    "refresh_months": [("refresh", "Months", "Old")],
    "drill_months": [("drill", "Months!B5")],
}  # fmt: skip
WINDOWS_ONLY = ("filter_box",)


def _list(ws: Any) -> None:
    for c, head in enumerate(HEAD, 1):
        ws.cell(1, c, head)
    for r, row in enumerate(LIST, 2):
        for c, value in enumerate(row, 1):
            cell = ws.cell(r, c, value)
            if c == 2:
                cell.number_format = "mm-dd-yy"
            if c == 4:
                cell.number_format = "#,##0.00"


def base(path: Path) -> None:
    """The workbook of every case."""
    from openpyxl import Workbook
    from openpyxl.chart import LineChart, Reference
    from openpyxl.worksheet.datavalidation import DataValidation

    import xlcraft
    from capture.autofilter_match import filter_column

    wb = Workbook()
    wb.properties.creator = None
    wb.properties.created = dt.datetime(2026, 12, 25, 9)
    ws = wb.active
    ws.title = "Typed"
    for column, code in TARGETS.items():
        ws[f"{column}1"] = "x"
        ws.column_dimensions[column].width = 24
        for r in range(2, 2 + len(TEXTS)):
            ws[f"{column}{r}"].number_format = code
            ws[f"{column}{r}"] = 7
    ws = wb.create_sheet("Checked")
    ws.column_dimensions["A"].width = ws.column_dimensions["B"].width = 24
    inline = DataValidation(type="list", formula1='"1.5,2.5,Ja"', showErrorMessage=True)
    above = DataValidation(type="decimal", operator="greaterThan", formula1="1", allow_blank=True,
                           showErrorMessage=True)  # fmt: skip
    inline.add("A1:A9")
    above.add("B1:B9")
    ws.add_data_validation(inline)
    ws.add_data_validation(above)
    ws = wb.create_sheet("Fit")
    ws["A1"] = "typed"
    for k, (values, code) in enumerate(FITTED):
        for r, value in enumerate(values, 2):
            cell = ws.cell(r, 7 + k, value)
            cell.number_format = code
    _list(wb.create_sheet("List"))
    for name, (field, record) in HELD.items():
        ws = wb.create_sheet(name)
        _list(ws)
        ws.auto_filter.ref = f"A1:E{len(LIST) + 1}"
        ws.auto_filter.filterColumn.append(filter_column(field - 1, record, wb))
    ws = wb.create_sheet("Bar")
    bar = [(1.5, "General"), (1234.5, "#,##0.00"), (46054, "mm-dd-yy"), ("=A1*1.5+SUM(A1,A2)",
           "General"), ("a,b;c", "General"), (46054.5, "m/d/yy h:mm")]  # fmt: skip
    for r, (value, code) in enumerate(bar, 1):
        ws.cell(r, 1, value).number_format = code
    ws.column_dimensions["A"].width = 24
    ws = wb.create_sheet("Data")
    for c, head in enumerate(("Date", "Month", "Amount", "Euro", "Time", "Own", "Name"), 1):
        ws.cell(1, c, head)
    for r in range(2, 14):
        day = dt.datetime(2026, r - 1, 5)
        codes = ("mm-dd-yy", "mmm\\ yy", "#,##0.00", DOLLAR44, "m/d/yy h:mm", "dd\\.mm\\.yyyy",
                 "General")  # fmt: skip
        row = (day, day, r + 0.5, 1000 * r, day.replace(hour=6), day, "Müller" if r % 2 else "Adam")
        for c, (value, code) in enumerate(zip(row, codes, strict=True), 1):
            ws.cell(r, c, value).number_format = code
    charts = wb.create_sheet("Charts")
    for k, (labels, values) in enumerate(((1, 3), (2, 4), (5, 3), (6, 4), (3, 3), (4, 3))):
        chart = LineChart()
        chart.add_data(Reference(ws, min_col=values, min_row=1, max_row=6), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=labels, min_row=2, max_row=6))
        chart.title = f"labels {HEAD_OF[labels]}"
        charts.add_chart(chart, f"A{1 + 16 * k}")
    wb.create_sheet("Pivot")
    wb.create_sheet("Months")
    wb.calculation.fullCalcOnLoad = True
    held = io.BytesIO()
    wb.save(held)
    made = io.BytesIO()
    with zipfile.ZipFile(held) as src, zipfile.ZipFile(made, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            data = src.read(info)
            if info.filename == "xl/styles.xml":
                data = _with_codes(data)
            dst.writestr(info.filename, data)
    now = dt.datetime(2026, 12, 25, 9)
    with xlcraft.open(io.BytesIO(made.getvalue()), now=now) as book:
        for sheet, name, date in (
            ("Pivot", "PT", "Date"),
            (
                "Months",
                "Old",
                xlcraft.PivotField(
                    "Date", group=xlcraft.PivotGroup("months"), hidden_items=("May",)
                ),
            ),
        ):
            book[sheet].add_pivot_table("Data!A1:G13", "A3", rows=[date], name=name,
                                        values=[("Amount", "sum")])  # fmt: skip
        book.save(path)


def _with_codes(styles: bytes) -> bytes:
    """``styles`` with en-US's codes beside the ids 6 and 44, as Excel writes them."""
    text = styles.decode()
    for n, code in ((6, DOLLAR6), (44, DOLLAR44)):
        stored = code.replace('"', "&quot;")
        found = re.search(rf'<numFmt numFmtId="(\d+)" formatCode="{re.escape(stored)}"', text)
        assert found is not None  # openpyxl numbers it as a custom format
        text = text.replace(f'numFmtId="{found[1]}"', f'numFmtId="{n}"')
    return text.encode()


# Windows -------------------------------------------------------------------------------------


def _steps(case: str, k: int, act: Act) -> list[dict[str, Any]]:
    from capture.typing_jobs import key_items

    at, kind = f"{case}__{k}", act[0]
    if kind == "type":
        return [{"op": "type_keys", "id": at, "range": act[1], "text": key_items(act[2]),
                 "alerts": True}]  # fmt: skip
    if kind == "autofit":
        return [{"op": "autofit", "id": at, "columns": f"{act[1]}!{act[2]}"}]
    if kind == "filter_box":
        keys = [
            {"chord": ["ctrl", "shift", "l"]}, {"wait": 0.5}, *[{"key": "right"}] * (act[1] - 1),
            {"chord": ["alt", "down"]}, {"wait": 1}, "f", {"wait": 1}, act[2][0].lower(),
            {"wait": 1}, act[2][1], {"picture": "box"}, {"key": "enter"}, {"wait": 0.5},
        ]  # fmt: skip
        return [{"op": "press_keys", "id": at, "sheet": "List", "select": "A1", "keys": keys}]
    if kind == "filter":
        given: dict[str, Any] = {"operator": "values", "values": act[3]} if act[3] else {
            "operator": "and", "criteria1": act[2]}  # fmt: skip
        return [{"op": "autofilter", "id": at, "range": f"List!A1:E{len(LIST) + 1}",
                 "field": act[1], **given}]  # fmt: skip
    if kind == "reapply":
        return [{"op": "press_keys", "id": at, "sheet": act[1], "select": "A1",
                 "keys": [{"chord": ["ctrl", "alt", "l"]}, {"wait": 0.3}]}]  # fmt: skip
    if kind == "sort":
        return [{"op": "sort", "id": at, "range": f"List!A1:E{len(LIST) + 1}", "header": "yes",
                 "keys": [{"key": f"{act[1]}1"}]}]  # fmt: skip
    if kind == "replace":
        return [{"op": "replace", "id": at, "range": act[1], "what": act[2], "replacement": act[3],
                 "look_at": "part"}]  # fmt: skip
    if kind == "write":
        return [{"op": "write", "id": at, "range": act[1], "values": [[act[2]]]}]
    if kind == "group":
        sheet, _, cell = act[1].partition("!")
        return [{"op": "press_keys", "id": at, "sheet": sheet, "select": cell, "keys": [
            {"chord": ["alt", "shift", "right"]}, {"wait": 1}, *act[2]]}]  # fmt: skip
    if kind == "refresh":
        return [{"op": "refresh_pivot", "id": at, "pivot": act[2]}]
    return [{"op": "drill_down", "id": at, "range": act[1]}]


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-region-edits"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    shutil.copyfile(BASE, out / "files" / BASE.name)
    books = []
    for case, acts in CASES.items():
        steps: list[dict[str, Any]] = [
            {"op": "open"}, {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"}
        ]  # fmt: skip
        for k, act in enumerate(acts, 1):
            steps += _steps(case, k, act)
        steps += [{"op": "press_keys", "id": f"{case}__save", "keys": [{"chord": ["ctrl", "s"]},
                                                                       {"wait": 3}]},
                  {"op": "close", "save": False}]  # fmt: skip
        books.append({"file": BASE.name, "steps": steps})
    manifest = {
        "schema": 1, "job_id": job_id, "package": "xlcraft",
        "purpose": "xlcraft: a person's edits under Germany's regional settings",
        "requires": {"edition": "Microsoft 365"}, "region": "de-DE",
        "limits": {"job_seconds": 2700, "step_seconds": 120}, "workbooks": books,
    }  # fmt: skip
    text = json.dumps(manifest, indent=1, ensure_ascii=False)
    (out / "job.json").write_text(text + "\n", encoding="utf-8")
    return out


# What a copy holds ------------------------------------------------------------------------------


def _parts(name: str, act: Act) -> set[str]:
    kind = act[0]
    if kind in ("type", "replace", "write"):
        return {"cells " + act[1].partition("!")[0]} | ({"charts"} if name == "chart" else set())
    if kind == "autofit":
        return {f"columns {act[1]}"}
    if kind in ("filter", "filter_box"):
        return {"filters List"}
    if kind == "reapply":
        return {f"filters {act[1]}"}
    if kind == "sort":
        return {"cells List"}
    if kind == "drill":
        return {"details"}
    return {"pivots"}


def held(case: str, path: Path) -> list[str]:
    """What the copy of ``case`` holds where its acts reach, a row each."""
    import xlio

    from capture.autofilter_match import filters
    from capture.chart_read import rows
    from capture.pivot_import import _one_line, anonymous

    wanted = set().union(*(_parts(case, act) for act in CASES[case]))
    if case == "fit":
        wanted.add("columns Fit")
    out: list[str] = []

    def cells(book: Any, sheet: str, what: str) -> None:
        formats = book.styles.cell_formats
        formulas = {(f.row, f.column): f.formula.text for f in book[sheet].formulas()}
        for c in book[sheet].cells():
            fmt = formats[c.style]
            text = _one_line(f"{c.value!r}")
            out.append(f"{case}\t{what}\t{sheet}!{chr(64 + c.column)}{c.row}\t{text}\t"
                       f"{formulas.get((c.row, c.column)) or ''}\t{fmt.number_format_id}\t"
                       f"{fmt.number_format or ''}")  # fmt: skip

    def columns(book: Any, sheet: str) -> None:
        for s in book[sheet].columns:
            out.append(f"{case}\tcolumn\t{sheet}!{s.min}:{s.max}\t{s.raw_width}\t"
                       f"{int(s.best_fit)}\t{int(s.custom_width)}")  # fmt: skip

    with xlio.open(path) as book:
        for what in sorted(wanted):
            kind, _, sheet = what.partition(" ")
            if kind == "cells":
                cells(book, sheet, "cell")
            elif kind == "columns":
                columns(book, sheet)
            elif kind == "filters":
                out += [f"{case}\tfilter\t{sheet}\t{x}" for x in filters(path)[sheet]]
            elif kind == "charts":
                out += [f"{case}\tchart\t{x}" for x in rows(path) if "\tsha256\t" not in x]
            elif kind == "details":
                name = next(x.name for x in book.sheets if x.name not in _SHEETS)
                cells(book, name, "detail")
                columns(book, name)
            elif kind == "pivots":
                for name in ("Pivot", "Months"):
                    cells(book, name, "cell")
                    columns(book, name)
    if wanted & {"pivots", "details"}:
        with zipfile.ZipFile(io.BytesIO(anonymous(path.read_bytes()))) as z:
            for n in sorted(z.namelist()):
                if re.match(r"xl/(pivotCache/pivotCacheDef|pivotTables/pivotT|tables/)[^_]*$", n):
                    text = re.sub(r'\b(refreshedDate|xr\d*:uid)="[^"]*"', r'\1="*"',
                                  z.read(n).decode())  # fmt: skip
                    out.append(f"{case}\tpart\t{n}\t{_one_line(text)}")
            found = re.search(r"<dxfs\b.*?</dxfs>", z.read("xl/styles.xml").decode(), re.S)
            out.append(f"{case}\tdxfs\t{_one_line(found[0]) if found else ''}")
    return out


_SHEETS = {"Typed", "Checked", "Fit", "List", "Bar", "Data", "Charts", "Pivot", "Months", *HELD}
COLUMNS = "case\twhat\twhere\tfound"


def record(results: Path) -> Path:
    """The Windows recording from the job's result."""
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    lines = [f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}, "
             f"region {result['region']['name']}"]  # fmt: skip
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for case, acts in CASES.items():
        for k, act in enumerate(acts, 1):
            step = steps.get(f"{case}__{k}", {})
            error = " ".join(str((step.get("error") or {}).get("message") or "").split())[:160]
            shown = (step.get("result") or {}).get("dialogs") or []
            boxes = " ".join(f"box {d['title']}: {' '.join(d.get('texts') or [])}" for d in shown)
            said = json.dumps(act, ensure_ascii=False)
            lines.append(f"{case}\tstep {k}\t{said}\t{step.get('status', 'absent')}\t{error}\t"
                         f"{' '.join(boxes.split())}")  # fmt: skip
        copy = results / "artifacts" / f"{case}.win.xlsx"
        lines += held(case, copy) if copy.exists() else [f"{case}\tnot saved"]
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
    target.write_text(headed(COLUMNS, lines), encoding="utf-8")
    return target


# The Mac ------------------------------------------------------------------------------------------

_PERIODS = ("seconds", "minutes", "hours", "days", "months", "quarters", "years")


def mac(only: str = "") -> None:
    """Each case in Excel for Mac; the copies and a log go into ``capture/build``."""
    from capture.keys_probe import key_lines, osascript, quoted

    CONTAINER.mkdir(parents=True, exist_ok=True)
    note_run(SUITE)
    log: dict[str, Any] = {}

    def said(script: str) -> str:
        try:
            r = osascript(script)
        except subprocess.TimeoutExpired:
            return "error timed out, a box open"
        return f"ok {' '.join(r.stdout.split())}".strip() if r.returncode == 0 else (
            f"error {' '.join(r.stderr.split())[-200:]}")  # fmt: skip

    def tell(*lines: str) -> str:
        return said('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")

    def person(*lines: str) -> str:
        head = 'tell application "System Events" to tell process "Microsoft Excel"\n'
        return said(head + "\n".join(lines) + "\nend tell")

    def box() -> str:
        """The texts of a box over the entry, which is then backed out of."""
        read = person('set out to ""', "repeat with w in windows",
                      'if subrole of w is not "AXStandardWindow" then',
                      "repeat with t in (static texts of w)",
                      'set out to out & (value of t) & " "', "end repeat", "end if", "end repeat",
                      "return out").removeprefix("ok").strip()  # fmt: skip
        if read:
            person("repeat with w in windows", 'repeat with n in {"Cancel", "No", "OK"}',
                   'if subrole of w is not "AXStandardWindow" and exists button n of w then',
                   "click button n of w", "delay 0.7", "return n as text", "end if", "end repeat",
                   "end repeat")  # fmt: skip
            person("key code 53", "delay 0.4", "key code 53", "delay 0.4")
        return read

    def made(act: Act) -> tuple[str, str]:
        kind = act[0]
        sheet, _, cells = str(act[1]).partition("!")
        where = f'(range "{cells}" of worksheet "{sheet}" of active workbook)'
        listed = f'(range "A1:E{len(LIST) + 1}" of worksheet "List" of active workbook)'
        if kind == "type":
            tell("activate", "set display alerts to true",
                 f'activate object worksheet "{sheet}" of active workbook',
                 f'select range "{cells}" of active sheet', "delay 0.2")  # fmt: skip
            done = person(*key_lines(act[2]), "delay 0.5")
            return done, box()
        tell("set display alerts to false")
        if kind == "autofit":
            return tell(f'autofit (columns of range "{act[2]}" of worksheet "{act[1]}" of active '
                        "workbook)"), ""  # fmt: skip
        if kind == "filter":
            given = (
                "criteria1 {" + ", ".join(map(quoted, act[3])) + "} operator filter values"
                if act[3] else f"criteria1 {quoted(act[2])}"
            )  # fmt: skip
            return tell(f"autofilter range {listed} field {act[1]} {given}"), ""
        if kind == "reapply":
            return tell(f'apply filter (autofilter object of worksheet "{act[1]}" of active '
                        "workbook)"), ""  # fmt: skip
        if kind == "sort":
            key = f'(range "{act[1]}1" of worksheet "List" of active workbook)'
            return tell(f"sort {listed} key1 {key} order1 sort ascending header header yes"), ""
        if kind == "replace":
            return tell(f"replace {where} what {quoted(act[2])} replacement {quoted(act[3])} "
                        "look at part"), ""  # fmt: skip
        if kind == "write":
            return tell(f"set value of {where} to {act[2]}"), ""
        if kind == "group":
            chosen = ", ".join(str(k in act[3]).lower() for k in range(len(_PERIODS)))
            by = "by 7 " if act[3] == (3,) else ""
            return tell(f"group {where} {by}periods {{{chosen}}}"), ""
        if kind == "refresh":
            return tell(f'refresh table (pivot table "{act[2]}" of worksheet "{act[1]}" of active '
                        "workbook)"), ""  # fmt: skip
        return tell(f"set show detail of {where} to true"), ""

    for case, acts in CASES.items():
        if (only and case not in only.split(",")) or any(a[0] in WINDOWS_ONLY for a in acts):
            continue
        src, saved = (CONTAINER / f"{SUITE}_{case}{end}.xlsx" for end in ("", ".mac"))
        saved.unlink(missing_ok=True)
        shutil.copyfile(BASE, src)
        steps = [tell("activate", "set display alerts to false", "open workbook workbook file name "
                      f'"{src}" update links do not update links', "delay 0.5")]  # fmt: skip
        log[case] = {"steps": [made(act) for act in acts]}
        steps.append(tell("set display alerts to false", "save workbook as active workbook "
                          f'filename "{saved}" file format workbook normal file format',
                          "close active workbook saving no"))  # fmt: skip
        log[case]["file"] = steps
        if saved.exists():
            shutil.copyfile(saved, BUILD / saved.name)
        print(case, log[case], flush=True)
    tell("set display alerts to true")
    text = json.dumps(log, indent=1, ensure_ascii=False)
    (BUILD / f"{SUITE}_mac.json").write_text(text + "\n", encoding="utf-8")


def mac_record(build: Path) -> Path:
    log = json.loads((build / f"{SUITE}_mac.json").read_text(encoding="utf-8"))
    lines = [mac_head(f"{SUITE}.py mac", build, SUITE, ", Excel run under de_DE")]
    for case, acts in CASES.items():
        if case not in log:
            continue
        for k, (act, (done, box)) in enumerate(zip(acts, log[case]["steps"], strict=True), 1):
            said = json.dumps(act, ensure_ascii=False)
            lines.append(f"{case}\tstep {k}\t{said}\t{done}\t\t{box}")
        copy = build / f"{SUITE}_{case}.mac.xlsx"
        lines += held(case, copy) if copy.exists() else [f"{case}\tnot saved"]
    target = ROOT / "tests" / "captures" / f"{SUITE}_mac.tsv"
    target.write_text(headed(COLUMNS, lines), encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "job", "record", "mac", "mac-record"])
    parser.add_argument("path", nargs="?", default="", help="or, for mac, the cases to make")
    args = parser.parse_args()
    if args.action == "base":
        base(BASE)
        print(BASE)
    elif args.action == "job":
        print(job(Path(args.path), dt.datetime.now().strftime("%Y%m%d-%H%M%S")))
    elif args.action == "record":
        print(record(Path(args.path)))
    elif args.action == "mac":
        mac(args.path)
    else:
        print(mac_record(Path(args.path)))


if __name__ == "__main__":
    main()
