"""What Excel makes of edits under another region's settings: ``region_edits`` and its kin.

    uv run python -m capture.region_edits base               # files/region_edits_base.xlsx
    uv run python -m capture.region_edits job OUT_DIR        # the Windows job's folder
    uv run python -m capture.region_edits record RESULTS     # windows/region_edits.tsv
    uv run python -m capture.region_edits mac                # Excel for Mac: drives it
    uv run python -m capture.region_edits mac-record BUILD   # region_edits_mac.tsv

``--suite`` names the suite: ``region_edits`` (Germany, the default), ``region_edits_es`` (Spain) or
``region_edits_mx`` (Mexico), these two on one base, ``files/region_edits_es_base.xlsx``; or
``region_more``, Spain again: pivot tables with label filters given texts or a slicer over months,
refreshed, and texts typed into a table; or ``region_labels``, Germany: texts typed into the dialog
of a pivot table's label filter. The last two have bases of their own.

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
from dataclasses import dataclass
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
Rows = list[tuple[str, dt.date, float, float, str]]
Fitted = list[tuple[list[Any], str]]
Held = dict[str, tuple[int, dict[str, Any]]]
FITTED: Fitted = [  # a column of sheet Fit each, from G: its values and format
    ([46387], "mm-dd-yy"), ([46387.5729166667], "m/d/yy h:mm"), ([46387], "dddd, d. mmmm yyyy"),
    ([1234.5], "General"), ([1234567.891], "#,##0.00"), ([-1234.5], DOLLAR6),
    (["Müller-Österreich"], "General"), ([46387], "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy"),
]  # fmt: skip
LIST: Rows = [  # name, date, amount, amount under #,##0.00, text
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
HELD: Held = {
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


@dataclass(frozen=True)
class Suite:
    """One region's cases, and the base they edit."""

    name: str
    region: str
    country: str
    base: Path
    cases: dict[str, list[Act]]
    held: Held
    listed: Rows
    fitted: Fitted
    typed_rows: int  # the cells of each column of Typed
    item: str  # the text of the inline list
    own: str  # the last date format of Data, the file's own
    names: tuple[str, str]
    pivots: tuple[str, ...] = ("Pivot", "Months")  # the sheets of pivot tables a case records
    parts: str = "pivotCache/pivotCacheDef|pivotTables/pivotT|tables/"

    @property
    def area(self) -> str:
        """The list with its header."""
        return f"A1:E{len(self.listed) + 1}"


GERMANY = Suite(SUITE, "de-DE", "Germany", BASE, CASES, HELD, LIST, FITTED, len(TEXTS), "Ja",
                "dd\\.mm\\.yyyy", ("Adam", "Müller"))  # fmt: skip

# Spain and Mexico, on one base -------------------------------------------------------------------

SPANISH_LIST: Rows = [  # names Spanish orders its own way, and the Sundays about 25 December 2026
    ("Nuñez", dt.date(2026, 2, 1), 1.5, 1234.5, "1,5"),
    ("Nunzio", dt.date(2026, 1, 2), 2.5, 1.5, "1.5"),
    ("Ñandú", dt.date(2026, 5, 13), 1234.5, 2.25, "mayo"),
    ("Nube", dt.date(2026, 12, 20), 46143, 1000, "marzo"),
    ("Oca", dt.date(2025, 12, 31), 3, 99, "1/2/2026"),
    ("llano", dt.date(2026, 12, 27), 15, 15, "3"),
    ("luz", dt.date(2026, 5, 1), 7, 7, "sept"),
    ("chico", dt.date(2026, 12, 21), 8, 8, "sep"),
    ("cumbre", dt.date(2026, 9, 3), 9, 9, "ene"),
]
SPANISH_FITTED: Fitted = [
    ([46387], "mm-dd-yy"), ([46387.5729166667], "m/d/yy h:mm"),
    ([46271], 'dddd, d "de" mmmm "de" yyyy'), ([1234.5], "General"), ([1234567.891], "#,##0.00"),
    ([-1234.5], DOLLAR6), (["Peñíscola"], "General"),
    ([46387], "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy"),
    ([0.75], "h:mm AM/PM"), ([46271], "d-mmm-yy"),
]  # fmt: skip
SPANISH_HELD: Held = {
    **{k: v for k, v in HELD.items() if not k.endswith(("date", "date_us", "date_text"))},
    "list_date": (2, {"values": ["01/02/2026", "1/2/26", "01/02/26"]}),
    "list_date_us": (2, {"values": ["2/1/2026", "2/1/26"]}),
    "gt_date": (2, {"custom": [("greaterThan", "46054")]}),
    "gt_date_text": (2, {"custom": [("greaterThan", "1/2/2026")]}),
    "gt_name": (1, {"custom": [("greaterThan", "nz")]}),
    "ne_name": (1, {"custom": [("notEqual", "ñandú")]}),
    "this_week": (2, {"dynamic": "thisWeek"}),
}
_TYPED = ("5 €", "$5", "1,5", "1.5", "1/2/2026", "1.234", "13:45", "5-ene-26", "3 sept 2026",
          "2:30 p. m.")  # fmt: skip


def _spanish(name: str, region: str, country: str, amount: str, wide: tuple[str, ...],
             shown: tuple[str, str], ours: str, theirs: str) -> Suite:  # fmt: skip
    """A suite on the Spanish base; ``ours`` is the region's 1.5 and ``theirs`` the other's."""
    texts = (amount, *_TYPED)
    typed = [("type", f"Typed!{c}{r}", t) for c in TARGETS for r, t in enumerate(texts, 2)]
    two = ours.replace("1", "2")
    cases: dict[str, list[Act]] = {
        **CASES,
        "typed": typed,
        "checked": [("type", f"Checked!A{r}", text) for r, text in enumerate(
            ("1,5", "1.5", "2,5", "2.5", "Sí"), 1)]
        + [("type", f"Checked!B{r}", text) for r, text in enumerate(
            (ours, ours.replace("1", "0"), theirs), 1)],
        "fit": [("type", f"Fit!{c}2", text) for c, text in zip("ABCDE", wide, strict=True)]
        + [("autofit", "Fit", "G:P")],
        "box_gt": [_filter(3, "G", two)],
        "box_gt_point": [_filter(3, "G", theirs.replace("1", "2"))],
        "box_eq": [_filter(3, "E", ours)],
        "box_eq_shown": [_filter(4, "E", shown[0])],
        "box_eq_plain": [_filter(4, "E", shown[1])],
        "box_date_eq": [_filter(2, "E", "1/2/2026")],
        "box_text": [_filter(1, "I", "Ñ")],
        "box_ne_name": [_filter(1, "N", "Ñandú")],
        "om_eq_comma": [("filter", 3, f"={ours}", None)],
        "om_values": [("filter", 3, None, [ours, "3"])],
        "om_values_shown": [("filter", 4, None, [shown[0]])],
        "held": [("reapply", x) for x in SPANISH_HELD],
        "replace_date": [("replace", "Bar!A1:A6", "1/2/", "3/4/")],
    }  # fmt: skip
    del cases["box_date_after"]  # its key opens another entry of the menu
    base = BASE.with_name(f"{SUITE}_es_base.xlsx")
    return Suite(name, region, country, base, cases, SPANISH_HELD, SPANISH_LIST, SPANISH_FITTED,
                 len(texts), "Sí", "dd/mm/yyyy", ("Adán", "Núñez"))  # fmt: skip


SPAIN = _spanish(
    f"{SUITE}_es", "es-ES", "Spain", "1.234,50 €",
    ("31/12/2026 13:45", "1234567,89 €", "31 de diciembre de 2026", "12345678901,5", "31/12/2026"),
    ("1.234,50", "1234,5"), "1,5", "1.5",
)  # fmt: skip
MEXICO = _spanish(
    f"{SUITE}_mx", "es-MX", "Mexico", "$1,234.50",
    ("31/12/2026 13:45", "$1234567.89", "31 de diciembre de 2026", "12345678901.5", "31/12/2026"),
    ("1,234.50", "1234.5"), "1.5", "1,5",
)  # fmt: skip

# Further cases in Spain: label filters given texts, a slicer over months, a table typed into -----

LABELS = {  # a pivot table's sheet: its row field and the text of the label filter it holds
    "GtPoint": ("Amount", "label_greater_than", "1.5"),
    "GtComma": ("Amount", "label_greater_than", "1,5"),
    "EqPoint": ("Amount", "label_equals", "1.5"),
    "EqComma": ("Amount", "label_equals", "1,5"),
    "GtName": ("Name", "label_greater_than", "nz"),
    "NeName": ("Name", "label_does_not_equal", "Ñandú"),
}
MORE_CASES: dict[str, list[Act]] = {
    **{f"label_{name.lower()}": [("refresh", name, name)] for name in LABELS},
    "slicer_months": [("refresh", "Sliced", "Sliced")],
    "table": [("type", "Table!B3", "4,5"), ("type", "Table!C3", "1/2/2026"),
              ("type", "Table!A5", "nuevo"), ("type", "Table!B5", "2,5")],
    "table_header": [("type", "Table!B1", "1,5"), ("type", "Table!C1", "1/2/2026")],
    "table_formula": [("type", "Table!D2", "=B2*1,5")],
}  # fmt: skip
MORE = Suite(
    "region_more", "es-ES", "Spain", BASE.with_name("region_more_base.xlsx"), MORE_CASES, {},
    SPANISH_LIST, [], 0, "", "", ("", ""), (*LABELS, "Sliced"),
    "pivotCache/pivotCacheDef|pivotTables/pivotT|tables/|slicerCaches/",
)  # fmt: skip

# Texts a person types into the dialog of a pivot table's label filter, in Germany ----------------

# each kind's letter in Windows' menu Label Filters, and its name in the Mac's filter window
KINDS = {
    "label_equals": ("E", "Equals"), "label_does_not_equal": ("N", "Does Not Equal"),
    "label_greater_than": ("G", "Greater Than"),
    "label_greater_than_or_equal_to": ("O", "Greater Than Or Equal To"),
    "label_less_than": ("L", "Less Than"),
    "label_less_than_or_equal_to": ("Q", "Less Than Or Equal To"),
    "label_between": ("W", "Between"), "label_not_between": ("B", "Not Between"),
    "label_contains": ("A", "Contains"),
}  # fmt: skip
_DAYS = [dt.date(2024, 5, 1), dt.date(2024, 6, 1), dt.date(2024, 11, 20)]
LABELED: dict[str, list[Any]] = {  # each sheet's pivot table: the items of its row field
    "Plain": [0.25, 0.5, 1.5, 2.5, 15, 1234.5, -3],  # numbers alone
    "Worded": [0.25, 0.5, 1.5, 2.5, 15, 1234.5, -3, "abc"],
    "Digits": [0.25, 0.5, 1.5, 2.5, 15, 1234.5, -3, "abc", "0,5", "7,0"],
    "Dated": [*_DAYS, 0.75, 3.5, 45700.25],  # dates and numbers
    "Mixed": [*_DAYS, 0.75, 3.5, 45700.25, "abc", "zebra", "1.6.2024"],
}
_ORDERED: list[tuple[str, ...]] = [
    ("label_equals", "0,5"), ("label_does_not_equal", "0,5"), ("label_greater_than", "1,5"),
    ("label_greater_than_or_equal_to", "1,5"), ("label_less_than", "1,5"),
    ("label_less_than_or_equal_to", "1,5"), ("label_between", "0,5", "2,5"),
    ("label_not_between", "0,5", "2,5"), ("label_contains", "1,5"),
]  # fmt: skip
_DATES: list[tuple[str, ...]] = [
    ("label_equals", "1.6.2024"), ("label_does_not_equal", "1.6.2024"),
    ("label_greater_than", "01.05.2024"), ("label_greater_than", "1/5/2024"),
    ("label_less_than", "1.6.2024"), ("label_between", "1.5.2024", "1.7.2024"),
]  # fmt: skip
_TYPED_LABELS: dict[str, list[tuple[str, ...]]] = {  # by sheet: a kind and its texts
    "Plain": [*_ORDERED, *(("label_greater_than", x) for x in (
        "1.5", "1.000", "1.234,5", "50%", "1,5 €", "1/2", "abc"))],
    "Worded": [_ORDERED[1], _ORDERED[2], _ORDERED[6]],
    "Digits": [*_ORDERED, ("label_greater_than", "50%")],
    "Dated": [*_DATES, *(("label_greater_than", x) for x in (
        "5/13/2024", "2024-05-01", "1. Mai 2024", "12:00", "3,5"))],
    "Mixed": [*_DATES, ("label_greater_than", "3,5")],
}  # fmt: skip
TYPED_LABELS = {
    f"{sheet.lower()}_{k}": (sheet, *given)
    for sheet, asked in _TYPED_LABELS.items()
    for k, given in enumerate(asked, 1)
}
TYPED_IN = Suite(
    "region_labels", "de-DE", "Germany", BASE.with_name("region_labels_base.xlsx"),
    {case: [("label", f"{sheet}!A3", kind, list(texts))]
     for case, (sheet, kind, *texts) in TYPED_LABELS.items()},
    {}, [], [], 0, "", "", ("", ""), tuple(LABELED),
)  # fmt: skip


def labels_base(suite: Suite) -> None:
    """The workbook of :data:`TYPED_IN`: a pivot table of each list of :data:`LABELED`."""
    import xlcraft

    with xlcraft.new(now=dt.datetime(2026, 12, 25, 9)) as book:
        book.rename_sheet("Sheet1", "Src")
        for column, (name, items) in zip("ADGJM", LABELED.items(), strict=True):
            rows = [["Item", "Amount"], *([x, 2**k] for k, x in enumerate(items))]
            book["Src"].set_values(f"{column}1", rows)
            source = f"Src!{column}1:{chr(ord(column) + 1)}{len(rows)}"
            book.create_sheet(name).add_pivot_table(
                source, "A3", rows=["Item"], values=[("Amount", "sum")], name=name
            )
        book.save(suite.base)


SUITES = {s.name: s for s in (GERMANY, SPAIN, MEXICO)}
OTHERS = {s.name: s for s in (MORE, TYPED_IN)}


def more_base(suite: Suite) -> None:
    """The workbook of :data:`MORE`, made by xlcraft in en-US."""
    import xlcraft

    rows = [[name, amount, day] for name, day, amount, *_ in suite.listed]
    area = f"Src!A1:C{len(rows) + 1}"
    apart = area.replace("Src", "Other")  # a cache of its own: a refresh reads every table of one
    with xlcraft.new(now=dt.datetime(2026, 12, 25, 9)) as book:
        book.rename_sheet("Sheet1", "Src")
        book["Src"].set_values("A1", [["Name", "Amount", "Date"], *rows])
        book.create_sheet("Other").set_values("A1", [["Name", "Amount", "Date"], *rows])
        for name, (on, kind, text) in LABELS.items():
            row = xlcraft.PivotField(on, filters=(xlcraft.PivotFilter(kind, text),))  # type: ignore[arg-type]
            values = [("Name", "count")]
            source = apart if name == "GtComma" else area
            book.create_sheet(name).add_pivot_table(
                source, "A3", rows=[row], values=values, name=name
            )
        sheet = book.create_sheet("Sliced")
        months = xlcraft.PivotField("Date", group=xlcraft.PivotGroup("months"))
        sheet.add_pivot_table(area, "A3", rows=[months], values=[("Amount", "sum")], name="Sliced")
        slicer = sheet.add_slicer("Sliced", "Months (Date)", "E3")
        book.select_slicer_items(slicer, ["Jan", "May"])
        sheet = book.create_sheet("Table")
        given = [["Name", "Amount", "Day", "More"]]
        given += [[x[0], x[1], x[2], None] for x in rows[:3]]
        sheet.set_values("A1", given)
        sheet.add_table("A1:D4", name="Typed")
        book.save(suite.base)


def _list(ws: Any, listed: Rows) -> None:
    for c, head in enumerate(HEAD, 1):
        ws.cell(1, c, head)
    for r, row in enumerate(listed, 2):
        for c, value in enumerate(row, 1):
            cell = ws.cell(r, c, value)
            if c == 2:
                cell.number_format = "mm-dd-yy"
            if c == 4:
                cell.number_format = "#,##0.00"


def base(suite: Suite) -> None:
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
        for r in range(2, 2 + suite.typed_rows):
            ws[f"{column}{r}"].number_format = code
            ws[f"{column}{r}"] = 7
    ws = wb.create_sheet("Checked")
    ws.column_dimensions["A"].width = ws.column_dimensions["B"].width = 24
    inline = DataValidation(type="list", formula1=f'"1.5,2.5,{suite.item}"', showErrorMessage=True)
    above = DataValidation(type="decimal", operator="greaterThan", formula1="1", allow_blank=True,
                           showErrorMessage=True)  # fmt: skip
    inline.add("A1:A9")
    above.add("B1:B9")
    ws.add_data_validation(inline)
    ws.add_data_validation(above)
    ws = wb.create_sheet("Fit")
    ws["A1"] = "typed"
    for k, (values, code) in enumerate(suite.fitted):
        for r, value in enumerate(values, 2):
            cell = ws.cell(r, 7 + k, value)
            cell.number_format = code
    _list(wb.create_sheet("List"), suite.listed)
    for name, (field, record) in suite.held.items():
        ws = wb.create_sheet(name)
        _list(ws, suite.listed)
        ws.auto_filter.ref = suite.area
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
        codes = ("mm-dd-yy", "mmm\\ yy", "#,##0.00", DOLLAR44, "m/d/yy h:mm", suite.own,
                 "General")  # fmt: skip
        row = (day, day, r + 0.5, 1000 * r, day.replace(hour=6), day, suite.names[r % 2])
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
        book.save(suite.base)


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


def _steps(suite: Suite, case: str, k: int, act: Act) -> list[dict[str, Any]]:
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
        return [{"op": "autofilter", "id": at, "range": f"List!{suite.area}",
                 "field": act[1], **given}]  # fmt: skip
    if kind == "reapply":
        return [{"op": "press_keys", "id": at, "sheet": act[1], "select": "A1",
                 "keys": [{"chord": ["ctrl", "alt", "l"]}, {"wait": 0.3}]}]  # fmt: skip
    if kind == "sort":
        return [{"op": "sort", "id": at, "range": f"List!{suite.area}", "header": "yes",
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
    if kind == "label":
        sheet, _, cell = act[1].partition("!")
        wait = {"wait": 1}
        texts = [act[3][0], *(x for text in act[3][1:] for x in ({"key": "tab"}, text))]
        return [{"op": "press_keys", "id": at, "sheet": sheet, "select": cell, "keys": [
            {"chord": ["alt", "down"]}, wait, "L", wait, KINDS[act[2]][0], wait, wait, *texts,
            {"picture": "box"}, wait, {"key": "enter"}, wait]}]  # fmt: skip
    if kind == "refresh":
        return [{"op": "refresh_pivot", "id": at, "pivot": act[2]}]
    return [{"op": "drill_down", "id": at, "range": act[1]}]


def job(suite: Suite, root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-{suite.name.replace('_', '-')}"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    shutil.copyfile(suite.base, out / "files" / suite.base.name)
    books = []
    for case, acts in suite.cases.items():
        steps: list[dict[str, Any]] = [
            {"op": "open"}, {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"}
        ]  # fmt: skip
        for k, act in enumerate(acts, 1):
            steps += _steps(suite, case, k, act)
        steps += [{"op": "press_keys", "id": f"{case}__save", "keys": [{"chord": ["ctrl", "s"]},
                                                                       {"wait": 3}]},
                  {"op": "close", "save": False}]  # fmt: skip
        books.append({"file": suite.base.name, "steps": steps})
    manifest = {
        "schema": 1, "job_id": job_id, "package": "xlcraft",
        "purpose": f"xlcraft: a person's edits under {suite.country}'s regional settings",
        "requires": {"edition": "Microsoft 365"}, "region": suite.region,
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


def held(case: str, path: Path, suite: Suite | None = None) -> list[str]:
    """What the copy of ``case`` holds where its acts reach, a row each."""
    import xlio

    from capture.autofilter_match import filters
    from capture.chart_read import rows
    from capture.pivot_import import _one_line, anonymous

    suite = suite or GERMANY
    wanted = set().union(*(_parts(case, act) for act in suite.cases[case]))
    if case == "fit":
        wanted.add("columns Fit")
    if case.startswith("table"):
        wanted.add("tables")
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
                name = next(x.name for x in book.sheets if x.name not in {*_SHEETS, *suite.held})
                cells(book, name, "detail")
                columns(book, name)
            elif kind == "pivots":
                for name in suite.pivots:
                    cells(book, name, "cell")
                    columns(book, name)
    if wanted & {"pivots", "details", "tables"}:
        with zipfile.ZipFile(io.BytesIO(anonymous(path.read_bytes()))) as z:
            for n in sorted(z.namelist()):
                if re.match(rf"xl/({suite.parts})[^_]*$", n):
                    text = re.sub(r'\b(refreshedDate|xr\d*:uid)="[^"]*"', r'\1="*"',
                                  z.read(n).decode())  # fmt: skip
                    out.append(f"{case}\tpart\t{n}\t{_one_line(text)}")
            found = re.search(r"<dxfs\b.*?</dxfs>", z.read("xl/styles.xml").decode(), re.S)
            out.append(f"{case}\tdxfs\t{_one_line(found[0]) if found else ''}")
    return out


_SHEETS = {"Typed", "Checked", "Fit", "List", "Bar", "Data", "Charts", "Pivot", "Months"}
COLUMNS = "case\twhat\twhere\tfound"


def record(suite: Suite, results: Path) -> Path:
    """The Windows recording from the job's result."""
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    lines = [f"# capture/region_edits.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}, "
             f"region {result['region']['name']}"]  # fmt: skip
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for case, acts in suite.cases.items():
        for k, act in enumerate(acts, 1):
            step = steps.get(f"{case}__{k}", {})
            error = " ".join(str((step.get("error") or {}).get("message") or "").split())[:160]
            shown = (step.get("result") or {}).get("dialogs") or []
            boxes = " ".join(f"box {d['title']}: {' '.join(d.get('texts') or [])}" for d in shown)
            said = json.dumps(act, ensure_ascii=False)
            lines.append(f"{case}\tstep {k}\t{said}\t{step.get('status', 'absent')}\t{error}\t"
                         f"{' '.join(boxes.split())}")  # fmt: skip
        copy = results / "artifacts" / f"{case}.win.xlsx"
        lines += held(case, copy, suite) if copy.exists() else [f"{case}\tnot saved"]
    target = ROOT / "tests" / "captures" / "windows" / f"{suite.name}.tsv"
    target.write_text(headed(COLUMNS, lines), encoding="utf-8")
    return target


# The Mac ------------------------------------------------------------------------------------------

_PERIODS = ("seconds", "minutes", "hours", "days", "months", "quarters", "years")


def mac(suite: Suite, only: str = "") -> None:
    """Each case in Excel for Mac; the copies and a log go into ``capture/build``."""
    from capture.keys_probe import key_lines, osascript, quoted

    CONTAINER.mkdir(parents=True, exist_ok=True)
    note_run(suite.name)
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

    def labeled(sheet: str, cell: str, kind: str, texts: list[str]) -> str:
        """Texts typed into the filter window of a pivot table's Row Labels cell."""
        tell("activate", f'activate object worksheet "{sheet}" of active workbook',
             f'select range "{cell}" of active sheet', "delay 0.3")  # fmt: skip
        pane = 'first window whose subrole is "AXFloatingWindow"'
        opened = person(
            "set frontmost to true", "key code 125 using {option down}", "delay 1.5",
            f"set pane to {pane}", "set mypops to pop up buttons of pane", "set mytops to {}",
            "repeat with m in mypops", "set end of mytops to item 2 of (position of m as list)",
            "end repeat", "set chosen to missing value",
            "repeat with n from 1 to count of mypops", "set higher to 0",
            "repeat with t in mytops",
            "if (contents of t) < (item n of mytops) then set higher to higher + 1", "end repeat",
            "if higher is 1 then set chosen to item n of mypops",  # under Sort by, over By value
            "end repeat", "click chosen", "delay 0.7",
            f'click menu item "{kind}" of menu 1 of chosen', "delay 0.7",
            "return role of UI elements of pane",
        )  # fmt: skip
        if not opened.startswith("ok"):
            return opened
        for n, text in enumerate(texts, 1):
            put = person(
                f"set pane to {pane}",
                'set boxes to (text fields of pane whose subrole is not "AXSearchField")',
                f"set focused of (item {n} of boxes) to true", "delay 0.3",
                *key_lines(text), "delay 0.7",
            )  # fmt: skip
            if not put.startswith("ok"):
                return f"{put} after {opened}"
        subprocess.run(["screencapture", "-x", str(BUILD / f"{sheet}_{kind}.png")], check=False)
        return person(f"set pane to {pane}", "click (first button of pane whose subrole is "
                      '"AXCloseButton")', "delay 0.7")  # fmt: skip

    def made(act: Act) -> tuple[str, str]:
        kind = act[0]
        sheet, _, cells = str(act[1]).partition("!")
        where = f'(range "{cells}" of worksheet "{sheet}" of active workbook)'
        listed = f'(range "{suite.area}" of worksheet "List" of active workbook)'
        if kind == "label":
            return labeled(sheet, cells, KINDS[act[2]][1], act[3]), box()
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

    for case, acts in suite.cases.items():
        if (only and case not in only.split(",")) or any(a[0] in WINDOWS_ONLY for a in acts):
            continue
        src, saved = (CONTAINER / f"{suite.name}_{case}{end}.xlsx" for end in ("", ".mac"))
        saved.unlink(missing_ok=True)
        shutil.copyfile(suite.base, src)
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
    (BUILD / f"{suite.name}_mac.json").write_text(text + "\n", encoding="utf-8")


def mac_record(suite: Suite, build: Path) -> Path:
    log = json.loads((build / f"{suite.name}_mac.json").read_text(encoding="utf-8"))
    lines = [
        mac_head(
            "region_edits.py mac",
            build,
            suite.name,
            f", Excel run under {suite.region.replace('-', '_')}",
        )
    ]
    for case, acts in suite.cases.items():
        if case not in log:
            continue
        for k, (act, (done, box)) in enumerate(zip(acts, log[case]["steps"], strict=True), 1):
            said = json.dumps(act, ensure_ascii=False)
            lines.append(f"{case}\tstep {k}\t{said}\t{done}\t\t{box}")
        copy = build / f"{suite.name}_{case}.mac.xlsx"
        lines += held(case, copy, suite) if copy.exists() else [f"{case}\tnot saved"]
    target = ROOT / "tests" / "captures" / f"{suite.name}_mac.tsv"
    target.write_text(headed(COLUMNS, lines), encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "job", "record", "mac", "mac-record"])
    parser.add_argument("path", nargs="?", default="", help="or, for mac, the cases to make")
    parser.add_argument("--suite", choices=[*SUITES, *OTHERS], default=SUITE)
    args = parser.parse_args()
    suite = {**SUITES, **OTHERS}[args.suite]
    if args.action == "base":
        {MORE.name: more_base, TYPED_IN.name: labels_base}.get(suite.name, base)(suite)
        print(suite.base)
    elif args.action == "job":
        print(job(suite, Path(args.path), dt.datetime.now().strftime("%Y%m%d-%H%M%S")))
    elif args.action == "record":
        print(record(suite, Path(args.path)))
    elif args.action == "mac":
        mac(suite, args.path)
    else:
        print(mac_record(suite, Path(args.path)))


if __name__ == "__main__":
    main()
