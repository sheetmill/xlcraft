"""Which rows Excel hides for each AutoFilter criterion, and its record: ``autofilter_match``.

    uv run python -m capture.autofilter_match job OUT_DIR          # the Windows job's folder
    uv run python -m capture.autofilter_match record RESULTS       # windows/autofilter_match.tsv
    uv run python -m capture.autofilter_match mac                  # Excel for Mac: drives it
    uv run python -m capture.autofilter_match mac-record BUILD     # autofilter_match_mac.tsv

Excel is driven only by the job and the ``mac`` action. One workbook per group of cases, one sheet
per case, built with openpyxl: A1 "Key", B1 "Val" (C1 "Tag" for a second filtered column), each
row's label in A and the value under test in B, with its number format, fill, font, a conditional
format, a merge or a row hidden by hand as the case says.

Route "reapply": the case's criterion is written as the sheet's ``autoFilter`` record, no row
hidden by it; Excel opens the workbook, reapplies every sheet's filter (Windows: Ctrl+Alt+L on each
sheet, Ctrl+PageDown between them; Mac: AppleScript's ``apply filter``) and saves a copy. Route
"om": a plain list, and Excel applies the criterion itself (the job format's ``autofilter``;
AppleScript's ``autofilter range``, which takes no numeric criteria, so its twin holds values and
custom criteria only). Recorded per sheet, as saved: the ``autoFilter`` element, the differential
format a color filter names, and which rows are hidden. Dynamic date filters are evaluated on the
machine's clock: the date the workbooks were built is in the header.

The cases are a group for each kind of criterion xlcraft's filters apply (values lists, custom
comparisons and wildcards, top and bottom, averages, dynamic dates, cell and font colors, icons,
two columns at once, trimming, errors, merged cells, rows hidden by hand), and theme and indexed
colors against a color criterion (group ``theme``).
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

D = dt.date
Cell = dict[str, Any]


def C(v: Any = None, f: str | None = None, **kw: Any) -> Cell:  # noqa: N802 - a cell, short
    """A cell: ``v`` its value, ``f`` its number format; ``fill``/``font`` an RGB, ``fill_theme``/
    ``font_theme`` a (theme, tint), ``fill_indexed``/``font_indexed`` an index, ``font_none`` a font
    without a color; ``err`` an error value, ``fx`` a formula, ``hide`` hidden by hand, ``cf`` under
    the case's conditional format."""
    d: Cell = {"v": v}
    if f:
        d["f"] = f
    d.update(kw)
    return d


TEXTS = [
    C("apple"),
    C("Apple"),
    C("APPLE"),
    C(" apple"),
    C("apple "),
    C("pineapple"),
    C("banana"),
    C("ap"),
    C(None),
    C(5),
    C("*x"),
    C("ax"),
    C("x?y"),
    C("xay"),
    C("a*"),
    C("ab"),
]
NUMS_FMT = [
    C(1234.5, "#,##0.00"),
    C(1234.5),
    C("1234.5"),
    C(0.5, "0%"),
    C(3, "0.0"),
    C(3),
    C(5, "0.00"),
    C("5"),
    C(5.0001, "0"),
    C(15),
    C(7, "000"),
    C("007"),
    C(None),
]
MIXED = [
    C(5),
    C(10),
    C(10.5),
    C(20),
    C("20"),
    C("abc"),
    C(None),
    C(True),
    C("#N/A", err=True),
    C(D(2025, 1, 1), "yyyy-mm-dd"),
    C(-3),
    C("Zebra"),
    C("m"),
    C("M"),
    C("nap"),
    C(99),
]
DATES = [
    C(D(2025, 3, 5), "yyyy-mm-dd"),
    C(dt.datetime(2025, 3, 31, 23, 0), "yyyy-mm-dd hh:mm"),
    C(D(2025, 4, 1), "yyyy-mm-dd"),
    C(D(2026, 7, 1), "d-mmm-yy"),
    C(45721),
    C("2025-03-05"),
    C(D(2024, 3, 5), "yyyy-mm-dd"),
    C(dt.datetime(2025, 4, 1, 12, 0), "m/d/yyyy h:mm"),
    C(None),
]
TOPDATA = [
    C(5),
    C(9),
    C(9),
    C(7),
    C(3),
    C(1),
    C(8),
    C(2),
    C("100"),
    C(None),
    C(True),
    C("#N/A", err=True),
]
TENS = [C(v) for v in (10, 20, 30, 40, 50, 60, 70, 80, 90, 100)]
AVG = [C(1), C(2), C(3), C(10), C("50"), C(None), C(True), C(4, hide=True)]
COLORS = [
    C("red", fill="FFFF0000"),
    C("cf", cf=True),
    C("near", fill="FFFE0000"),
    C("none"),
    C("blue", fill="FF0000FF"),
    C("redfont", font="FFFF0000"),
    C("cffont", cf=True),
    C("red2", fill="FFFF0000", font="FFFF0000"),
]
ICONS = [C(v, cf=True) for v in range(1, 10)] + [C("x"), C(None)]
BLANKS = [C("x"), C(None), C(fx='=""'), C(" "), C(0)]
TRIM = [
    C("pear"),
    C("\tpear"),
    C("pear "),
    C("  pear  "),
    C("PEAR"),
    C("pe ar"),
    C("pears"),
    C("   "),
]
NE5 = [C(5, "0.00"), C(5), C("5"), C(6), C(None), C(" 5")]
EQ_DATE = [C(D(2025, 3, 5), "m/d/yyyy"), C(D(2025, 3, 5), "yyyy-mm-dd"), C("3/5/2025"), C(45721)]
DYNF = [
    C(46300, "0.00"),
    C(46300, "h:mm"),
    C(46300, "mmm"),
    C(46300, "d"),
    C(46300, "[h]:mm"),
    C(46300, "yyyy"),
    C(46300),
    C(46300, "m/d/yy"),
    C(46300, "@"),
]
FONTS_H = [
    C("red", font="FFFF0000"),
    C("blue", font="FF0000FF"),
    C("auto"),
    C("black", font="FF000000"),
    C("redfill", fill="FFFF0000"),
]
NUMW = [C(15), C("15"), C(5, "0.00"), C(" 25 "), C(105), C(None), C("#N/A", err=True), C(True)]
FONTS_G = [
    C("red", font="FFFF0000"),
    C("cfred", cf=True),
    C("auto"),
    C("black", font="FF000000"),
    C("redfill", fill="FFFF0000"),
    C("blue", font="FF0000FF"),
]
CELLS_G = [
    C("red", fill="FFFF0000"),
    C("none"),
    C("white", fill="FFFFFFFF"),
    C("blue", fill="FF0000FF"),
    C("redfont", font="FFFF0000"),
]
# theme and indexed colors (openpyxl's theme: accent1 4F81BD is theme 4, accent2 C0504D theme 5)
FILLS_T = [
    C("t_acc1", fill_theme=(4, 0.0)),
    C("rgb_acc1", fill="FF4F81BD"),
    C("t_acc1_40", fill_theme=(4, 0.3999755851924192)),
    C("rgb_acc1_40", fill="FF95B3D7"),
    C("idx_red", fill_indexed=10),
    C("rgb_red", fill="FFFF0000"),
    C("none"),
]
FONTS_T = [
    C("t_acc2", font_theme=(5, 0.0)),
    C("rgb_acc2", font="FFC0504D"),
    C("t_dk1", font_theme=(1, 0.0)),
    C("black", font="FF000000"),
    C("idx_red", font_indexed=10),
    C("rgb_red", font="FFFF0000"),
    C("nocolor", font_none=True),
    C("idx_64", font_indexed=64),
]

ORDER = [C("e"), C(9), C("é"), C("10"), C("a"), C("C"), C(10), C("b"), C("9"), C("z")]

DYNAMIC = [
    "today",
    "yesterday",
    "tomorrow",
    "thisWeek",
    "lastWeek",
    "nextWeek",
    "thisMonth",
    "lastMonth",
    "nextMonth",
    "thisQuarter",
    "lastQuarter",
    "nextQuarter",
    "thisYear",
    "lastYear",
    "nextYear",
    "yearToDate",
    "Q1",
    "Q4",
    "M2",
    "M12",
]

CASES: list[dict[str, Any]] = []


def case(name: str, group: str, cells: Any, fc: dict[str, Any], **extra: Any) -> None:
    """A reapply case: its sheet's cells (or ``"DYN"``) and the criterion on column B.

    ``fc`` is one of ``{"values": [...], "blank": bool, "dates": [(grouping, y, m, d)]}``,
    ``{"custom": [(op, val), ...], "and": bool}``, ``{"top10": {"top", "percent", "val"}}``,
    ``{"dynamic": type}``, ``{"color": {"rgb", "cell", "dxf"}}`` (``dxf``: ``"both"`` the color
    in both fill slots, the default for cell color; ``"excel"`` fg the color and bg white, the
    default for font color; ``"empty"`` no fill; ``"theme"``/``"indexed"`` the fill as a theme
    or indexed color), ``{"icon": {"set", "id"}}``.
    """
    CASES.append(dict(name=name, group=group, cells=cells, fc=fc, **extra))


case("v_text", "values", TEXTS, {"values": ["apple"]})
case("v_numfmt", "values", NUMS_FMT, {"values": ["1,234.50", "50%", "3", "5", "007"]})
case(
    "v_blank",
    "values",
    [C("x"), C(None), C(fx='=""'), C(" "), C(0), C("y")],
    {"values": ["x"], "blank": True},
)
case(
    "v_err_bool",
    "values",
    [C("#N/A", err=True), C("#DIV/0!", err=True), C(True), C(False), C("true"), C("n/a")],
    {"values": ["#N/A", "TRUE"]},
)
case("v_wild", "values", TEXTS, {"values": ["a*", "?pple"]})
case(
    "v_dates",
    "values",
    DATES,
    {"values": [], "dates": [("month", 2025, 3, None), ("year", 2026, None, None)]},
)
case("v_dates_day", "values", DATES, {"values": [], "dates": [("day", 2025, 4, 1)]})
case("v_date_text", "values", DATES, {"values": ["3/5/2025", "2025-03-05", "45721"]})
case(
    "v_merged",
    "values",
    [C("apple"), C(None), C("banana"), C("apple"), C("x")],
    {"values": ["apple"]},
    merges=["B2:B3"],
)
case(
    "v_hidden",
    "values",
    [C("apple", hide=True), C("banana"), C("apple"), C("banana", hide=True), C("x")],
    {"values": ["apple"]},
)

case("c_eq", "custom", TEXTS, {"custom": [("equal", "apple")]})
case("c_begins", "custom", TEXTS, {"custom": [("equal", "app*")]})
case("c_contains", "custom", TEXTS, {"custom": [("equal", "*app*")]})
case("c_q", "custom", TEXTS, {"custom": [("equal", "?pple")]})
case("c_tilde_star", "custom", TEXTS, {"custom": [("equal", "~*x")]})
case("c_tilde_q", "custom", TEXTS, {"custom": [("equal", "x~?y")]})
case("c_notcontains", "custom", [*TEXTS, C("#N/A", err=True)], {"custom": [("notEqual", "*app*")]})
case("c_ends", "custom", TEXTS, {"custom": [("equal", "*le")]})
case("c_space", "custom", TEXTS, {"custom": [("equal", " apple")]})
case("c_eq5", "custom", NUMS_FMT, {"custom": [("equal", "5")]})
case("c_eq_fmt", "custom", NUMS_FMT, {"custom": [("equal", "1,234.50")]})
case("c_gt10", "custom", MIXED, {"custom": [("greaterThan", "10")]})
case("c_gtm", "custom", MIXED, {"custom": [("greaterThan", "m")]})
case("c_ne_x", "custom", MIXED, {"custom": [("notEqual", "abc")]})
case(
    "c_and",
    "custom",
    [C(4.99), C(5), C(7), C(9.99), C(10), C("7"), C(None)],
    {"custom": [("greaterThanOrEqual", "5"), ("lessThan", "10")], "and": True},
)
case("c_or", "custom", TEXTS, {"custom": [("equal", "apple"), ("equal", "banana")], "and": False})
case("c_date_ge", "custom", DATES, {"custom": [("greaterThanOrEqual", "45717")]})
case(
    "c_merged",
    "custom",
    [C("apple"), C(None), C("banana"), C("apple"), C("x")],
    {"custom": [("equal", "a*")]},
    merges=["B2:B3"],
)

case("t_top3", "top", TOPDATA, {"top10": {"top": True, "percent": False, "val": 3}})
case("t_bot2", "top", TOPDATA, {"top10": {"top": False, "percent": False, "val": 2}})
case("t_pct25", "top", TENS, {"top10": {"top": True, "percent": True, "val": 25}})
case("t_pct5", "top", TENS, {"top10": {"top": True, "percent": True, "val": 5}})
case("t_pct15_bot", "top", TENS, {"top10": {"top": False, "percent": True, "val": 15}})
case(
    "t_top3_hidden",
    "top",
    [C(5), C(9, hide=True), C(7), C(3), C(8), C(2)],
    {"top10": {"top": True, "percent": False, "val": 3}},
)
case("t_top2_dates", "top", DATES, {"top10": {"top": True, "percent": False, "val": 2}})

case("a_above", "average", AVG, {"dynamic": "aboveAverage"})
case("a_below", "average", AVG, {"dynamic": "belowAverage"})
case("a_equal", "average", [C(2), C(4), C(6), C("x")], {"dynamic": "aboveAverage"})

for _type in DYNAMIC:
    case(f"d_{_type}", "dynamic", "DYN", {"dynamic": _type})

case("k_cell", "color", COLORS, {"color": {"rgb": "FFFF0000", "cell": True}}, cf="fill")
case(
    "k_font",
    "color",
    COLORS,
    {"color": {"rgb": "FFFF0000", "cell": False, "dxf": "font"}},
    cf="font",
)
case("i_arrow0", "color", ICONS, {"icon": {"set": "3Arrows", "id": 0}}, cf="icon")
case("i_arrow2", "color", ICONS, {"icon": {"set": "3Arrows", "id": 2}}, cf="icon")

case(
    "m_two",
    "multi",
    [C(v) for v in (5, 9, 9, 7, 3, 1, 8, 2)],
    {"top10": {"top": True, "percent": False, "val": 3}},
    colc=["a", "b", "a", "a", "b", "a", "a", "a"],
    fc_c={"values": ["a"]},
)

case("h_trim_values", "held", TRIM, {"values": ["pear"]})
case("h_trim_blank", "held", TRIM, {"values": [], "blank": True})
case("h_trim_wild", "held", TRIM, {"custom": [("equal", "p*r")]})
case(
    "h_wild_num",
    "held",
    [C(123), C(1.5, "0.00"), C("1x"), C(21), C(0.1, "0%"), C(1, "$0"), C(None)],
    {"custom": [("equal", "1*")]},
)
case("h_ne_num", "held", NE5, {"custom": [("notEqual", "5")]})
case(
    "h_gt_text",
    "held",
    [C(" zebra"), C("Zebra"), C("apple"), C("  n"), C(5)],
    {"custom": [("greaterThan", "m")]},
)
case("h_eq_date", "held", EQ_DATE, {"custom": [("equal", "3/5/2025")]})
case(
    "h_values_num",
    "held",
    [C(1234.5), C(1234.5, "#,##0.00"), C("1234.5"), C(1234.50001, "0.0")],
    {"values": ["1234.5"]},
)
case(
    "h_values_err",
    "held",
    [C("#DIV/0!", err=True), C("#N/A", err=True), C("#div/0!")],
    {"values": ["#DIV/0!"]},
)
case(
    "h_top_err",
    "held",
    [C(1), C(2), C(3), C("#DIV/0!", err=True), C("x")],
    {"top10": {"top": True, "percent": False, "val": 2}},
)
case(
    "h_top_text",
    "held",
    [C(1), C(2), C(3), C("x"), C(True), C(None), C("9")],
    {"top10": {"top": True, "percent": False, "val": 2}},
)
case("h_avg_err", "held", [C(1), C(2), C(9), C("#N/A", err=True)], {"dynamic": "aboveAverage"})
case("h_dyn_fmt", "held", DYNF, {"dynamic": "thisYear"})
case("h_font_red", "held", FONTS_H, {"color": {"rgb": "FFFF0000", "cell": False, "dxf": "font"}})
case("h_font_blue", "held", FONTS_H, {"color": {"rgb": "FF0000FF", "cell": False, "dxf": "font"}})
case("h_icon_none", "held", ICONS, {"icon": {"set": "3Arrows", "id": None}}, cf="icon")
case(
    "h_merged3",
    "held",
    [C(5), C(None), C(None), C(7), C(0)],
    {"custom": [("greaterThan", "0")]},
    merges=["B2:B4"],
)
case(
    "h_or_mixed",
    "held",
    [C("apple"), C(5, "0.00"), C(5), C("kiwi"), C(None)],
    {"custom": [("equal", "5.00"), ("equal", "k*")], "and": False},
)

case("g_wild_end5", "held3", NUMW, {"custom": [("equal", "*5")]})
case("g_ne_wild", "held3", NUMW, {"custom": [("notEqual", "1*")]})
case("g_ne_blank", "held3", [*BLANKS, C("#N/A", err=True)], {"custom": [("notEqual", " ")]})
case(
    "g_ne_500",
    "held3",
    [C(5, "0.00"), C(5), C("5.00"), C(6), C(None)],
    {"custom": [("notEqual", "5.00")]},
)
case(
    "g_ne_text",
    "held3",
    [C("Apple"), C(" apple "), C("apples"), C(None), C(3)],
    {"custom": [("notEqual", "apple")]},
)
case(
    "g_avg_err_below",
    "held3",
    [C(-3), C(2), C(-0.5), C("#N/A", err=True), C(0)],
    {"dynamic": "belowAverage"},
)
case(
    "g_avg_err_above",
    "held3",
    [C(-3), C(2), C(0), C("#DIV/0!", err=True), C("x")],
    {"dynamic": "aboveAverage"},
)
case(
    "g_font_red",
    "held3",
    FONTS_G,
    {"color": {"rgb": "FFFF0000", "cell": False, "dxf": "excel"}},
    cf="font3",
)
case(
    "g_font_auto",
    "held3",
    FONTS_G,
    {"color": {"rgb": None, "cell": False, "dxf": "empty"}},
    cf="font3",
)
case(
    "g_cell_red_excel",
    "held3",
    CELLS_G,
    {"color": {"rgb": "FFFF0000", "cell": True, "dxf": "excel"}},
)
case("g_cell_nofill", "held3", CELLS_G, {"color": {"rgb": None, "cell": True, "dxf": "empty"}})
case(
    "g_gt_datestr",
    "held3",
    [C(D(2025, 2, 28), "yyyy-mm-dd"), C(D(2025, 3, 2), "m/d/yyyy"), C("3/9/2025"), C(45717)],
    {"custom": [("greaterThan", "3/1/2025")]},
)
case(
    "g_accent",
    "held3",
    [C("éclair"), C("ÉCLAIR"), C("eclair"), C("Éclair ")],
    {"values": ["éclair"]},
)
case(
    "g_top_bot_ties",
    "held3",
    [C(4), C(1), C(1), C(1), C(7), C("z")],
    {"top10": {"top": False, "percent": False, "val": 2}},
)

case("kt_cell_acc1", "theme", FILLS_T, {"color": {"rgb": "FF4F81BD", "cell": True}})
case("kt_cell_acc1_40", "theme", FILLS_T, {"color": {"rgb": "FF95B3D7", "cell": True}})
case("kt_cell_red", "theme", FILLS_T, {"color": {"rgb": "FFFF0000", "cell": True}})
case(
    "kt_cell_dxf_theme",
    "theme",
    FILLS_T,
    {"color": {"rgb": None, "cell": True, "dxf": "theme", "theme": 4}},
)
case(
    "kt_cell_dxf_indexed",
    "theme",
    FILLS_T,
    {"color": {"rgb": None, "cell": True, "dxf": "indexed", "indexed": 10}},
)
case("kt_font_acc2", "theme", FONTS_T, {"color": {"rgb": "FFC0504D", "cell": False}})
case("kt_font_red", "theme", FONTS_T, {"color": {"rgb": "FFFF0000", "cell": False}})
case("kt_font_black", "theme", FONTS_T, {"color": {"rgb": "FF000000", "cell": False}})
case("kt_font_auto", "theme", FONTS_T, {"color": {"rgb": None, "cell": False, "dxf": "empty"}})
case(
    "kt_font_dxf_theme",
    "theme",
    FONTS_T,
    {"color": {"rgb": None, "cell": False, "dxf": "theme", "theme": 5}},
)

GROUPS = [
    "values",
    "custom",
    "top",
    "average",
    "dynamic",
    "color",
    "multi",
    "held",
    "held3",
    "theme",
]

# object-model cases: (name, cells, the job's autofilter fields, AppleScript's arguments or None)
OM_CASES: list[tuple[str, Any, dict[str, Any], str | None]] = [
    (
        "o_values_fmt",
        NUMS_FMT,
        {"operator": "values", "values": ["1,234.50", "3.0"]},
        'criteria1 {"1,234.50", "3.0"} operator filter by value',
    ),
    ("o_begins", TEXTS, {"criteria1": "=app*"}, 'criteria1 "=app*"'),
    ("o_eq5", NUMS_FMT, {"criteria1": "=5"}, 'criteria1 "=5"'),
    ("o_gt10", MIXED, {"criteria1": ">10"}, 'criteria1 ">10"'),
    ("o_top3", TOPDATA, {"operator": "top10_items", "criteria1": 3}, None),
    ("o_pct25", TENS, {"operator": "top10_percent", "criteria1": 25}, None),
    ("o_above", AVG, {"operator": "dynamic", "dynamic": "above_average"}, None),
    ("o_today", "DYN", {"operator": "dynamic", "dynamic": "today"}, None),
    ("o_lastmonth", "DYN", {"operator": "dynamic", "dynamic": "last_month"}, None),
    ("o_blank", BLANKS, {"criteria1": "="}, 'criteria1 "="'),
    ("o_nonblank", BLANKS, {"criteria1": "<>"}, 'criteria1 "<>"'),
    ("o_cellcolor", COLORS, {"operator": "cell_color", "color": 255}, None),
    (
        "o_fontcolor",
        [
            C("red", font="FFFF0000"),
            C("blue", font="FF0000FF"),
            C("auto"),
            C("black", font="FF000000"),
        ],
        {"operator": "font_color", "color": 255},
        None,
    ),
    ("o_top_noerr", TENS, {"operator": "top10_items", "criteria1": 3}, None),
    ("o_ne5", NE5, {"criteria1": "<>5"}, 'criteria1 "<>5"'),
    ("o_eq_date", EQ_DATE, {"criteria1": "=3/5/2025"}, 'criteria1 "=3/5/2025"'),
    (
        "o_values_order",
        ORDER,
        {"operator": "values", "values": ["b", "C", "a", "10", "9", "é", "e"]},
        'criteria1 {"b", "C", "a", "10", "9", "é", "e"} operator filter by value',
    ),
    ("o_cell_acc1", FILLS_T, {"operator": "cell_color", "color": 0xBD814F}, None),
    ("o_font_acc2", FONTS_T, {"operator": "font_color", "color": 0x4D50C0}, None),
]


def dyn_cells(today: dt.date) -> list[Cell]:
    """Every day from 400 days before ``today`` to 400 after (date format), times on the days
    around it, a General serial, a text date, a blank and ``=TODAY()``."""
    cells = [C(today + dt.timedelta(days=k), "yyyy-mm-dd") for k in range(-400, 401)]
    for k in (-1, 0, 1):
        for h, m in ((0, 1), (12, 0), (23, 59)):
            when = dt.datetime.combine(today + dt.timedelta(days=k), dt.time(h, m))
            cells.append(C(when, "yyyy-mm-dd hh:mm"))
    serial = (today - D(1899, 12, 30)).days
    cells += [
        C(serial),
        C(serial + 0.5),
        C(today.isoformat()),
        C(None),
        C(fx="=TODAY()", f="yyyy-mm-dd"),
    ]
    return cells


def cells_of(cells: Any, today: dt.date) -> list[Cell]:
    return dyn_cells(today) if cells == "DYN" else list(cells)


def _color(
    rgb: str | None = None, theme: tuple[int, float] | None = None, indexed: int | None = None
) -> Any:
    from openpyxl.styles.colors import Color

    if theme is not None:
        return Color(theme=theme[0], tint=theme[1])
    if indexed is not None:
        return Color(indexed=indexed)
    return Color(rgb=rgb)


def filter_column(col_id: int, fc: dict[str, Any], wb: Any) -> Any:
    """openpyxl's ``FilterColumn`` for the criterion ``fc``, a color's dxf added to ``wb``."""
    from openpyxl.styles import Font, PatternFill
    from openpyxl.styles.differential import DifferentialStyle
    from openpyxl.worksheet.filters import (
        ColorFilter,
        CustomFilter,
        CustomFilters,
        DateGroupItem,
        DynamicFilter,
        FilterColumn,
        Filters,
        IconFilter,
        Top10,
    )

    if "values" in fc:
        groups = [
            DateGroupItem(dateTimeGrouping=g, year=y, month=m, day=d)
            for g, y, m, d in fc.get("dates", ())
        ]
        return FilterColumn(
            colId=col_id,
            filters=Filters(
                filter=list(fc["values"]), blank=fc.get("blank") or None, dateGroupItem=groups
            ),
        )
    if "custom" in fc:
        return FilterColumn(
            colId=col_id,
            customFilters=CustomFilters(
                _and=fc.get("and") or None,
                customFilter=[CustomFilter(operator=op, val=v) for op, v in fc["custom"]],
            ),
        )
    if "top10" in fc:
        t = fc["top10"]
        return FilterColumn(
            colId=col_id, top10=Top10(top=t["top"], percent=t["percent"], val=t["val"])
        )
    if "dynamic" in fc:
        return FilterColumn(colId=col_id, dynamicFilter=DynamicFilter(type=fc["dynamic"]))
    if "color" in fc:
        c = fc["color"]
        form = c.get("dxf") or ("both" if c["cell"] else "excel")
        if form == "both":
            dxf = DifferentialStyle(fill=PatternFill("solid", fgColor=c["rgb"], bgColor=c["rgb"]))
        elif form == "excel":  # as Excel's object model writes both kinds: fg the color, bg white
            dxf = DifferentialStyle(fill=PatternFill("solid", fgColor=c["rgb"], bgColor="FFFFFFFF"))
        elif form == "empty":
            dxf = DifferentialStyle()
        elif form == "font":  # a dxf with the color as its font's, not as a fill
            dxf = DifferentialStyle(font=Font(color=c["rgb"]))
        else:
            color = (
                _color(theme=(c["theme"], 0.0)) if form == "theme" else _color(indexed=c["indexed"])
            )
            dxf = DifferentialStyle(fill=PatternFill("solid", fgColor=color, bgColor=color))
        wb._differential_styles.append(dxf)
        dxf_id = len(wb._differential_styles.dxf) - 1
        return FilterColumn(
            colId=col_id, colorFilter=ColorFilter(dxfId=dxf_id, cellColor=c["cell"])
        )
    if "icon" in fc:
        return FilterColumn(
            colId=col_id, iconFilter=IconFilter(iconSet=fc["icon"]["set"], iconId=fc["icon"]["id"])
        )
    raise ValueError(fc)


def fill_sheet(
    ws: Any,
    cells: list[Cell],
    colc: list[str] | None = None,
    merges: Any = (),
    cf: str | None = None,
) -> int:
    """Write a case's list into ``ws``; returns its last row."""
    from openpyxl.formatting.rule import CellIsRule, IconSetRule
    from openpyxl.styles import Font, PatternFill

    ws["A1"], ws["B1"] = "Key", "Val"
    if colc:
        ws["C1"] = "Tag"
    for i, spec in enumerate(cells):
        r = i + 2
        ws.cell(r, 1, f"r{r}")
        cell = ws.cell(r, 2)
        if "fx" in spec:
            cell.value = spec["fx"]
        elif spec.get("err"):
            cell.value = spec["v"]
            cell.data_type = "e"
        else:
            cell.value = spec["v"]
            if isinstance(spec["v"], str):
                cell.data_type = "s"  # never a formula or an error by accident
        if "f" in spec:
            cell.number_format = spec["f"]
        if "fill" in spec or "fill_theme" in spec or "fill_indexed" in spec:
            color = _color(spec.get("fill"), spec.get("fill_theme"), spec.get("fill_indexed"))
            cell.fill = PatternFill("solid", fgColor=color)
        if "font" in spec or "font_theme" in spec or "font_indexed" in spec:
            color = _color(spec.get("font"), spec.get("font_theme"), spec.get("font_indexed"))
            cell.font = Font(name="Calibri", sz=11, family=2, scheme="minor", color=color)
        if spec.get("font_none"):
            cell.font = Font(name="Calibri", sz=11, family=2, scheme="minor")
        if spec.get("hide"):
            ws.row_dimensions[r].hidden = True
        if colc:
            ws.cell(r, 3, colc[i])
    last = len(cells) + 1
    for m in merges:
        ws.merge_cells(m)
    if cf:
        where = " ".join(f"B{i + 2}" for i, s in enumerate(cells) if s.get("cf"))
        red = PatternFill("solid", fgColor="FFFF0000", bgColor="FFFF0000")
        if cf == "fill":
            ws.conditional_formatting.add(
                where, CellIsRule(operator="equal", formula=['"cf"'], fill=red)
            )
        elif cf in ("font", "font3"):
            text = '"cffont"' if cf == "font" else '"cfred"'
            ws.conditional_formatting.add(
                where, CellIsRule(operator="equal", formula=[text], font=Font(color="FFFF0000"))
            )
        elif cf == "icon":
            ws.conditional_formatting.add(
                f"B2:B{last}", IconSetRule("3Arrows", "percent", [0, 33, 67])
            )
    return last


def build_group(group: str, path: Path, today: dt.date) -> list[str]:
    """The reapply workbook of ``group``: one sheet per case, its record written, no row hidden
    by it."""
    from openpyxl import Workbook

    wb = Workbook()
    wb.remove(wb.active)
    names = []
    for c in CASES:
        if c["group"] != group:
            continue
        ws = wb.create_sheet(c["name"])
        last = fill_sheet(
            ws, cells_of(c["cells"], today), c.get("colc"), c.get("merges", ()), c.get("cf")
        )
        ws.auto_filter.ref = f"A1:{'C' if c.get('colc') else 'B'}{last}"
        ws.auto_filter.filterColumn.append(filter_column(1, c["fc"], wb))
        if "fc_c" in c:
            ws.auto_filter.filterColumn.append(filter_column(2, c["fc_c"], wb))
        names.append(c["name"])
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)
    return names


def build_om(path: Path, today: dt.date, mac: bool = False) -> list[str]:
    """The object model's workbook: plain lists, no filter."""
    from openpyxl import Workbook

    wb = Workbook()
    wb.remove(wb.active)
    names = []
    for name, cells, _, script in OM_CASES:
        if mac and script is None:
            continue
        cf = "fill" if name == "o_cellcolor" else None
        fill_sheet(wb.create_sheet(name), cells_of(cells, today), cf=cf)
        names.append(name)
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)
    return names


def _reapply_keys(names: list[str]) -> list[Any]:
    keys: list[Any] = []
    for i, _ in enumerate(names):
        if i:
            keys.append({"chord": ["ctrl", "page_down"]})
        keys += [{"chord": ["ctrl", "alt", "l"]}, {"wait": 0.3}]
    return keys


def job(root: Path, stamp: str) -> Path:
    """The Windows job's folder: its workbooks built today and its manifest."""
    job_id = f"xlcraft-{stamp}-autofilter-match"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    today = dt.date.today()
    workbooks: list[dict[str, Any]] = []
    for group in GROUPS:
        name = f"af_{group}.xlsx"
        names = build_group(group, out / "files" / name, today)
        workbooks.append(
            {
                "file": name,
                "steps": [
                    {"op": "open"},
                    {
                        "op": "press_keys",
                        "id": f"reapply_{group}",
                        "sheet": names[0],
                        "select": "A1",
                        "keys": _reapply_keys(names),
                    },
                    {"op": "save_as", "name": f"af_{group}.win.xlsx", "format": "xlsx"},
                    {"op": "close", "save": False},
                ],
            }
        )
    build_om(out / "files" / "af_om.xlsx", today)
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for name, cells, fields, _ in OM_CASES:
        last = len(cells_of(cells, today)) + 1
        steps.append(
            {"op": "autofilter", "id": name, "range": f"'{name}'!A1:B{last}", "field": 2, **fields}
        )
    steps += [
        {"op": "save_as", "name": "af_om.win.xlsx", "format": "xlsx"},
        {"op": "close", "save": False},
    ]
    workbooks.append({"file": "af_om.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft autofilter: which rows each criterion hides and the record Excel saves "
        f"(filters reapplied by Ctrl+Alt+L, criteria applied by the object model; built {today})",
        "requires": {"edition": "Microsoft 365"},
        "limits": {"job_seconds": 1800, "step_seconds": 300},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def filters(path: Path) -> dict[str, list[str]]:
    """Each sheet's ``autoFilter`` (its uid left out), a color filter's dxf, its hidden rows."""
    with zipfile.ZipFile(path) as z:
        parts = {
            n: z.read(n).decode("utf-8", "replace")
            for n in z.namelist()
            if n.endswith((".xml", ".rels"))
        }
    book = parts["xl/workbook.xml"]
    rels = {}
    for rel in re.findall(r"<Relationship\b[^>]*>", parts["xl/_rels/workbook.xml.rels"]):
        rid, target = re.search(r'\bId="([^"]+)"', rel), re.search(r'\bTarget="([^"]+)"', rel)
        if rid and target:
            rels[rid[1]] = target[1]
    found = re.search(r"<dxfs\b.*?</dxfs>", parts["xl/styles.xml"], re.S)
    dxfs = re.findall(r"<dxf\b[^>]*/>|<dxf>.*?</dxf>", found[0], re.S) if found else []
    out: dict[str, list[str]] = {}
    for name, rid in re.findall(r'<sheet\b[^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', book):
        xml = parts["xl/" + rels[rid].removeprefix("/xl/")]
        element = re.search(r"<autoFilter\b[^>]*/>|<autoFilter\b.*?</autoFilter>", xml, re.S)
        text = re.sub(r">\s+<", "><", element[0]) if element else "-"
        text = re.sub(r' xr:uid="[^"]*"', "", text)
        lines = [f"autoFilter\t{text}"]
        for dxf_id in re.findall(r'<colorFilter\b[^>]*\bdxfId="(\d+)"', text):
            dxf = dxfs[int(dxf_id)] if int(dxf_id) < len(dxfs) else "?"
            lines.append("dxf\t" + re.sub(r">\s+<", "><", dxf))
        hidden = re.findall(r'<row r="(\d+)"[^>]*\bhidden="1"', xml)
        lines.append(f"hidden\t{','.join(hidden) or '-'}")
        out[name] = lines
    return out


def _lines(saved: Path, statuses: dict[str, str]) -> list[str]:
    lines = []
    for name, found in filters(saved).items():
        lines.append(f"{name}\tstatus\t{statuses.get(name, 'absent')}")
        lines += [f"{name}\t{line}" for line in found]
    return lines


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    built = re.search(r"xlcraft-(\d{4})(\d\d)(\d\d)-", result["job_id"])
    lines = [
        f"# capture/autofilter_match.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}; workbooks built "
        f"{'-'.join(built.groups()) if built else '?'}"
    ]
    statuses: dict[str, str] = {}
    for workbook in result["workbooks"]:
        for step in workbook["steps"]:
            sid = step.get("id") or ""
            if sid.startswith("reapply_"):
                group = sid.removeprefix("reapply_")
                for c in CASES:
                    if c["group"] == group:
                        statuses[c["name"]] = str(step.get("status"))
            elif sid:
                statuses[sid] = str(step.get("status"))
    for group in [*GROUPS, "om"]:
        saved = results / "artifacts" / f"af_{group}.win.xlsx"
        lines += _lines(saved, statuses) if saved.exists() else [f"{group}\tstatus\tno workbook"]
    target = ROOT / "tests" / "captures" / "windows" / "autofilter_match.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Reapply every group's filters and apply the object model's cases in Excel for Mac; the
    saved copies and a log go into ``capture/build``."""
    import shutil
    import subprocess

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    today = dt.date.today()
    log: dict[str, Any] = {"excel": excel_version(), "built": today.isoformat(), "steps": {}}

    def tell(label: str, *lines: str) -> None:
        script = 'tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell"
        try:
            r = osascript(script)
            log["steps"][label] = f"{r.returncode} {r.stderr.strip()[:160]}".strip()
        except subprocess.TimeoutExpired:
            log["steps"][label] = "timeout"

    def run(label: str, src: Path, names: list[str], step: Any) -> None:
        dst = CONTAINER / f"af_{label}.mac.xlsx"
        dst.unlink(missing_ok=True)
        tell(
            f"open_{label}",
            "activate",
            "set display alerts to false",
            f'open workbook workbook file name "{src}" update links do not update links',
        )
        book = f'workbook "{src.name}"'
        for name in names:
            tell(name, step(f'worksheet "{name}" of {book}', name))
        tell(
            f"save_{label}",
            "set display alerts to false",
            f'save workbook as {book} filename "{dst}" file format workbook normal file format',
            f'close workbook "{dst.name}" saving no',
        )
        if dst.exists():
            shutil.copy(dst, BUILD / dst.name)

    for group in GROUPS:
        src = CONTAINER / f"af_{group}.xlsx"
        src.unlink(missing_ok=True)
        names = build_group(group, src, today)
        run(group, src, names, lambda ws, _: f"apply filter (autofilter object of {ws})")
    src = CONTAINER / "af_om.xlsx"
    src.unlink(missing_ok=True)
    names = build_om(src, today, mac=True)
    om = {name: (len(cells_of(cells, today)) + 1, script) for name, cells, _, script in OM_CASES}
    run(
        "om",
        src,
        names,
        lambda ws, name: (
            f'autofilter range (range "A1:B{om[name][0]}" of {ws}) field 2 {om[name][1]}'
        ),
    )
    tell("display_alerts", "set display alerts to true")
    (BUILD / "autofilter_match_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    failed = {k: v for k, v in log["steps"].items() if not v.startswith("0")}
    print(json.dumps(failed, indent=1) if failed else "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "autofilter_match_mac.json").read_text(encoding="utf-8"))
    failed = [k for k, v in log["steps"].items() if not v.startswith("0")]
    lines = [
        f"# capture/autofilter_match.py mac; Excel for Mac {log['excel']}, AppleScript's "
        f"apply filter and autofilter range; workbooks built {log['built']}; "
        f"{len(failed)} steps failed"
    ]
    statuses = {k: ("ok" if v.startswith("0") else "error " + v) for k, v in log["steps"].items()}
    for group in [*GROUPS, "om"]:
        saved = build / f"af_{group}.mac.xlsx"
        lines += _lines(saved, statuses) if saved.exists() else [f"{group}\tstatus\tno workbook"]
    target = ROOT / "tests" / "captures" / "autofilter_match_mac.tsv"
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
