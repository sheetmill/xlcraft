"""AutoFilter: the rows each criterion hides and the record written, against Excel's.

Each case of capture ``autofilter_match`` (both platforms) is rebuilt as a plain list, filtered
through xlcraft with the criterion the case's record holds, and saved: its hidden rows and its
``<autoFilter>`` are compared with what Excel saved.
"""

from __future__ import annotations

import ast
import datetime as dt
import io
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest
import xlio
import xlio.edit
from capture import autofilter_match as am

import xlcraft
from xlcraft import filters

HERE = Path(__file__).parent / "captures"
NOW = dt.datetime(2026, 12, 8, 12, 0)  # the day the captures' workbooks were built
CAMEL = {
    "equal": "equal", "notEqual": "not_equal", "greaterThan": "greater_than",
    "greaterThanOrEqual": "greater_than_or_equal", "lessThan": "less_than",
    "lessThanOrEqual": "less_than_or_equal",
}  # fmt: skip
MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august",
          "september", "october", "november", "december"]  # fmt: skip
# the record's own form is the question, not a criterion's: Excel's object-model cell-color
# form (fg the color, bg white), a font-only dxf, a theme or indexed color in the dxf
RECORD_FORMS = {"g_cell_red_excel", "k_font", "h_font_red", "h_font_blue", "kt_cell_dxf_theme",
                "kt_cell_dxf_indexed", "kt_font_dxf_theme"}  # fmt: skip
TOP_ERROR = {"t_top3", "t_bot2", "h_top_err"}  # refused: filter.error_column (F2)
ICONS = {"i_arrow0", "i_arrow2", "h_icon_none"}  # refused: filter.icon


def _load(path: Path) -> dict[str, dict[str, str]]:
    out: dict[str, dict[str, str]] = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith("#"):
            continue
        name, key, value = line.split("\t", 2)
        out.setdefault(name, {})[key] = value
    return out


CAPTURED = {
    "windows": _load(HERE / "windows" / "autofilter_match.tsv"),
    "mac": _load(HERE / "autofilter_match_mac.tsv"),
}


def criterion(fc: dict[str, Any]) -> filters.Criterion:
    """The criterion whose record is ``fc`` (the capture's case form)."""
    if "values" in fc:
        dates = [filters.DateGroup(y, m, d) for _, y, m, d in fc.get("dates", ())]
        return filters.Values(fc["values"], blanks=bool(fc.get("blank")), dates=dates)
    if "custom" in fc:
        (op, value), *rest = fc["custom"]
        op2, value2 = rest[0] if rest else (None, None)
        return filters.Compare(
            CAMEL[op], value, op2=CAMEL[op2] if op2 else None, value2=value2,  # type: ignore[arg-type]
            join="and" if fc.get("and") else "or",
        )  # fmt: skip
    if "top10" in fc:
        t = fc["top10"]
        return filters.Top(t["val"], percent=t["percent"], bottom=not t["top"])
    if "dynamic" in fc:
        kind = fc["dynamic"]
        if kind == "aboveAverage":
            return filters.AboveAverage()
        if kind == "belowAverage":
            return filters.BelowAverage()
        if kind[0] == "M":
            return filters.DateDynamic(MONTHS[int(kind[1:]) - 1])  # type: ignore[arg-type]
        snake = re.sub(r"([A-Z])", lambda m: "_" + m[1].lower(), kind).lstrip("_")
        return filters.DateDynamic(snake)  # type: ignore[arg-type]
    if "color" in fc:
        c = fc["color"]
        color = "#" + c["rgb"][2:] if c["rgb"] else None
        return filters.CellColor(color) if c["cell"] else filters.FontColor(color)
    if "icon" in fc:
        return filters.Icon(fc["icon"]["set"], fc["icon"]["id"])
    raise ValueError(fc)


OM = {
    "o_values_fmt": filters.Values(["1,234.50", "3.0"]),
    "o_begins": filters.Compare("begins_with", "app"),
    "o_eq5": filters.Compare("equal", "5"),
    "o_gt10": filters.Compare("greater_than", "10"),
    "o_top3": filters.Top(3),
    "o_pct25": filters.Top(25, percent=True),
    "o_above": filters.AboveAverage(),
    "o_today": filters.DateDynamic("today"),
    "o_lastmonth": filters.DateDynamic("last_month"),
    "o_blank": filters.Compare("equal", ""),
    "o_nonblank": filters.Compare("not_equal", ""),
    "o_cellcolor": filters.CellColor("#FF0000"),
    "o_fontcolor": filters.FontColor("#FF0000"),
    "o_top_noerr": filters.Top(3),
    "o_ne5": filters.Compare("not_equal", "5"),
    "o_eq_date": filters.Compare("equal", "3/5/2025"),
    "o_values_order": filters.Values(["b", "C", "a", "10", "9", "é", "e"]),
    "o_cell_acc1": filters.CellColor("#4F81BD"),
    "o_font_acc2": filters.FontColor("#C0504D"),
}


def _base(cells: Any, colc: Any = None, merges: Any = (), cf: str | None = None) -> bytes:
    from openpyxl import Workbook

    wb = Workbook()
    am.fill_sheet(wb.active, am.cells_of(cells, NOW.date()), colc, merges, cf)
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def _filtered(
    base: bytes, last: int, platform: str, columns: list[tuple[str, Any]], out: Path
) -> Path:
    right = "C" if len(columns) > 1 else "B"
    with xlcraft.open(io.BytesIO(base), platform=platform, now=NOW) as book:
        sheet = book.sheets[0]
        sheet.add_autofilter(f"A1:{right}{last}")
        for column, c in columns:
            sheet.filter_column(column, c)
        book.save(out)
    return out


def _saved(out: Path) -> dict[str, str]:
    with zipfile.ZipFile(out) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    found = re.search(r"<autoFilter\b[^>]*/>|<autoFilter\b.*?</autoFilter>", xml, re.S)
    hidden = re.findall(r'<row r="(\d+)"[^>]*\bhidden="1"', xml)
    dxf = [line.split("\t", 1)[1] for line in next(iter(am.filters(out).values()))
           if line.startswith("dxf\t")]  # fmt: skip
    saved = {"autoFilter": found[0] if found else "-", "hidden": ",".join(hidden) or "-"}
    return saved | ({"dxf": dxf[0]} if dxf else {})


# Excel's own cell-color record has a white background; xlcraft's names the color twice (F1)
F1 = {"o_cellcolor", "o_cell_acc1"}


def _same_dxf(saved: dict[str, str], excel: dict[str, str], name: str) -> None:
    if "dxf" in excel and name not in F1:
        assert saved.get("dxf") == excel["dxf"]


def _record(text: str, *, as_written: bool = False) -> str:
    """A record compared: no uid, no dxf index, numbers as numbers.

    ``as_written``: a record Excel reapplied keeps its values in the order the file wrote them,
    where a criterion set in Excel sorts them (case ``o_values_order``): compared sorted.
    """
    text = re.sub(r' xr:uid="[^"]*"| dxfId="\d+"', "", text)
    text = re.sub(r'\b(val|filterVal|maxVal)="(-?\d+(?:\.\d+)?(?:E-?\d+)?)"',
                  lambda m: f'{m[1]}="{float(m[2])!r}"', text)  # fmt: skip
    if as_written:
        runs = r"(?:<filter val=\"[^\"]*\"/>)+"
        text = re.sub(runs, lambda m: "".join(sorted(re.findall(r"<filter [^>]*/>", m[0]))), text)
    return text


REAPPLY = [c for c in am.CASES if c["name"] not in RECORD_FORMS]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", REAPPLY, ids=[c["name"] for c in REAPPLY])
def test_reapply_cases(case: dict[str, Any], platform: str, tmp_path: Path) -> None:
    excel = CAPTURED[platform][case["name"]]
    assert excel["status"] == "ok"
    cells = am.cells_of(case["cells"], NOW.date())
    base = _base(case["cells"], case.get("colc"), case.get("merges", ()), case.get("cf"))
    columns = [("B", criterion(case["fc"]))]
    if "fc_c" in case:
        columns.append(("C", criterion(case["fc_c"])))
    if case["name"] in TOP_ERROR or case["name"] in ICONS:
        code = "filter.error_column" if case["name"] in TOP_ERROR else "filter.icon"
        with pytest.raises(xlcraft.UnsupportedError) as raised:
            _filtered(base, len(cells) + 1, platform, columns, tmp_path / "out.xlsx")
        assert raised.value.code == code
        return
    saved = _saved(_filtered(base, len(cells) + 1, platform, columns, tmp_path / "out.xlsx"))
    assert saved["hidden"] == excel["hidden"]
    written = _record(excel["autoFilter"], as_written=True)
    assert _record(saved["autoFilter"], as_written=True) == written
    _same_dxf(saved, excel, case["name"])


OM_CASES = [c for c in am.OM_CASES if c[0] != "o_top3"]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", OM_CASES, ids=[c[0] for c in OM_CASES])
def test_object_model_cases(case: tuple[Any, ...], platform: str, tmp_path: Path) -> None:
    name, cells, _, script = case
    if platform == "mac" and script is None:
        pytest.skip("AppleScript's autofilter range takes no such criterion")
    excel = CAPTURED[platform][name]
    c = OM[name]
    base = _base(cells, cf="fill" if name == "o_cellcolor" else None)
    last = len(am.cells_of(cells, NOW.date())) + 1
    saved = _saved(_filtered(base, last, platform, [("B", c)], tmp_path / "out.xlsx"))
    assert saved["hidden"] == excel["hidden"]
    assert _record(saved["autoFilter"]) == _record(excel["autoFilter"])
    _same_dxf(saved, excel, name)


def test_top_on_an_error_column_is_refused_as_windows_refuses_it(tmp_path: Path) -> None:
    assert CAPTURED["windows"]["o_top3"]["status"] == "refused"
    base = _base(am.TOPDATA)
    with pytest.raises(xlcraft.UnsupportedError) as raised:
        _filtered(base, len(am.TOPDATA) + 1, "windows", [("B", filters.Top(3))], tmp_path / "o")
    assert raised.value.code == "filter.error_column"


FORMS = [c for c in am.CASES if c["name"] in RECORD_FORMS]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", FORMS, ids=[c["name"] for c in FORMS])
def test_records_excel_reapplies(case: dict[str, Any], platform: str) -> None:
    """A record in a form xlcraft does not write is evaluated as Excel reapplies it."""
    from openpyxl import Workbook

    from xlcraft import _filter

    wb = Workbook()
    cells = am.cells_of(case["cells"], NOW.date())
    last = am.fill_sheet(wb.active, cells, None, case.get("merges", ()), case.get("cf"))
    wb.active.auto_filter.ref = f"A1:B{last}"
    wb.active.auto_filter.filterColumn.append(am.filter_column(1, case["fc"], wb))
    buffer = io.BytesIO()
    wb.save(buffer)
    with xlcraft.open(buffer, platform=platform, now=NOW) as book:
        sheet = book.sheets[0]
        with xlio.open(io.BytesIO(buffer.getvalue())) as read:
            record = read.sheet(0).autofilter
        assert record is not None
        ctx, _ = sheet._filter_context()
        entries = sheet._filter_entries(2, last, 2, True)
        kept = _filter.keeps(record.columns[0], entries, ctx)
    hidden = ",".join(str(r + 2) for r, k in enumerate(kept) if not k) or "-"
    assert hidden == CAPTURED[platform][case["name"]]["hidden"]


MORE = {
    "windows": _load(HERE / "windows" / "autofilter_more.tsv"),
    "mac": _load(HERE / "autofilter_more_mac.tsv"),
}


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("name", ["k_white_both", "k_red_fg_only"])
def test_color_formats_excel_reapplies(platform: str, name: str) -> None:
    """A cell-color format with white in both slots, or a foreground alone (autofilter_more)."""
    from capture import autofilter_more as more
    from openpyxl import Workbook

    from xlcraft import _filter

    case = next(c for c in more.CASES if c["name"] == name)
    wb = Workbook()
    last = am.fill_sheet(wb.active, am.cells_of(case["cells"], NOW.date()))
    wb.active.auto_filter.ref = f"A1:B{last}"
    wb.active.auto_filter.filterColumn.append(more._filter_column(1, case["fc"], wb))
    buffer = io.BytesIO()
    wb.save(buffer)
    with xlcraft.open(buffer, platform=platform, now=NOW) as book:
        sheet = book.sheets[0]
        with xlio.open(io.BytesIO(buffer.getvalue())) as read:
            record = read.sheet(0).autofilter
        assert record is not None
        ctx, _ = sheet._filter_context()
        kept = _filter.keeps(record.columns[0], sheet._filter_entries(2, last, 2, True), ctx)
    hidden = ",".join(str(r + 2) for r, k in enumerate(kept) if not k) or "-"
    assert hidden == MORE[platform][name]["hidden"]


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_date_groups_are_saved_in_excel_s_order(platform: str, tmp_path: Path) -> None:
    from capture import autofilter_more as more

    case = next(c for c in more.CASES if c["name"] == "v_dates_mixed")
    base = _base(case["cells"])
    out = _filtered(base, len(am.DATES) + 1, platform, [("B", criterion(case["fc"]))],
                    tmp_path / "out.xlsx")  # fmt: skip
    saved = _saved(out)
    excel = MORE[platform]["v_dates_mixed"]
    assert saved["hidden"] == excel["hidden"]
    assert _record(saved["autoFilter"]) == _record(excel["autoFilter"])


@pytest.mark.parametrize(
    ("name", "c"),
    [("o_white", filters.CellColor("#FFFFFF")), ("o_nofill", filters.CellColor(None)),
     ("o_autofont", filters.FontColor(None))],
)  # fmt: skip
def test_object_model_colors(name: str, c: Any, tmp_path: Path) -> None:
    """The rows Excel's own white, No Fill and Automatic filters keep (Windows' object model).

    Excel writes No Fill and Automatic with a format of their own (a ``none`` pattern, an
    ``auto`` foreground); xlcraft writes them without one, as Excel saves such a record again
    (``autofilter_match``, ``g_cell_nofill``, ``g_font_auto``): the rows are compared.
    """
    from capture import autofilter_more as more

    cells = next(cells for n, cells, _ in more.OM_CASES if n == name)
    out = _filtered(_base(cells), len(cells) + 1, "windows", [("B", c)], tmp_path / "out.xlsx")
    excel = MORE["windows"][name]
    assert _saved(out)["hidden"] == excel["hidden"]
    if name == "o_white":
        assert _record(_saved(out)["autoFilter"]) == _record(excel["autoFilter"])


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_clear_filters_shows_the_list_s_rows(platform: str, tmp_path: Path) -> None:
    from capture import autofilter_more as more

    base = tmp_path / "clear.xlsx"
    more.build_clear(base)
    out = tmp_path / "out.xlsx"
    with xlcraft.open(base, platform=platform) as book:
        book["clear"].clear_filters()
        book.save(out)
    with zipfile.ZipFile(out) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    found = re.search(r"<autoFilter\b[^>]*/>|<autoFilter\b.*?</autoFilter>", xml, re.S)
    hidden = ",".join(re.findall(r'<row r="(\d+)"[^>]*\bhidden="1"', xml)) or "-"
    excel = MORE[platform]["clear"]
    assert hidden == excel["hidden"]
    assert found is not None
    assert _record(found[0]) == _record(excel["autoFilter"])


def _codes(platform: str) -> list[tuple[str, list[Any]]]:
    path = HERE / "xlrecalc" / ("windows" if platform == "windows" else "") / "filter_codes.tsv"
    lines = [x for x in path.read_text(encoding="utf-8").splitlines() if not x.startswith("#")]
    return [(x.split("\t")[0], ast.literal_eval(x.split("\t")[1])) for x in lines]


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_equals_compares_the_text_shown_and_the_others_what_it_reads_as(
    platform: str, tmp_path: Path
) -> None:
    """xlrecalc's capture ``filter_codes``: ``5 A`` reads as a time, and is not ``5 AM``."""
    recorded = _codes(platform)
    assert len(recorded) == 28
    cells = list(dict.fromkeys(x for _, shown in recorded for x in shown))
    assert len(cells) == 23
    ops = {"=": "equal", "<>": "not_equal", ">": "greater_than", "<=": "less_than_or_equal"}
    with xlcraft.new(platform=platform, now=dt.datetime(2026, 12, 25, 9)) as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [["Code"], *([x] for x in cells)])
        sheet.add_autofilter(f"A1:A{len(cells) + 1}")
        for asked, shown in recorded:
            found = re.fullmatch(r"([=<>]+)(.*)", asked)
            assert found is not None
            sheet.filter_column("A", filters.Compare(ops[found[1]], found[2]))
            book.save(tmp_path / "kept.xlsx")
            with xlio.open(tmp_path / "kept.xlsx") as saved:
                hidden = {n for n, row in saved["Sheet1"].rows.items() if row.hidden}
            kept = [x for r, x in enumerate(cells, 2) if r not in hidden]
            assert sorted(map(repr, kept)) == sorted(map(repr, shown)), asked
