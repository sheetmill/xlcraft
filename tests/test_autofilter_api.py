"""AutoFilter's calls: turning a filter on and off, clearing it, refusals, pandas' keyword."""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path

import openpyxl
import pytest

import xlcraft
from xlcraft import filters

CAPTURES = Path(__file__).parent / "captures"
LIST = [["Name", "Qty", "Grade"], ["b", 5, "Low"], ["a", 12, "High"], ["c", 1, "Medium"],
        ["d", 8, "Low"], ["e", 3, "High"], ["f", 20, "Medium"]]  # fmt: skip


def _record(name: str) -> dict[str, str]:
    out = {}
    for line in (CAPTURES / "windows" / "autofilter_record.tsv").read_text().splitlines():
        case, key, value = [*line.split("\t", 2), "", ""][:3]
        if case == name:
            out[key] = re.sub(r' xr:uid="[^"]*"', "", value)
    return out


def _parts(path: Path) -> tuple[str, str, str]:
    with zipfile.ZipFile(path) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        book = z.read("xl/workbook.xml").decode()
    found = re.search(r"<autoFilter\b[^>]*/>|<autoFilter\b.*?</autoFilter>", sheet, re.S)
    name = re.search(r"<definedName\b[^>]*_FilterDatabase[^>]*>[^<]*</definedName>", book)
    hidden = ",".join(re.findall(r'<row r="(\d+)"[^>]*\bhidden="1"', sheet)) or "-"
    return (found[0] if found else "-", name[0] if name else "-", hidden)


def _book(tmp_path: Path) -> xlcraft.Workbook:
    book = xlcraft.new()
    book["Sheet1"].set_values("A1", LIST)
    return book


def test_add_autofilter_writes_excel_s_record_and_name(tmp_path: Path) -> None:
    excel = _record("keys_on")
    out = tmp_path / "out.xlsx"
    with _book(tmp_path) as book:
        book["Sheet1"].add_autofilter("A1:C7")
        book.save(out)
    element, name, hidden = _parts(out)
    assert element == excel["autoFilter"]
    assert name == excel["name"].replace("keys_on", "Sheet1")
    assert hidden == excel["hidden"]


@pytest.mark.parametrize(
    ("case", "calls"),
    [
        ("om_gt", [("B", filters.Compare("greater_than", 5))]),
        ("om_between", [("B", filters.Compare("greater_than", 2, op2="less_than", value2=10))]),
        ("om_or", [("B", filters.Compare("equal", 1, op2="equal", value2=20, join="or"))]),
        ("om_values", [("C", filters.Values(["Low", "High"]))]),
        ("om_top2", [("B", filters.Top(2))]),
        ("om_top_percent", [("B", filters.Top(50, percent=True))]),
        ("om_begins", [("A", filters.Compare("begins_with", "a"))]),
        ("om_two_fields", [("B", filters.Compare("greater_than", 2)),
                           ("C", filters.Values(["Low"]))]),
    ],
)  # fmt: skip
def test_criteria_on_the_record_list(tmp_path: Path, case: str, calls: list) -> None:
    excel = _record(case)
    out = tmp_path / "out.xlsx"
    with _book(tmp_path) as book:
        sheet = book["Sheet1"]
        sheet.add_autofilter("A1:C7")
        for column, c in calls:
            sheet.filter_column(column, c)
        book.save(out)
    element, _, hidden = _parts(out)
    assert hidden == excel["hidden"]
    assert element == excel["autoFilter"]


def test_above_average_writes_the_mean(tmp_path: Path) -> None:
    excel = _record("om_above_average")
    out = tmp_path / "out.xlsx"
    with _book(tmp_path) as book:
        book["Sheet1"].add_autofilter("A1:C7")
        book["Sheet1"].filter_column(2, filters.AboveAverage())
        book.save(out)
    element, _, hidden = _parts(out)
    assert hidden == excel["hidden"]
    mean = float(re.search(r'val="([^"]+)"', excel["autoFilter"])[1])  # type: ignore[index]
    assert float(re.search(r'val="([^"]+)"', element)[1]) == mean  # type: ignore[index]


@pytest.mark.parametrize("case", ["om_remove", "keys_off"])
def test_remove_autofilter_shows_the_rows(tmp_path: Path, case: str) -> None:
    excel = _record(case)
    out = tmp_path / "out.xlsx"
    with _book(tmp_path) as book:
        sheet = book["Sheet1"]
        sheet.add_autofilter("A1:C7")
        sheet.filter_column("B", filters.Compare("greater_than", 5))
        sheet.remove_autofilter()
        sheet.remove_autofilter()  # nothing to remove: nothing happens
        book.save(out)
    element, name, hidden = _parts(out)
    assert (element, hidden) == (excel["autoFilter"], excel["hidden"])
    kept = re.sub(r'localSheetId="\d+"', 'localSheetId="0"', excel["name"].replace(case, "Sheet1"))
    assert name == kept  # the name stays, as in Excel


def test_clear_filters_and_clearing_a_column(tmp_path: Path) -> None:
    out = tmp_path / "out.xlsx"
    with _book(tmp_path) as book:
        sheet = book["Sheet1"]
        sheet.add_autofilter("A1:C7")
        sheet.filter_column("B", filters.Compare("greater_than", 2))
        sheet.filter_column("C", filters.Values(["Low"]))
        sheet.filter_column("C", None)  # Qty's criterion alone again
        book.save(out)
        assert _parts(out)[2] == "4"
        sheet.clear_filters()
        book.save(out)
    element, _, hidden = _parts(out)
    assert (element, hidden) == ('<autoFilter ref="A1:C7"/>', "-")


def test_refusals(tmp_path: Path) -> None:
    with _book(tmp_path) as book:
        sheet = book["Sheet1"]
        with pytest.raises(xlcraft.UnsupportedError) as raised:
            sheet.filter_column("B", filters.Top(2))
        assert raised.value.code == "filter.no_filter"
        for bad in ("A1:C1", "A:C", "1:7"):
            with pytest.raises(ValueError, match="list's range"):
                sheet.add_autofilter(bad)
        sheet.add_autofilter("A1:C7")
        with pytest.raises(ValueError, match=r"filter\.exists"):
            sheet.add_autofilter("A1:B7")
        with pytest.raises(ValueError, match="outside"):
            sheet.filter_column("D", filters.Top(2))
        with pytest.raises(xlcraft.UnsupportedError) as raised:
            sheet.filter_column("B", filters.Icon("3Arrows", 0))
        assert raised.value.code == "filter.icon"
        with pytest.raises(ValueError, match="date period"):
            sheet.filter_column("B", filters.DateDynamic("fortnight"))  # type: ignore[arg-type]


def test_a_table_s_range_is_refused(tmp_path: Path) -> None:
    with _book(tmp_path) as book:
        sheet = book["Sheet1"]
        sheet.add_table("A1:C7", name="Stock")
        with pytest.raises(xlcraft.UnsupportedError) as raised:
            sheet.add_autofilter("B2:C9")
        assert raised.value.code == "filter.table"


def test_protected_sheet(tmp_path: Path) -> None:
    with _book(tmp_path) as book:
        sheet = book["Sheet1"]
        sheet.add_autofilter("A1:C7")
        sheet.protect()
        with pytest.raises(xlcraft.RefusedError) as raised:
            sheet.filter_column("B", filters.Top(2))
        assert raised.value.code == "protection.use_autofilter"
        with pytest.raises(xlcraft.RefusedError) as raised:
            sheet.remove_autofilter()
        assert raised.value.code == "protection.sheet"
        sheet.unprotect()
        sheet.protect(use_autofilter=True)
        sheet.filter_column("B", filters.Top(2))


def test_now_fixes_the_clock(tmp_path: Path) -> None:
    out = tmp_path / "out.xlsx"
    day = dt.datetime(2026, 3, 15, 9, 30)
    with xlcraft.new(now=day) as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [["When"], [dt.date(2026, 3, 14)], [dt.date(2026, 3, 15)]])
        sheet.set_formula("B1", "=TODAY()")
        sheet.add_autofilter("A1:A3")
        sheet.filter_column("A", filters.DateDynamic("today"))
        assert sheet.value("B1") == 46096.0
        book.save(out)
    element, _, hidden = _parts(out)
    assert hidden == "2"
    assert 'type="today" val="46096" maxVal="46097"' in element


@pytest.mark.parametrize(
    ("index", "header", "startrow", "columns"),
    [(True, True, 0, None), (False, True, 2, None), (True, False, 0, None),
     (False, True, 0, ["b"])],
)  # fmt: skip
def test_write_dataframe_filters_what_pandas_filters(
    tmp_path: Path, index: bool, header: bool, startrow: int, columns: list[str] | None
) -> None:
    pd = pytest.importorskip("pandas")
    frame = pd.DataFrame({"a": [1, 2, 3], "b": [4, 5, 6]})
    options = {"index": index, "header": header, "startrow": startrow, "columns": columns}
    reference = tmp_path / "pandas.xlsx"
    frame.to_excel(reference, sheet_name="Data", autofilter=True, **options)
    expected = openpyxl.load_workbook(reference)["Data"].auto_filter.ref
    out = tmp_path / "out.xlsx"
    with xlcraft.new() as book:
        book.write_dataframe(frame, "Data", autofilter=True, **options)
        book.save(out, recalculate="off")
    assert openpyxl.load_workbook(out)["Data"].auto_filter.ref == expected


def test_now_is_the_file_s_time_too(tmp_path: Path) -> None:
    out = tmp_path / "out.xlsx"
    moment = dt.datetime(2026, 3, 15, 9, 30, tzinfo=dt.UTC).astimezone().replace(tzinfo=None)
    with xlcraft.new(now=moment, author="Ann") as book:
        book["Sheet1"].add_comment("A1", "first")
        book["Sheet1"].add_reply("A1", "second")
        book.save(out)
    with zipfile.ZipFile(out) as z:
        core = z.read("docProps/core.xml").decode()
        threads = next(z.read(n).decode() for n in z.namelist() if "threadedComment" in n
                       and n.endswith(".xml") and "rels" not in n)  # fmt: skip
    assert core.count("2026-03-15T09:30:00Z") == 2  # created and modified
    assert threads.count('dT="2026-03-15T09:30:00') == 2
