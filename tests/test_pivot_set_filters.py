"""Filters as Excel itself writes them, read and applied by a refresh (capture
``pivot_set_filters``): every kind, set through Excel's object model on a table of its own.

The workbook Excel saved is refreshed through xlcraft with nothing changed: each table's cells stay
what Excel left under its filters.
"""

from __future__ import annotations

import datetime as dt
import functools
import re
import tempfile
from pathlib import Path

import pytest
import xlio
from capture import archives
from capture.pivot_import import driven_records
from capture.pivot_set_filters import APART, CASES, STEP, SUITE, tables

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "windows"
RECORDED = (CAPTURES / f"{SUITE}.tsv").read_text(encoding="utf-8").splitlines()


@functools.cache
def _refreshed() -> dict[str, list[str]]:
    day = re.search(r"count from (\d{4}-\d\d-\d\d)", RECORDED[0])
    assert day is not None
    now = dt.datetime.fromisoformat(day[1])
    with tempfile.TemporaryDirectory() as scratch:
        out = Path(scratch) / "out.xlsx"
        source = CAPTURES / f"{SUITE}.xlsx"
        with xlcraft.open(source, platform="windows", on_notice="ignore", now=now) as book:
            assert set(book.refresh_pivots()) == {("Pivot", case) for case in CASES}
            book.save(out, recalculate="off")
        return tables(out)


@pytest.mark.parametrize("case", list(CASES))
def test_a_filter_excel_set_keeps_its_items(case):
    excel = [line.split("\t", 1)[1] for line in RECORDED if line.startswith(f"{case}\t")]
    kept = [line for line in excel if line.startswith(("place\t", "cell\t"))]
    assert kept
    assert [x for x in _refreshed()[case] if x.startswith(("place\t", "cell\t"))] == kept


def test_what_excel_takes_on_one_field():
    """A second label filter is refused, a value filter beside it is not, where the table does
    not allow several."""
    steps = {tuple(line.split("\t")[:3:2]): line.split("\t")[3]
             for line in RECORDED if "\tstep\t" in line}  # fmt: skip
    assert steps["second_label", "2"] == "refused"
    assert steps["second_value", "2"] == "ok"
    assert set(APART) >= {"second_label", "second_value", "negative_sum", "stale"}


_RENAMED = {
    "specific_date": "date_equals", "not_specific_date": "date_does_not_equal",
    "before": "date_before", "before_or_equal_to": "date_before_or_equal_to",
    "after": "date_after", "after_or_equal_to": "date_after_or_equal_to",
    "year_to_date": "date_year_to_date", "top_count": "value_top_items",
    "bottom_count": "value_bottom_items", "top_percent": "value_top_percent",
    "bottom_percent": "value_bottom_percent", "top_sum": "value_top_sum",
    "bottom_sum": "value_bottom_sum",
}  # fmt: skip


def _given(f: dict) -> xlcraft.PivotFilter:
    """A filter of the capture's (the job format's names) in xlcraft's words."""
    kind = _RENAMED.get(f["type"])
    if kind is None:
        kind = f["type"].replace("caption_", "label_").replace("_is_", "_")
        kind = kind.replace("all_dates_in_period_quarter", "date_quarter_")
        kind = kind.replace("all_dates_in_period_", "date_")
    values = [f[k] for k in ("value1", "value2") if k in f]
    if kind.startswith("date_"):
        values = [dt.date.fromisoformat(v) for v in values]
    return xlcraft.PivotFilter(kind, *values, by=f.get("data_field"), whole_day=bool(values)
                               and kind.startswith("date_"))  # fmt: skip


def _by_field(filters: list[dict]) -> dict[str, list[xlcraft.PivotFilter]]:
    """Each field's filters after the steps, those cleared since left out."""
    out: dict[str, list[xlcraft.PivotFilter]] = {}
    for f in filters:
        if "clear" in f:
            out[f["field"]] = []
        else:
            out.setdefault(f["field"], []).append(_given(f))
    return out


def _day() -> dt.datetime:
    day = re.search(r"count from (\d{4}-\d\d-\d\d)", RECORDED[0])
    assert day is not None
    return dt.datetime.fromisoformat(day[1]) + dt.timedelta(hours=12)


def _excel(case: str) -> list[str]:
    return [line.split("\t", 1)[1] for line in RECORDED
            if line.startswith(f"{case}\t") and "\tstep\t" not in line]  # fmt: skip


@functools.cache
def _set() -> dict[str, list[str]]:
    """Excel's workbook, every table's filters cleared, then set through xlcraft."""
    with tempfile.TemporaryDirectory() as scratch:
        out = Path(scratch) / "out.xlsx"
        source = CAPTURES / f"{SUITE}.xlsx"
        with xlcraft.open(source, platform="windows", on_notice="ignore", now=_day()) as book:
            pivot = book["Pivot"]
            for case, (rows, filters) in CASES.items():
                for field in rows:
                    pivot.change_pivot_field(case, field, filters=[])
                for field, given in _by_field(filters).items():
                    pivot.change_pivot_field(case, field, filters=given)
            book.save(out, recalculate="off")
        return tables(out)


@pytest.mark.parametrize("case", list(CASES))
def test_filters_set_as_excel_sets_them(case):
    """The table's filters, its tag, its fields' and every cell are Excel's."""
    assert _set()[case] == _excel(case)


@functools.cache
def _built() -> dict[str, list[str]]:
    """Each case's table built with its filters over the capture's source."""
    from capture.pivot_group_build import SOURCE, base

    with tempfile.TemporaryDirectory() as scratch:
        path, out = Path(scratch) / "base.xlsx", Path(scratch) / "out.xlsx"
        base(path)
        with xlcraft.open(path, platform="windows", on_notice="ignore", now=_day()) as book:
            for k, (case, (rows, filters)) in enumerate(CASES.items()):
                given = _by_field(filters)
                book["Pivot"].add_pivot_table(
                    SOURCE, f"A{3 + k * STEP}", values=[("Amount", "sum")], name=case,
                    rows=[xlcraft.PivotField(n, filters=given.get(n, ())) for n in rows],
                    allow_multiple_filters=any("allow_multiple" in f for f in filters),
                )  # fmt: skip
            book.save(out, recalculate="off")
        return tables(out)


@pytest.mark.parametrize("case", list(CASES))
def test_a_table_built_with_filters_is_excel_s(case):
    """But for the versions its tag names: the object model writes the one creating it as 6,
    and Excel asks for version 5 to refresh a filter by whole days."""

    def plain(lines: list[str]) -> list[str]:
        return [re.sub(r'(created|minRefreshable)Version="\d"', "", line) for line in lines]

    assert plain(_built()[case]) == plain(_excel(case))


FILES = Path(__file__).parent / "captures" / "xlio" / "files"
_F = xlcraft.PivotFilter
_DAY = dt.date(2024, 1, 5)


def _apart(case: str, tmp_path: Path, filters: dict[str, list[xlcraft.PivotFilter]]) -> list[str]:
    """``case`` of the capture's workbooks apart, made and filtered through xlcraft."""
    from capture.pivot_group_build import SOURCE, base

    base(tmp_path / "base.xlsx")
    with xlcraft.open(tmp_path / "base.xlsx", platform="windows", on_notice="ignore") as book:
        book["Pivot"].add_pivot_table(SOURCE, "A3", rows=["Item"], values=[("Amount", "sum")],
                                      name=case)  # fmt: skip
        if case == "stale":
            book["Data"].set("E2", 90000)
        for field, given in filters.items():
            book["Pivot"].change_pivot_field(case, field, filters=given)
        book.save(tmp_path / "out.xlsx", recalculate="off")
    return [line for line in tables(tmp_path / "out.xlsx")[case] if not line.startswith("table")]


@pytest.mark.parametrize("case", ["stale", "second_value"])
def test_over_the_cache_s_records_and_beside_a_label_filter(tmp_path, case):
    """``stale``: the source changed since counts for nothing. ``second_value``: both apply."""
    given = _by_field(APART[case][1])
    excel = [line for line in _excel(case) if not line.startswith("table")]
    assert _apart(case, tmp_path, given) == excel


@pytest.mark.parametrize(
    ("case", "field", "filters", "error", "code"),
    [
        # what Excel refuses (captures pivot_set_filters, pivot_two_filters)
        ("l_equals", "Item", [_F("label_contains", "e"), _F("label_begins_with", "E")],
         xlcraft.RefusedError, "pivot.filter"),
        ("l_equals", "Item", [_F("value_top_items", 2, by="Sum of Amount")] * 2,
         xlcraft.RefusedError, "pivot.filter"),
        ("d_before", "Date", [_F("label_contains", "1")], xlcraft.RefusedError, "pivot.filter"),
        ("l_equals", "Item", [_F("date_today")], xlcraft.RefusedError, "pivot.filter"),
        ("l_equals", "Item", [_F("value_top_sum", -5, by="Sum of Amount")],
         xlcraft.UnsupportedError, "pivot.filter"),
    ],
)  # fmt: skip
def test_filters_refused_change_nothing(case, field, filters, error, code):
    with xlcraft.open(CAPTURES / f"{SUITE}.xlsx", platform="windows", now=_day()) as book:
        before = book["Pivot"].values("A1:D60")
        with pytest.raises(error) as caught:
            book["Pivot"].change_pivot_field(case, field, filters=filters)
        assert caught.value.code == code
        assert book["Pivot"].values("A1:D60") == before


@pytest.mark.parametrize(
    ("filters", "match"),
    [
        ([_F("caption_equals", "a")], "no filter kind"),
        ([_F("label_equals")], "takes value1"),
        ([_F("label_between", "a")], "takes two values"),
        ([_F("value_top_items", 2)], "by="),
        ([_F("value_top_items", 2, by="Total")], "no value field"),
        ([_F("value_top_items", 1.5, by="Sum of Amount")], "whole number"),
        ([_F("label_equals", "a", by="Sum of Amount")], "by="),
        ([_F("label_equals", "a", whole_day=True)], "whole_day"),
        ([_F("value_equals", "a", by="Sum of Amount")], "by 'a'"),
    ],
)
def test_filters_that_contradict_themselves(filters, match):
    with (
        xlcraft.open(CAPTURES / f"{SUITE}.xlsx", platform="windows", now=_day()) as book,
        pytest.raises(ValueError, match=match),
    ):
        book["Pivot"].change_pivot_field("l_equals", "Item", filters=filters)


def test_no_such_table_or_field():
    with xlcraft.open(CAPTURES / f"{SUITE}.xlsx", platform="windows", now=_day()) as book:
        with pytest.raises(KeyError):
            book["Pivot"].change_pivot_field("none", "Item", filters=[])
        with pytest.raises(ValueError, match="shows no field 'Region'"):
            book["Pivot"].change_pivot_field("l_equals", "Region", filters=[])


@pytest.mark.parametrize(("whole", "kept"), [(False, [[50], [50]]),
                                             (True, [[50], [40], [45], [135]])])  # fmt: skip
def test_a_day_whole_or_its_midnight(whole, kept):
    """``date_equals`` over dates with times, set and built (xlrecalc's capture
    ``pivot_whole_day``): the midnight's record alone, or the day's three."""
    files = archives.folder(
        Path(__file__).parent / "captures" / "xlrecalc" / "files" / "pivot_filter"
    )
    given = [_F("date_equals", dt.date(2026, 12, 9), whole_day=whole)]
    with xlcraft.open(files / "d_eq.xlsx", platform="windows", on_notice="ignore") as book:
        pivot = book["Pivot"]
        pivot.change_pivot_field("PT", "Date", filters=given)
        assert pivot.values(f"B4:B{3 + len(kept)}") == kept
        assert pivot.values(f"B{4 + len(kept)}") == [[None]]
        field = xlcraft.PivotField("Date", filters=given)
        pivot.add_pivot_table("Data!A1:F21", "H3", rows=[field], values=[("Amount", "sum")])
        assert pivot.values(f"I4:I{3 + len(kept)}") == kept


def test_beside_a_timeline():
    """A date filter on a field its timeline filters is refused, with nothing changed."""
    for name, field, given, code in (
        ("timeline_rows", "Date", _F("date_after", _DAY, whole_day=True), "pivot.filter"),
    ):
        path = archives.workbook(FILES / "pivot_slicers" / f"{name}.xlsx")
        with xlcraft.open(path, platform="windows", on_notice="ignore") as book:
            before = book["Pivot"].values("A1:D12")
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                book["Pivot"].change_pivot_field("PT", field, filters=[given])
            assert caught.value.code == code
            assert book["Pivot"].values("A1:D12") == before


_SLICED = archives.folder(FILES / "pivot_slicer_filters")


def _as_given(f, table) -> xlcraft.PivotFilter:
    """A filter Excel stored, in the words a caller gives it in."""
    from xlrecalc import pivot

    assert f.auto_filter is not None
    (column,) = f.auto_filter.columns
    kind = pivot.FILE_FILTER_KINDS[f.filter_type]
    by = None if f.data_field is None else table.data_fields[f.data_field].name
    if column.top10 is not None:
        if not column.top10.top:
            kind = kind.replace("_top_", "_bottom_")
        return _F(kind, column.top10.value, by=by)
    values = [v for v in (f.value1, f.value2) if v is not None] or [c.value for c in column.custom]
    if kind.startswith("value_"):
        values = [float(v) for v in values]
    if kind.startswith("date_"):
        values = [dt.date(1899, 12, 30) + dt.timedelta(int(v)) for v in values]
    return _F(kind, *values, by=by, whole_day=f.whole_day and bool(values))


# a filter on a field on no axis, which has no menu
_APART = {"off_axis"}


@pytest.mark.parametrize(
    "path",
    [p for p in sorted(_SLICED.glob("*.xlsx")) if p.stem not in _APART],
    ids=lambda p: p.stem,
)
def test_set_beside_a_slicer_as_excel_sets_it(tmp_path, path):
    """The filters Excel's object model set beside slicers, cleared and set again: the parts and
    cells Excel left (xlio's capture ``pivot_slicer_filters``)."""

    from tests.test_slicer_edits import _plain

    with xlio.open(path) as book:
        (table,) = book["Pivot"].pivot_tables
        names = [f.name for f in table.cache.fields]
        timed = {t.source_name for t in book.timeline_caches}
        filters = [(names[f.field], _as_given(f, table)) for f in table.filters
                   if names[f.field] not in timed]  # fmt: skip
    assert filters
    with xlcraft.open(path, platform="windows", on_notice="ignore", now=_day()) as book:
        for field, _ in filters:
            book["Pivot"].change_pivot_field("PT", field, filters=[])
        for field in dict.fromkeys(n for n, _ in filters):
            given = [f for n, f in filters if n == field]
            book["Pivot"].change_pivot_field("PT", field, filters=given)
        book.save(tmp_path / "out.xlsx", recalculate="off")
    ours = driven_records((tmp_path / "out.xlsx").read_bytes())
    assert _plain(ours) == _plain(driven_records(path.read_bytes()))


def test_a_column_left_without_data_is_kept(tmp_path):
    """Excel keeps the column, empty (``top_columns``): as the filter is set, and in a build."""
    path = _SLICED / "top_columns.xlsx"
    top = _F("value_top_items", 1, by="Sum of Amount")
    with xlcraft.open(path, platform="windows", now=_day()) as book:
        pivot = book["Pivot"]
        before = pivot.values("A1:H12")
        pivot.change_pivot_field("PT", "Region", filters=[])
        assert pivot.values("A1:H12") != before
        pivot.change_pivot_field("PT", "Region", filters=[top])
        assert pivot.values("A1:H12") == before
        whole = pivot.add_pivot_table("Data!A1:E12", "K3", rows=["Region"], columns=["Product"],
                                      values=[("Amount", "sum")])  # fmt: skip
        columns = pivot.values("L4:Q4")
        assert whole
        one = pivot.add_pivot_table(
            "Data!A1:E12", "K23", rows=[xlcraft.PivotField("Region", filters=[top])],
            columns=["Product"], values=[("Amount", "sum")],
        )  # fmt: skip
        assert one
        assert pivot.values("L24:Q24") == columns


# Filters on grouped fields (xlrecalc's capture pivot_group_filters) -------------------------------

_GROUPED = archives.folder(CAPTURES.parent / "xlrecalc" / "files" / "pivot_group_filters")
_FIELDS = {"years": "Years (Date)", "quarters": "Quarters (Date)", "months": "Months (Date)",
           "date": "Date", "days": "Days (Date)", "num": "Num", "group": "Item2",
           "item": "Item"}  # fmt: skip


def _asked(case: str) -> str:
    """The field Excel was asked to filter: the next to last word of the case."""
    return _FIELDS[case.split("_")[-2]]


_ASKED = [p for p in sorted(_GROUPED.glob("*.xlsx")) if not p.stem.startswith("w_")]


@pytest.mark.parametrize("path", _ASKED, ids=lambda p: p.stem)
def test_set_on_a_grouped_field_as_excel_sets_it(tmp_path, path):
    """Cleared and set again on the field Excel was asked to filter: its file."""
    from tests.test_slicer_edits import _plain

    with xlio.open(path) as book:
        (table,) = book["Pivot"].pivot_tables
        (one,) = table.filters
        given = _as_given(one, table)
    with xlcraft.open(path, platform="windows", on_notice="ignore", now=_day()) as book:
        pivot = book["Pivot"]
        pivot.change_pivot_field("PT", _asked(path.stem), filters=[])
        pivot.change_pivot_field("PT", _asked(path.stem), filters=[given])
        book.save(tmp_path / "out.xlsx", recalculate="off")
    ours = _plain(driven_records((tmp_path / "out.xlsx").read_bytes()))
    excel = _plain(driven_records(path.read_bytes()))
    assert ours == excel


@pytest.mark.parametrize(
    ("table", "field", "kind"),
    [("auto_years_over", "Years (Date)", "label_contains"),
     ("auto_years_over", "Date", "label_contains"),
     ("n10_num_over", "Num", "label_contains"), ("n10_num_over", "Num", "date_december"),
     ("g_t_mid_item_over", "Item2", "date_december"),
     ("g_t_mid_item_over", "Item", "date_december")],
)  # fmt: skip
def test_what_excel_refuses_on_a_grouped_field(table, field, kind):
    rule = _F(kind, "1") if kind.startswith("label") else _F(kind)
    with xlcraft.open(_GROUPED / f"{table}.xlsx", platform="windows", now=_day()) as book:
        before = book["Pivot"].values("A1:H30")
        with pytest.raises(xlcraft.RefusedError) as caught:
            book["Pivot"].change_pivot_field("PT", field, filters=[rule])
        assert caught.value.code == "pivot.filter"
        assert book["Pivot"].values("A1:H30") == before


@pytest.mark.parametrize(
    ("name", "rule"),
    [("date", _F("date_after", dt.date(2024, 6, 1))),
     ("value", _F("value_top_items", 1, by="Sum of Amount")),
     ("both", None)],
)  # fmt: skip
def test_a_build_filters_a_grouped_field_as_set_after(name, rule):
    """A filter given with the grouping: what setting it on the table built without it gives."""
    rules = [rule] if rule is not None else [
        _F("date_after", dt.date(2024, 6, 1)), _F("value_top_items", 1, by="Sum of Amount"),
    ]  # fmt: skip
    group = xlcraft.PivotGroup(("years", "months"))
    shown = []
    for first, then in ((rules, ()), ((), rules)):
        with xlcraft.open(_GROUPED / "auto_years_over.xlsx", platform="windows",
                          on_notice="ignore", now=_day()) as book:  # fmt: skip
            sheet = book.create_sheet("New")
            made = sheet.add_pivot_table(
                "Data!A1:C11", "A3", values=[("Amount", "sum")],
                rows=[xlcraft.PivotField("Date", group=group, filters=first)],
            )  # fmt: skip
            if then:
                sheet.change_pivot_field(made, "Months (Date)", filters=then)
            shown.append(sheet.values("A3:B30"))
    assert shown[0] == shown[1]
    assert sum(row[0] is not None for row in shown[0]) > 2


def test_a_label_filter_tests_the_text_a_formatted_field_shows():
    """Built and refreshed alike: ``50%`` is what the table shows of 0.5 (xlrecalc's capture
    ``pivot_number_format``); an equals is written as Excel's object model writes it."""
    with xlcraft.new(platform="windows", on_notice="ignore") as book:
        data = book.sheets[0]
        data.set_values("A1", [["Rate", "Amount"], [0.5, 1], [0.25, 2], [0.1234, 4], [0.5, 8]])
        source = f"'{data.name}'!A1:B5"
        for kind, text, total in (
            ("label_equals", "50%", 9), ("label_ends_with", "5%", 2), ("label_equals", "0.5", None),
            ("label_does_not_contain", "0%", 6),
        ):  # fmt: skip
            sheet = book.create_sheet(f"{kind} {text}".replace("label_", ""))
            rate = xlcraft.PivotField("Rate", number_format="0%", filters=[_F(kind, text)])
            made = sheet.add_pivot_table(source, "A3", rows=[rate], values=[("Amount", "sum")])
            for _ in range(2):
                shown = [v for (v,) in sheet.values("B4:B9") if v is not None]
                assert (shown[-1] if shown else None) == total, (kind, text)
                sheet.refresh_pivot(made)


def _labels(rule: xlcraft.PivotFilter, number_format: str | None, values: list[object]) -> list:
    """The rows a label filter leaves, as it is built, refreshed twice, and set on a plain table."""
    found = []
    for built in (True, False):
        with xlcraft.new(platform="windows", on_notice="ignore") as book:
            data = book.sheets[0]
            data.set_values("A1", [["Key", "Amount"], *[[v, 1] for v in values]])
            sheet = book.create_sheet("New")
            key = xlcraft.PivotField(
                "Key", number_format=number_format, filters=[rule] if built else ()
            )
            made = sheet.add_pivot_table(
                f"'{data.name}'!A1:B{len(values) + 1}", "A3", rows=[key],
                values=[("Amount", "sum")],
            )  # fmt: skip
            if not built:
                sheet.change_pivot_field(made, "Key", filters=[rule])
            for _ in range(3):
                shown = [v for (v,) in sheet.values("A4:A12") if v not in (None, "Grand Total")]
                found.append(shown)
                sheet.refresh_pivot(made)
    assert all(f == found[0] for f in found)
    return found[0]


def test_the_type_decides_what_a_label_filter_compares():
    """A text the text shown, a number the value (xlrecalc's capture ``pivot_number_format``,
    ``model_pct_eq`` and ``menu_pct_eq``)."""
    rates = [0.5, 0.501, 0.25]
    assert _labels(_F("label_equals", "50%"), "0%", rates) == [0.5, 0.501]
    assert _labels(_F("label_equals", 0.5), "0%", rates) == [0.5]
    assert _labels(_F("label_equals", "0.5"), "0%", rates) == []
    assert _labels(_F("label_does_not_equal", 0.5), "0%", rates) == [0.25, 0.501]
    # no form of the file compares a does not equal with the text shown
    assert _labels(_F("label_does_not_equal", "50%"), "0%", rates) == [0.25, 0.501]


def test_a_label_filter_by_a_date_compares_the_day():
    day = dt.datetime(2024, 5, 1)
    values = [day, dt.datetime(2024, 11, 20), "pear"]
    serial = (day - dt.datetime(1899, 12, 30)).days
    assert _labels(_F("label_equals", dt.date(2024, 5, 1)), None, values) == [serial]
    assert len(_labels(_F("label_does_not_equal", dt.date(2024, 5, 1)), None, values)) == 2
