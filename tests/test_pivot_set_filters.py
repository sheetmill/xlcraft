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
                    pivot.set_pivot_filters(case, field, [])
                for field, given in _by_field(filters).items():
                    pivot.set_pivot_filters(case, field, given)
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
            book["Pivot"].set_pivot_filters(case, field, given)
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
            book["Pivot"].set_pivot_filters(case, field, filters)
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
        book["Pivot"].set_pivot_filters("l_equals", "Item", filters)


def test_no_such_table_or_field():
    with xlcraft.open(CAPTURES / f"{SUITE}.xlsx", platform="windows", now=_day()) as book:
        with pytest.raises(KeyError):
            book["Pivot"].set_pivot_filters("none", "Item", [])
        with pytest.raises(ValueError, match="no row or column field 'Region'"):
            book["Pivot"].set_pivot_filters("l_equals", "Region", [])


def test_dates_with_times_need_whole_days(tmp_path):
    """Compared with their times, the dates are not computed yet: refused, in a build too."""
    files = Path(__file__).parent / "captures" / "xlrecalc" / "files" / "pivot_filter"
    day = dt.date(2026, 12, 9)
    with xlcraft.open(files / "d_eq.xlsx", platform="windows", on_notice="ignore") as book:
        pivot = book["Pivot"]
        with pytest.raises(xlcraft.UnsupportedError, match="times of day") as caught:
            pivot.set_pivot_filters("PT", "Date", [_F("date_equals", day)])
        assert caught.value.code == "pivot.filter"
        pivot.set_pivot_filters("PT", "Date", [_F("date_equals", day, whole_day=True)])
        assert pivot.values("B4:B7") == [[50], [40], [45], [135]]
        for whole in (False, True):
            field = xlcraft.PivotField("Date", filters=[_F("date_equals", day, whole_day=whole)])

            def build(field=field):
                return pivot.add_pivot_table("Data!A1:F21", "H3", rows=[field],
                                             values=[("Amount", "sum")])  # fmt: skip

            if whole:
                build()
                assert pivot.values("I4:I7") == [[50], [40], [45], [135]]
            else:
                with pytest.raises(xlcraft.UnsupportedError, match="times of day"):
                    build()


def test_beside_a_slicer_or_a_timeline():
    """A filter on a field its slicer or timeline filters is refused, with nothing changed."""
    for name, field, given, code in (
        ("one", "Region", _F("label_contains", "a"), "pivot.slicer"),
        ("timeline_rows", "Date", _F("date_after", _DAY, whole_day=True), "pivot.filter"),
    ):
        path = FILES / "pivot_slicers" / f"{name}.xlsx"
        with xlcraft.open(path, platform="windows", on_notice="ignore") as book:
            before = book["Pivot"].values("A1:D12")
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                book["Pivot"].set_pivot_filters("PT", field, [given])
            assert caught.value.code == code
            assert book["Pivot"].values("A1:D12") == before
