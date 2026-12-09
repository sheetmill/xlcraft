"""``add_pivot_table`` with items grouped, against Excel grouping a table it just built (capture
``pivot_group_build``, both platforms).

Each case's table is built over the capture's source through :class:`xlcraft.PivotField`'s
``group``; the cache, the table part and sheet ``Pivot``'s cells come out as Excel's copy, the
ids, the clock and the object model's marks left out.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import pytest
from capture.pivot_group_build import BUILDS, CASES, SOURCE, SUITE, D, base
from capture.pivot_import import records

import xlcraft
from xlcraft import PivotField, PivotGroup

CAPTURES = Path(__file__).parent / "captures"


def _hand(**groups: list[Any]) -> PivotGroup:
    return PivotGroup("discrete", groups=groups)


_YM = PivotGroup(("years", "months"))
GROUPS: dict[str, PivotGroup] = {
    "t_two": _hand(Group1=["Banana", "cherry"], Group2=["Elder", "fig"]),
    "t_late_first": _hand(Group1=["Elder", "fig"], Group2=["Banana", "cherry"]),
    "t_apart": _hand(Group1=["apple", "date"]),
    "t_named": _hand(Zest=["Banana", "cherry"], Fruit=["Elder", "fig"]),
    "t_columns": _hand(Group1=["Banana", "cherry"]),
    "t_blank": _hand(Group1=["grape", None]),
    "t_one_more": _hand(Group1=["Banana", "cherry"]),  # the second selection, of one item: none
    "t_two_menu": _hand(Group1=["Banana", "cherry"]),
    "t_all": _hand(Group1=["apple", "Banana", "cherry", "date", "Elder", "fig", "grape", None]),
    "n_hand": _hand(Group1=[2.5, 3, 7]),
    "d_hand": _hand(Group1=[D(2023, 11, 20), D(2023, 12, 1)]),
    "d_months": PivotGroup("months"),
    "d_ymq": PivotGroup(("months", "quarters", "years")),
    "d_days": PivotGroup("days", step=7),
    "d_fixed": PivotGroup("quarters", start=D(2024, 1, 1), end=D(2024, 12, 31)),
    "d_columns": _YM,
    "d_nested": _YM,
    "n_step": PivotGroup("range", step=10),
    "n_fixed": PivotGroup("range", start=0, end=60, step=25),
}


def _plain(line: str) -> str:
    """Without ids, the author, the versions a build and a refresh name, and escapes' form."""
    line = re.sub(r'\bcacheId="\d+"', 'cacheId="*"', line)
    line = re.sub(r'\s(?:xr:uid|refreshedBy|createdVersion|refreshedVersion)="[^"]*"', "", line)
    # the object model's mark, and the refresh's kind, which Excel for Mac does not write
    line = re.sub(r'<ext uri="\{(?:DA1E1B2C|9F748A41)[^"]*".*?</ext>', "", line)
    return line.replace("&gt;", ">").replace("yyyy\\-mm\\-dd", "yyyy-mm-dd")


def _recorded(platform: str, case: str) -> list[str]:
    path = CAPTURES / (f"windows/{SUITE}.tsv" if platform == "windows" else f"{SUITE}_mac.tsv")
    return [
        _plain(line.split("\t", 1)[1])
        for line in path.read_text(encoding="utf-8").splitlines()
        if line.startswith((f"{case}\tpart\t", f"{case}\tcell\t"))
    ]


def _built(tmp_path: Path, platform: Any, **given: Any) -> list[str]:
    path = tmp_path / "base.xlsx"
    base(path)
    with xlcraft.open(path, platform=platform, author="user", on_notice="ignore") as book:
        book["Pivot"].add_pivot_table(SOURCE, "A3", values=[("Amount", "sum")], name="PT", **given)
        book.save(tmp_path / "out.xlsx", recalculate="off")
    return [_plain("\t".join(row)) for row in records((tmp_path / "out.xlsx").read_bytes())]


def _placed(case: str) -> dict[str, Any]:
    rows, columns = BUILDS[CASES[case][0]]
    field = (columns or rows)[-1]
    group = PivotField(field, group=GROUPS[case])
    return {where: [group if n == field else n for n in names]
            for where, names in (("rows", rows), ("columns", columns))}  # fmt: skip


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(GROUPS))
def test_items_grouped_as_excel_groups_them(tmp_path, case, platform):
    excel = _recorded(platform, case)
    assert excel
    assert _built(tmp_path, platform, **_placed(case)) == excel


def _widths(spans: list[tuple[int, int, str | None]], default: str) -> dict[int, str]:
    """Each column's width, those at the default left out (Excel names none such)."""
    return {c: w for first, last, w in spans for c in range(first, last + 1) if w and w != default}


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(GROUPS))
def test_the_columns_fitted_as_excel_fits_them(tmp_path, case, platform):
    import xlio

    name = f"windows/{SUITE}.tsv" if platform == "windows" else f"{SUITE}_mac.tsv"
    rows = [
        line.split("\t") for line in (CAPTURES / name).read_text(encoding="utf-8").splitlines()
        if line.startswith(f"{case}\tcol\t")
    ]  # fmt: skip
    default = "9.140625" if platform == "windows" else "8.83203125"
    excel = _widths([(int(r[2]), int(r[3]), r[4]) for r in rows], default)
    _built(tmp_path, platform, **_placed(case))
    with xlio.open(tmp_path / "out.xlsx") as book:
        spans = [(c.min, c.max, c.raw_width) for c in book["Pivot"].columns]
    assert excel
    assert _widths(spans, default) == excel


def test_the_comparison_bites(tmp_path):
    assert _built(tmp_path, "windows", **_placed("t_two")) != _recorded("windows", "t_late_first")


def _pivot(tmp_path: Path, **given: Any) -> Any:
    """The table built over the source, as xlio reads it."""
    import xlio

    _built(tmp_path, "windows", **given)
    with xlio.open(tmp_path / "out.xlsx") as book:
        return next(iter(book["Pivot"].pivot_tables))


def _axes(table: Any) -> dict[str, list[str]]:
    names = [f.name for f in table.cache.fields]
    return {"rows": [names[k] for k in table.row_fields],
            "columns": [names[k] for k in table.column_fields if k >= 0],
            "pages": [names[p.field] for p in table.page_fields]}  # fmt: skip


def test_a_field_grouping_adds_goes_where_it_is_named(tmp_path):
    table = _pivot(tmp_path, rows=[PivotField("Date", group=_YM)], columns=["Years (Date)"])
    assert _axes(table) == {"rows": ["Months (Date)"], "columns": ["Years (Date)"], "pages": []}
    table = _pivot(tmp_path, rows=[PivotField("Item", group=GROUPS["t_two"])], pages=["Item2"])
    assert _axes(table) == {"rows": ["Item"], "columns": [], "pages": ["Item2"]}


@pytest.mark.parametrize("case", list(GROUPS))
def test_a_table_built_with_groups_refreshes_to_itself(tmp_path, case):
    built = _built(tmp_path, "windows", **_placed(case))
    with xlcraft.open(tmp_path / "out.xlsx", platform="windows", author="user") as book:
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "again.xlsx", recalculate="off")
    again = [_plain("\t".join(r)) for r in records((tmp_path / "again.xlsx").read_bytes())]
    assert [r for r in again if r.startswith("cell")] == [r for r in built if r.startswith("cell")]


def test_groups_hidden_and_chosen_by_the_names_they_show(tmp_path):
    named = PivotField("Item", group=GROUPS["t_named"])
    for key in ("Zest", "Group1"):
        table = _pivot(tmp_path, rows=[PivotField("Item2", hidden_items=key), named])
        assert [i.caption for i in table.fields[5].items if i.hidden] == ["Zest"]
    years = PivotField("Years (Date)", page_items="2024")
    table = _pivot(tmp_path, rows=[PivotField("Date", group=_YM)], pages=[years])
    assert table.fields[table.page_fields[0].field].items[table.page_fields[0].item].value == "2024"


def test_a_value_shown_against_a_field_of_groups(tmp_path):
    from xlcraft import PivotValue

    path = tmp_path / "base.xlsx"
    base(path)
    value = PivotValue(
        "Amount", "sum", show_as="difference_from", base_field="Years (Date)", base_item="previous"
    )
    with xlcraft.open(path, platform="windows") as book:
        book["Pivot"].add_pivot_table(
            SOURCE, "A3", rows=[PivotField("Date", group=PivotGroup("years"))], values=[value]
        )
        # each year's sum less the year before's: 2049 in 2023, 1918 in 2024, 128 in 2025
        assert [r[0] for r in book["Pivot"].values("B4:B7")] == [None, -131.0, -1790.0, None]


@pytest.mark.parametrize(
    ("field", "group", "why"),
    [
        ("Num", PivotGroup("range"), "step"),
        ("Num", PivotGroup("range", step=0), "steps of 0"),
        ("Num", PivotGroup("range", start=D(2024, 1, 1), step=5), "bound"),
        ("Date", PivotGroup("weeks"), "weeks"),
        ("Date", PivotGroup(("months", "months")), "once each"),
        ("Date", PivotGroup(("days", "months"), step=7), "days alone"),
        ("Date", PivotGroup("months", start=45000), "bound"),
        ("Date", PivotGroup("months", groups={"A": ["x", "y"]}), "by hand"),
        ("Item", PivotGroup("discrete"), "needs its groups"),
        ("Item", _hand(A=["apple", "pear"]), "no item 'pear'"),
        ("Item", _hand(A=["apple", "date"], B=["date", "fig"]), "two groups"),
        ("Item", _hand(fig=["apple", "date"]), "each its own"),
        ("Item", PivotGroup("discrete", step=2, groups={"A": ["apple", "fig"]}), "not bounds"),
    ],
)
def test_groups_that_say_nothing_are_errors(tmp_path, field, group, why):
    with pytest.raises(ValueError, match=why):
        _built(tmp_path, "windows", rows=[PivotField(field, group=group)])


@pytest.mark.parametrize(
    ("field", "code"),
    [
        (PivotField("Item", group=PivotGroup("months")), "pivot.grouped"),  # texts by periods
        (PivotField("Num", group=PivotGroup("range", step=10), sort="ascending"), "pivot.grouped"),
        (PivotField("Date", group=_YM, number_format="0.00"), "pivot.grouped"),
    ],
)
def test_groupings_not_written_yet_are_refused(tmp_path, field, code):
    with pytest.raises(xlcraft.UnsupportedError) as caught:
        _built(tmp_path, "windows", rows=[field])
    assert caught.value.code == code


def _labels(tmp_path: Path, **given: Any) -> list[Any]:
    path = tmp_path / "base.xlsx"
    base(path)
    with xlcraft.open(path, platform="windows") as book:
        book["Pivot"].add_pivot_table(SOURCE, "A3", values=[("Amount", "sum")], name="PT", **given)
        built = [r[0] for r in book["Pivot"].values("A4:A40") if r[0] is not None]
        book["Pivot"].refresh_pivot("PT")
        assert [r[0] for r in book["Pivot"].values("A4:A40") if r[0] is not None] == built
    return built


def test_items_with_no_data_shown_in_a_build_and_a_refresh(tmp_path):
    """Every item under each outer one, and the groups no record falls in."""
    item = PivotField("Item", show_items_with_no_data=True)
    labels = _labels(tmp_path, rows=["Region", item])
    assert len(labels) == 2 + 2 * 8 + 1  # seven texts and "(blank)" under each region
    assert labels.count("(blank)") == 2
    months = PivotField("Date", group=PivotGroup("months"), show_items_with_no_data=True)
    assert _labels(tmp_path, rows=[months])[9] == "Sep"  # no record's month


def test_a_grouped_field_sorted_descending(tmp_path):
    months = PivotField("Date", group=PivotGroup("months"), sort="descending")
    assert _labels(tmp_path, rows=[months])[:3] == ["Dec", "Nov", "Aug"]


def test_values_on_the_rows_beside_items_shown_without_data(tmp_path):
    """Σ Values among the fields is no field of items: every region has data here."""
    region = PivotField("Region", show_items_with_no_data=True)
    path = tmp_path / "base.xlsx"
    base(path)
    with xlcraft.open(path, platform="windows") as book:
        book["Pivot"].add_pivot_table(
            SOURCE, "A3", rows=[region], values=[("Amount", "sum"), ("Num", "sum")],
            values_axis="rows", values_position=0,
        )  # fmt: skip
        assert book["Pivot"].refresh_pivot("PivotTable1").startswith("A3")


def test_one_item_makes_no_group(tmp_path):
    """Excel leaves the table as it was (Windows, by both routes) or errs (the Mac's object
    model): the capture's copies hold no group. Cells compared without the flag Excel gives a
    value's format once a table changes (``applyNumberFormat``)."""

    def plain(lines: list[str]) -> list[str]:
        return [line.replace(' applyNumberFormat="1"', "") for line in lines]

    for platform in ("windows", "mac"):
        for case in ("t_one", "t_one_menu"):
            assert not any("fieldGroup" in line for line in _recorded(platform, case))
            assert plain(_built(tmp_path, platform, rows=["Item"])) == plain(
                _recorded(platform, case)
            )
    with pytest.raises(ValueError, match="makes no group of one item"):
        _built(tmp_path, "windows", rows=[PivotField("Item", group=_hand(A=["apple"]))])
