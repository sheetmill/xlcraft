"""Sheet.add_chart: Insert > Chart's chart of a range, its arguments, and what it refuses."""

from __future__ import annotations

from pathlib import Path

import pytest

import xlcraft

BASE = Path(__file__).parent / "captures" / "chart_data_rule_base.xlsx"  # Data!A1:C8: two series


def _one(book: xlcraft.Workbook) -> xlcraft.ChartView:
    (view,) = book.charts
    return view


@pytest.mark.parametrize("kind", ["column", "bar", "line", "pie", "scatter"])
def test_each_kind_is_made_and_read_back(kind: str, tmp_path: Path) -> None:
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE) as book:
        assert book["Data"].add_chart("K2", kind, "A1:C8") == "Chart 1"
        book.save(out)
    with xlcraft.open(out) as book:
        view = _one(book)
        assert (view.kind, view.name, view.anchor) == (kind, "Chart 1", "K2:R16")
        assert [s.position for s in view.series] == [1, 2]
        assert view.modelled, view.reasons


def test_grouping_title_legend_size_and_name(tmp_path: Path) -> None:
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        sheet.add_chart(
            "K2", "column", "A1:C8", grouping="stacked", title="Sales", legend="right",
            width=180, height=108, name="Sales chart",
        )  # fmt: skip
        sheet.add_chart("K20", "line", "A1:C8", title="Data!A1", legend=None)
        sheet.add_chart("K40", "bar", "A1:C8", title=None, series_in="rows")
        book.save(out)
    with xlcraft.open(out) as book:
        first, second, third = book.charts
    assert (first.name, first.grouping, first.title, first.legend) == (
        "Sales chart", "stacked", "Sales", "right",
    )  # fmt: skip
    assert first.anchor == "K2:N9"  # half the size
    assert (second.title, second.legend, second.grouping) == ("Data!$A$1", None, "standard")
    assert third.title is None
    assert len(third.series) == 7  # a series a row


def test_one_series_has_no_legend_by_default() -> None:
    with xlcraft.open(BASE) as book:
        book["Data"].add_chart("K2", "column", "A1:B8")
        assert _one(book).legend is None


@pytest.mark.parametrize(
    ("args", "error"),
    [
        (("K2", "area", "A1:C8"), ValueError),
        (("K2", "pie", "A1:C8", {"grouping": "stacked"}), ValueError),
        (("K2", "line", "A1:C8", {"grouping": "clustered"}), ValueError),
        (("K2", "column", "A1:C8", {"legend": "top_right"}), ValueError),
        (("K2", "column", "A1:C8", {"width": 0}), ValueError),
        (("K2", "column", "A1:B4,A6:B8"), xlcraft.RefusedError),
        (("K2", "column", "Z1:Z9"), xlcraft.RefusedError),
        (("K2", "column", "A42:C46"), xlcraft.UnsupportedError),  # numbers alone: no names
        (("K2", "bar", "A1:C8", {"grouping": "stacked"}), xlcraft.UnsupportedError),
    ],
)
def test_what_is_refused_changes_nothing(args: tuple, error: type[Exception]) -> None:
    *given, extra = args if isinstance(args[-1], dict) else (*args, {})
    with xlcraft.open(BASE) as book:
        with pytest.raises(error) as caught:
            book["Data"].add_chart(*given, **extra)
        if isinstance(caught.value, xlcraft.EditError):
            assert caught.value.code in ("chart.data", "chart.kind")
        assert book.charts == ()


def test_a_name_the_sheet_has_is_refused() -> None:
    with xlcraft.open(BASE) as book:
        book["Data"].add_chart("K2", "column", "A1:C8", name="Mine")
        with pytest.raises(ValueError, match="has a chart named"):
            book["Data"].add_chart("K20", "column", "A1:C8", name="mine")
        assert book["Data"].add_chart("K20", "column", "A1:C8") == "Chart 2"


def test_a_pie_of_one_series_has_its_legend_by_default() -> None:
    """A pie's legend lists its points (capture chart_data_rule_more, both platforms)."""
    with xlcraft.open(BASE) as book:
        book["Data"].add_chart("K2", "pie", "A1:B8")
        assert _one(book).legend == "bottom"
