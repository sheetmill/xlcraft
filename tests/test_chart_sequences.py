"""Charts changed, then the cells they read, saved, edited again and saved again.

Each chart method is tested alone elsewhere. Here one is followed by each kind of edit, on a chart
the session adds and on one the file holds, and every save is checked against its own cells: what
a chart caches is what its references read in the saved file.
"""

from __future__ import annotations

import functools
import re
import warnings
from collections.abc import Callable, Iterator
from pathlib import Path

import pytest
import xlio

import xlcraft
from xlcraft import ChartSeries, ErrorBars, Trendline, _chart_caches

PIVOT = Path(__file__).parent / "captures" / "windows" / "pivot_chart_refresh_excel.xlsx"
LAST = 6
CUSTOM = ErrorBars("custom", plus_values="Data!C2:C6", minus_values="Data!C2:C6")


@pytest.fixture(autouse=True)
def _quiet() -> Iterator[None]:
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", xlcraft.EditNoticeWarning)
        yield


@functools.cache
def _bases(folder: Path) -> dict[str, Path]:
    """A workbook of numbers, and the same with a chart."""
    out = {"new": folder / "new.xlsx", "stored": folder / "stored.xlsx"}
    with xlcraft.new() as book:
        sheet = book.sheets[0]
        book.rename_sheet(sheet.name, "Data")
        sheet = book["Data"]
        sheet.set_values("A1", [
            ["Region", "Sales", "Units"], ["North", 10, 1], ["South", 20, 2], ["East", 30, 3],
            ["West", 40, 4], ["Centre", None, 5],
        ])  # fmt: skip
        sheet.set_values("H1", [[25]])
        sheet.enter("B6", "=H1*2")
        book.save(out["new"])
        sheet.add_chart("J2", "column", "A1:B6", name="Held")
        book.save(out["stored"])
    return out


@pytest.fixture(scope="module")
def bases(tmp_path_factory: pytest.TempPathFactory) -> dict[str, Path]:
    return _bases(tmp_path_factory.mktemp("sequences"))


Change = Callable[[xlcraft.Workbook], object]


def _held(book: xlcraft.Workbook) -> xlcraft.ChartView:
    return next(c for c in book.charts if c.name == "Held")


def _series(book: xlcraft.Workbook, **given: object) -> None:
    book["Data"].change_chart_series(_held(book), 1, **given)  # type: ignore[arg-type]


def _adds(kind: str, data: str | None = "A1:C6", **given: object) -> Change:
    return lambda book: book["Data"].add_chart("J20", kind, data, **given)  # type: ignore[arg-type]


def _one(**given: object) -> list[ChartSeries]:
    return [ChartSeries("B2:B6", categories="A2:A6", name="=Data!B1", **given)]  # type: ignore[arg-type]


# fmt: off
# every way to add a chart
ADDED: dict[str, Change] = {
    **{f"add {kind}": _adds(kind) for kind in ("column", "bar", "line")},
    "add pie": _adds("pie", "A1:B6"),  # a pie of several series is refused
    "add scatter": _adds("scatter", "B1:C6"),
    "add along rows": _adds("column", series_in="rows"),
    "add series": _adds("column", None, series=_one()),
    "add without names": _adds("column", "B2:C6"),
    "add with a title's cell": _adds("column", title="=Data!B1"),
    "add a combination": _adds("column", None, series=[
        *_one(), ChartSeries("C2:C6", name="=Data!C1", kind="line", secondary=True),
    ]),
    "add with a trendline": _adds("column", None, series=_one(trendlines=[Trendline()])),
    "add with custom error bars": _adds("column", None, series=_one(error_bars=CUSTOM)),
    "add a line with custom error bars": _adds("column", None, series=[
        *_one(), ChartSeries("C2:C6", name="=Data!C1", kind="line", error_bars=CUSTOM),
    ]),
    "add_chart_sheet": lambda book: book.add_chart_sheet("Chart", "column", "Data!A1:C6"),
    "add a renamed chart sheet": lambda book: (
        book.add_chart_sheet("Chart", "column", "Data!A1:C6"),
        book.rename_sheet("Chart", "Shown"),
    ),
    "add two chart sheets, one deleted": lambda book: (
        book.add_chart_sheet("Chart", "column", "Data!A1:C6"),
        book.add_chart_sheet("Gone", "line", "Data!A1:C6"),
        book.delete_sheet("Gone"),
    ),
    "add with a blank label": lambda book: (
        book["Data"].enter("A4", ""),
        book["Data"].add_chart("J20", "column", "A1:C6"),
    ),
    "add with a blank name": lambda book: (
        book["Data"].enter("B1", ""), book["Data"].add_chart("J20", "column", "A1:C6"),
    ),
}
# fmt: on
# every method on a chart the sheet holds, the chart added just before or stored
CHANGED: dict[str, Change] = {
    "nothing": lambda book: None,
    "change_chart": lambda book: book["Data"].change_chart(_held(book), title="=Data!B1"),
    "set_chart_data": lambda book: book["Data"].set_chart_data(_held(book), "A1:B5"),
    "set_chart_data with a blank label": lambda book: (
        book["Data"].enter("A3", ""),
        book["Data"].set_chart_data(_held(book), "A1:B5"),
    ),
    "add_chart_series": lambda book: book["Data"].add_chart_series(
        _held(book), ChartSeries("C2:C6", name="=Data!C1")
    ),
    "change_chart_series values": lambda book: _series(book, values="C2:C6"),
    "change_chart_series name": lambda book: _series(book, name="=Data!C1"),
    "change_chart_series trendlines": lambda book: _series(book, trendlines=[Trendline()]),
    "change_chart_series error_bars": lambda book: _series(book, error_bars=CUSTOM),
    "remove_chart_series": lambda book: (
        book["Data"].add_chart_series(_held(book), ChartSeries("C2:C6", name="=Data!C1")),
        book["Data"].remove_chart_series(_held(book), 1),
    ),
    "delete_chart": lambda book: book["Data"].delete_chart(_held(book)),
    "copy_sheet": lambda book: book.copy_sheet("Data", after="Data"),
    "copy_range": lambda book: book["Data"].copy_range("I1:T18", "I40"),
    "move_range": lambda book: book["Data"].move_range("I1:T18", "I40"),
    "copy_range to a sheet": lambda book: (
        book.create_sheet("Other"),
        book["Data"].copy_range("I1:T18", "Other!I1"),
    ),
    "delete_sheet": lambda book: (
        book.create_sheet("Other"),
        book["Other"].add_chart("B2", "column", "Data!A1:C6"),
        book.delete_sheet("Other"),
    ),
}  # fmt: skip


def _enters(*cells: tuple[str, str]) -> Change:
    def edit(book: xlcraft.Workbook) -> None:
        sheet = book.sheets[0]
        for at, text in cells:
            sheet.enter(at, text)

    return edit


# each edit, what is done after the first save, and what after the second: the cells as they were
EDITS: dict[str, tuple[Change, Change, Change]] = {
    "value": (_enters(("B3", "50")), _enters(("B3", "60")), _enters(("B3", "20"))),
    "label": (_enters(("A3", "Up")), _enters(("A3", "Down")), _enters(("A3", "South"))),
    "number for a label": (
        _enters(*((f"A{r}", str(r)) for r in range(2, 7))), _enters(("A3", "Down")),
        _enters(("A3", "7")),
    ),
    "label emptied": (_enters(("A4", "")), _enters(("A6", "")), _enters(("A4", "East"))),
    "name": (_enters(("B1", "Sum")), _enters(("B1", "All")), _enters(("B1", "Sales"))),
    "amount": (_enters(("C3", "9")), _enters(("C3", "8")), _enters(("C3", "2"))),
    "formula's input": (_enters(("H1", "7")), _enters(("H1", "8")), _enters(("H1", "25"))),
    "rows inserted": (
        lambda book: book.sheets[0].insert_rows(3), _enters(("B3", "5")),
        lambda book: book.sheets[0].delete_rows(3),
    ),
    "rows deleted": (
        lambda book: book.sheets[0].delete_rows(3), _enters(("B3", "5")), _enters(("B3", "30")),
    ),
    "sheet renamed": (
        lambda book: book.rename_sheet("Data", "Figures"), _enters(("B3", "5")),
        lambda book: (book.rename_sheet("Figures", "Data"), _enters(("B3", "20"))(book)),
    ),
}  # fmt: skip


def _read(book: xlio.Workbook, reference: str) -> list[object]:
    """The cells of a reference, read one by one: its own reading, not the cache writer's."""
    sheet, _, cells = reference.rpartition("!")
    held = {(c.row, c.column): c.value for c in book.sheet(sheet.strip("'")).cells()}
    ends = [re.fullmatch(r"\$?([A-Z])\$?(\d+)", x) for x in cells.split(":")]
    places = [(int(m[2]), ord(m[1]) - 64) for m in ends if m is not None]
    (r1, c1), (r2, c2) = places[0], places[-1]
    return [held.get((r, c)) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def check(path: Path) -> int:
    """Every cache of the file's charts holds what its reference reads there; how many."""
    data, seen = path.read_bytes(), 0
    with xlio.open(path) as book:
        current = _chart_caches.Cells(data, None, None)
        for sheet in book:
            for chart in sheet.charts:
                x_values = {s.x_val.where for s in chart.series if s.x_val is not None}
                for source in _chart_caches._sources(chart):
                    reference, cache = source.reference, source.cache
                    assert reference is not None
                    last = source.where.rsplit("/", 1)[-1]
                    if "#REF!" in reference:  # its cells deleted: Excel's form holds no value
                        continue
                    assert cache is not None, source.where
                    seen += 1
                    assert isinstance(cache, xlio.NumCache | xlio.StrCache)
                    values = _read(book, reference)
                    given = {p.idx: p.text for p in cache.points}
                    if isinstance(cache, xlio.NumCache):
                        assert {k: float(t) for k, t in given.items()} == {
                            k: v for k, v in enumerate(values) if v is not None
                        }, (source.where, reference)  # fmt: skip
                    else:
                        texts = {k: f"{v:g}" if isinstance(v, float) else str(v)
                                 for k, v in enumerate(values) if v is not None}  # fmt: skip
                        assert given == texts, (source.where, reference)
                    made = _chart_caches.compute(
                        source, reference, current, visible_only=True,
                        x_values=source.where in x_values, labels=last == "cat", name=last == "tx",
                    )  # fmt: skip
                    assert made is not None
                    assert _chart_caches.same(made, cache), source.where
    return seen


def _run(base: Path, change: Change, edit: str, folder: Path, **save: object) -> list[int]:
    seen = []
    with xlcraft.open(base) as book:
        change(book)
        for n, step in enumerate(EDITS[edit]):
            step(book)
            out = folder / f"{n}.xlsx"
            book.save(out, **save)  # type: ignore[arg-type]
            seen.append(check(out))
    return seen


@pytest.mark.parametrize("edit", EDITS)
@pytest.mark.parametrize("change", ADDED)
def test_a_chart_added_follows_the_edits_after_it(
    bases: dict[str, Path], change: str, edit: str, tmp_path: Path
) -> None:
    assert all(_run(bases["new"], ADDED[change], edit, tmp_path))


@pytest.mark.parametrize("edit", EDITS)
@pytest.mark.parametrize("change", CHANGED)
@pytest.mark.parametrize("base", ["new", "stored"])
def test_a_chart_changed_follows_the_edits_after_it(
    bases: dict[str, Path], base: str, change: str, edit: str, tmp_path: Path
) -> None:
    def changed(book: xlcraft.Workbook) -> None:
        if base == "new":
            book["Data"].add_chart("J2", "column", "A1:B6", name="Held")
        CHANGED[change](book)

    seen = _run(bases[base], changed, edit, tmp_path)
    assert all(seen) == (change != "delete_chart")


@pytest.mark.parametrize("edit", EDITS)
def test_a_chart_follows_the_edits_saved_without_recalculating(
    bases: dict[str, Path], edit: str, tmp_path: Path
) -> None:
    for base, change in (("new", ADDED["add column"]), ("stored", CHANGED["nothing"])):
        assert all(_run(bases[base], change, edit, tmp_path, recalculate="off"))


@pytest.mark.parametrize("edit", EDITS)
def test_a_chart_follows_the_edits_saved_over_its_own_file(
    bases: dict[str, Path], edit: str, tmp_path: Path
) -> None:
    path = tmp_path / "own.xlsx"
    path.write_bytes(bases["new"].read_bytes())
    with xlcraft.open(path) as book:
        book["Data"].add_chart("J2", "column", "A1:C6")
        for step in EDITS[edit]:
            step(book)
            book.save()
            assert check(path)


def test_a_chart_deleted_leaves_no_change_waiting(bases: dict[str, Path], tmp_path: Path) -> None:
    """Added, its cells edited, saved or not, then deleted: the saves go on, the edits kept."""
    for saved in (False, True):
        with xlcraft.open(bases["new"]) as book:
            sheet = book["Data"]
            sheet.add_chart("J2", "column", "A1:C6")
            sheet.enter("B3", "50")
            if saved:
                book.save(tmp_path / "first.xlsx")
                sheet.enter("B3", "60")
            sheet.delete_chart(book.charts[0])
            sheet.enter("B4", "70")
            out = tmp_path / "out.xlsx"
            book.save(out)
            sheet.add_chart("J2", "line", "A1:C6")
            sheet.enter("B4", "80")
            assert sheet.values("B3:B4") == [[60 if saved else 50], [80]]
            book.save(tmp_path / "again.xlsx")
        with xlcraft.open(out) as book:
            assert not book.charts
            assert book["Data"].values("B3:B4") == [[60 if saved else 50], [70]]
        assert check(tmp_path / "again.xlsx")


def _pivot_charts(path: Path) -> list[tuple[object, ...]]:
    """Each pivot chart's labels and values, checked against its table's item rows."""
    out = []
    with xlcraft.open(path) as book:
        rows = [r for r in book["P"].values("A1:B40") if r[0] is not None and r[1] is not None]
        items = [r for r in rows if isinstance(r[1], float | int) and r[0] != "Grand Total"]
        for view in book.charts:
            assert view.pivot_table is not None
            (series,) = view.series
            assert series.cached_categories == tuple(r[0] for r in items)
            assert series.cached_values == tuple(r[1] for r in items)
            out.append((series.categories, series.cached_categories, series.cached_values))
    return out


@pytest.mark.parametrize("first", [False, True], ids=["edited first", "refreshed first"])
def test_a_pivot_chart_follows_every_refresh(first: bool, tmp_path: Path) -> None:
    """Refreshed and saved, edited again, and the source set back to what the file held."""
    with xlcraft.open(PIVOT) as book:
        north = book["Data"].values("A2:C2")[0]
    seen = []
    with xlcraft.open(PIVOT) as book:
        if first:
            book.refresh_pivots()
            book.save(tmp_path / "before.xlsx")
        for n, (label, amount) in enumerate((("New", 500), ("Other", 700), (north[0], north[2]))):
            book["Data"].set_values("A2", [[label]])
            book["Data"].set_values("C2", [[amount]])
            book.refresh_pivots()
            out = tmp_path / f"{n}.xlsx"
            book.save(out)
            seen.append(_pivot_charts(out))
    assert all(seen)
    assert seen[0] != seen[1] != seen[2]
    with xlcraft.open(PIVOT) as book:  # as the file refreshed alone
        book["Data"].set_values("A2", [north])
        book.refresh_pivots()
        book.save(tmp_path / "alone.xlsx")
    assert seen[2] == _pivot_charts(tmp_path / "alone.xlsx")
