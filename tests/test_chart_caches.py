"""Charts' caches at a save: written again where an edit reaches them, kept everywhere else."""

from __future__ import annotations

import re
import warnings
import zipfile
from pathlib import Path

import pytest

import xlcraft
from xlcraft import _chart_caches, _chart_refs
from xlcraft._viewer import Viewer

CAPTURES = Path(__file__).parent / "captures"
# Excel's save of a workbook with charts on S, Other and a chart sheet, every cache Excel's own
BASE = CAPTURES / "windows" / "chart_structure_excel.xlsx"
# Excel's save of a workbook with a pivot table and charts of it
PIVOT = CAPTURES / "windows" / "pivot_chart_refresh_excel.xlsx"


def _parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist() if n.startswith("xl/charts/")}


def _values(path: Path, part: str) -> list[list[str]]:
    data = _parts(path)[part].decode()
    caches = re.findall(r"<c:val>.*?</c:val>", data, re.S)
    return [re.findall(r"<c:v>([^<]*)</c:v>", c) for c in caches]


def test_an_edit_of_a_cell_a_series_reads_writes_its_cache_again(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE) as book:
        book["S"].set("B3", 99)
        book.save(out)
    before, after = _values(BASE, "xl/charts/chart1.xml"), _values(out, "xl/charts/chart1.xml")
    assert before[0][1] == "2"
    assert after[0] == [before[0][0], "99", *before[0][2:]]
    assert after[1] == before[1]  # the other series reads column C


def test_an_edit_no_series_reads_keeps_every_chart_part(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE) as book:
        book["S"].set("Z99", 1)
        book.save(out)
    assert _parts(out) == _parts(BASE)


def test_a_series_read_through_a_defined_name_keeps_its_cache(tmp_path):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    with zipfile.ZipFile(BASE) as z:
        parts = {i.filename: z.read(i) for i in z.infolist()}
    chart = parts["xl/charts/chart1.xml"].decode()
    assert chart.count("<c:f>S!$B$2:$B$10</c:f>") == 1
    parts["xl/charts/chart1.xml"] = chart.replace(
        "<c:f>S!$B$2:$B$10</c:f>", "<c:f>Book!North</c:f>"
    ).encode()
    workbook = parts["xl/workbook.xml"].decode()
    named = '<definedNames><definedName name="North">S!$B$2:$B$10</definedName></definedNames>'
    if "<definedNames>" in workbook:
        workbook = workbook.replace("<definedNames>", named.removesuffix("</definedNames>"))
    else:
        workbook = workbook.replace("</sheets>", "</sheets>" + named)
    parts["xl/workbook.xml"] = workbook.encode()
    with zipfile.ZipFile(base, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    said: list[xlcraft.Notice] = []
    with xlcraft.open(base, on_notice=said.append) as book:
        book["S"].set("B3", 99)
        book.save(out)
    assert _values(out, "xl/charts/chart1.xml")[0] == _values(base, "xl/charts/chart1.xml")[0]
    kept = [n for n in said if n.code == "chart.cache_kept"]
    assert len(kept) == 1
    assert kept[0].sheet == "S"
    assert kept[0].outcome == "kept"
    assert "Chart 1" in kept[0].message


def test_a_pivot_chart_is_written_from_its_table_after_a_refresh(tmp_path):
    """Excel's form (capture pivot_chart_refresh): the items' caches without the grand total row,
    which the references span, and the name cached as Total."""
    base = Path(__file__).parent / "captures" / "windows" / "pivot_chart_refresh_excel.xlsx"
    out = tmp_path / "out.xlsx"
    with xlcraft.open(base, on_notice="ignore") as book:
        book["Data"].set("A2", "Central")
        book.refresh_pivots()
        book.save(out)
    for part in ("xl/charts/chart1.xml", "xl/charts/chart2.xml"):
        data = _parts(out)[part].decode()
        assert re.findall(r"<c:f>([^<]*)</c:f>", data) == ["P!$B$3", "P!$A$4:$A$9", "P!$B$4:$B$9"]
        assert re.findall(r'<c:ptCount val="(\d+)"/>', data) == ["1", "5", "5"]
        assert "<c:v>Total</c:v>" in data
        assert "<c:v>Central</c:v>" in data


def _saved_as(part: bytes, file: str) -> bytes:
    """A pivot chart's part with the file's name a save writes into its source."""
    new, count = re.subn(rb"(<c:pivotSource><c:name>\[)[^\]]*", rb"\g<1>" + file.encode(), part)
    assert count == 1
    return new


def test_a_pivot_chart_keeps_its_parts_where_no_edit_reaches_its_table(tmp_path):
    base = Path(__file__).parent / "captures" / "windows" / "pivot_chart_refresh_excel.xlsx"
    out = tmp_path / "out.xlsx"
    with xlcraft.open(base, on_notice="ignore") as book:
        book["Data"].set("Z99", 1)
        book.refresh_pivots()
        book.save(out)
    assert _parts(out) == {k: _saved_as(v, "out.xlsx") for k, v in _parts(base).items()}


def test_a_pivot_chart_of_a_shape_not_captured_keeps_its_caches(tmp_path):
    """No capture shows Excel's form for two values without the grand total row: kept, reported."""
    import datetime as dt

    from capture.pivot_whole import _add_pivot_charts

    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    with xlcraft.new(now=dt.datetime(2026, 12, 17, 9, 0)) as book:
        book["Sheet1"].set_values(
            "A1", [["Region", "Amount"], ["North", 1], ["South", 2], ["East", 3], ["West", 4]]
        )
        book.create_sheet("P")
        book["P"].add_pivot_table(
            "Sheet1!A1:B5", "A3", rows=["Region"],
            values=[("Amount", "sum"), ("Amount", "count")], name="PT",
            grand_totals_for_columns=False,
        )  # fmt: skip
        book.save(base)
    _add_pivot_charts(base, [("P", "PT", "P", 5, 8, 4, 10)], "base.xlsx")
    said: list[xlcraft.Notice] = []
    with xlcraft.open(base, on_notice=said.append) as book:
        book["Sheet1"].set("B2", 10)
        book.refresh_pivots()
        book.save(out)
    kept_part = _saved_as(_parts(base)["xl/charts/chart1.xml"], "out.xlsx")
    assert _parts(out)["xl/charts/chart1.xml"] == kept_part
    kept = [n for n in said if n.code == "chart.cache_kept"]
    assert [(n.sheet, n.count) for n in kept] == [("P", 1)]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("suite", ["chart_shapes", "chart_cache_formats"])
def test_every_cache_excel_wrote_is_computed_from_its_cells(suite: str, platform: str) -> None:
    """Without an edit: an edit's replay rewrites only the caches it reaches."""
    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    data = (folder / f"{suite}_excel{suffix}.xlsx").read_bytes()
    held = [c for charts in _chart_refs.shown(data).values() for c in charts]
    sources = [(c, s) for c in held for s in _chart_caches._sources(c)]
    references = [s.reference for _, s in sources if s.reference is not None]
    at_once = _chart_caches.Cells(data, None, Viewer.of(platform), references)
    one_by_one = _chart_caches.Cells(data, None, Viewer.of(platform))
    for chart, source in sources:
        assert source.reference is not None
        for cells in (at_once, one_by_one):
            made = _chart_caches.compute(
                source, source.reference, cells, visible_only=chart.plot_vis_only is not False,
                name=source.where.endswith("/tx"),
            )  # fmt: skip
            assert _chart_caches.same(made, source.cache), (source.reference, made, source.cache)
    assert len(sources) >= 20


@pytest.mark.parametrize("date1904", [False, True])
def test_dates_read_among_labels_count_from_the_workbook_s_first_day(
    date1904: bool, tmp_path: Path
) -> None:
    path, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [["Day", "Units"], ["first", 1], [1000, 2], ["last", 3]])
        sheet.format("A3", number_format="yyyy-mm-dd")
        sheet.add_chart("D1", "column", "A1:B4")
        book.save(path)
    if date1904:
        with zipfile.ZipFile(path) as z:
            parts = {n: z.read(n) for n in z.namelist()}
        part = parts["xl/workbook.xml"]
        parts["xl/workbook.xml"] = re.sub(rb"<workbookPr", b'<workbookPr date1904="1"', part)
        with zipfile.ZipFile(path, "w") as z:
            for name, data in parts.items():
                z.writestr(name, data)
    with xlcraft.open(path) as book:
        assert book.date1904 is date1904
        book["Sheet1"].set("A2", "new")
        book.save(out)
    with xlcraft.open(out) as book:
        labels = book.charts[0].series[0].cached_categories
    assert labels == ("new", "1906-09-27" if date1904 else "1902-09-26", "last")


@pytest.mark.parametrize("path", [BASE, PIVOT], ids=["charts", "pivot charts"])
def test_closing_lets_go_of_the_file_as_opened(path: Path, tmp_path: Path) -> None:
    """Kept from the first edit through the saves, which compare with it, and not after."""
    book = xlcraft.open(path)
    assert book._opened is None
    sheet = book.sheets[0]
    sheet.enter("A2", "Other")
    for name in ("one.xlsx", "two.xlsx"):
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", xlcraft.EditNoticeWarning)
            book.save(tmp_path / name)
        assert book._opened == path.read_bytes()
    book.close()
    assert book._opened is None

    def edit() -> None:
        sheet.enter("A2", "North")

    # what reads it, and what comes before: each refused as any use of a closed workbook is
    reads = [
        lambda: book.save(tmp_path / "three.xlsx"),
        book.recalculate,
        book.refresh_pivots,
        edit,
    ]
    if path == PIVOT:
        reads.append(lambda: book["P"].delete_pivot_table("PT"))
    for read in reads:
        with pytest.raises(ValueError, match="the workbook is closed"):
            read()
    book.close()
