"""The area, doughnut, radar and stock charts: made by Sheet.add_chart, and changed.

Their parts are xlio's chart templates, Excel for Windows' Insert > Chart for each (xlio's capture
``chart_kinds``); their changes those xlio's captures ``chart_kind_changes`` and
``chart_kind_labels`` record. The ranges are those of ``capture.chart_kinds_insert``'s base.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest

import xlcraft
from xlcraft import ChartAxis, DataLabels

BASE = Path(__file__).parent / "captures" / "chart_kinds_insert_base.xlsx"
# a range of each kind, two series where the kind takes them
RANGES = {"column": "A1:C8", "bar": "A1:C8", "line": "A1:C8", "pie": "A50:A55",
          "scatter": "A1:C8", "area": "A1:C8", "doughnut": "A50:A55", "radar": "A1:C8",
          "stock": "A77:D81"}  # fmt: skip
NEW = ("area", "doughnut", "radar", "stock")


def _part(path: Path) -> str:
    with zipfile.ZipFile(path) as z:
        (name,) = [n for n in z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n)]
        return z.read(name).decode()


def _made(tmp_path: Path, kind: str, ref: str | None = None, **options: object) -> tuple[
    str, xlcraft.ChartView
]:  # fmt: skip
    out = tmp_path / f"{kind}.xlsx"
    with xlcraft.open(BASE) as book:
        book["Data"].add_chart("K2", kind, ref or RANGES[kind], **options)  # type: ignore[arg-type]
        book.save(out)
    with xlcraft.open(out) as book:
        (view,) = book.charts
    return _part(out), view


@pytest.mark.parametrize("kind", NEW)
def test_each_new_kind_is_made_modeled_and_read_back(kind: str, tmp_path: Path) -> None:
    part, view = _made(tmp_path, kind)
    assert view.kind == kind
    assert view.modeled, view.reasons
    assert len(view.series) == {"doughnut": 1, "stock": 3}.get(kind, 2)
    element = {"doughnut": "doughnutChart", "stock": "stockChart"}.get(kind, f"{kind}Chart")
    assert f"<c:{element}>" in part


@pytest.mark.parametrize("legend", ["auto", None, "right"])
@pytest.mark.parametrize("kind", list(RANGES))
def test_legend_none_writes_no_legend_on_every_kind(kind: str, legend: str | None,
                                                    tmp_path: Path) -> None:  # fmt: skip
    """A pie's, a doughnut's and a stock chart's templates hold a legend: ``None`` removes it."""
    part, view = _made(tmp_path, kind, legend=legend)
    found = re.findall(r'<c:legendPos val="(\w+)"/>', part)
    top = kind == "radar"  # a radar chart's at the top (capture chart_kinds_insert)
    assert found == {"auto": ["t" if top else "b"], None: [], "right": ["r"]}[legend]
    assert ("<c:legend>" in part) == (legend is not None)
    auto = "top" if top else "bottom"
    assert view.legend == {"auto": auto, None: None, "right": "right"}[legend]


@pytest.mark.parametrize("hole", [None, 10, 50, 75, 90])
def test_a_doughnut_s_hole(hole: int | None, tmp_path: Path) -> None:
    part, _ = _made(tmp_path, "doughnut", hole_size=hole)
    assert f'<c:holeSize val="{hole or 75}"/>' in part


def test_a_hole_is_a_doughnut_s_from_10_to_90() -> None:
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        for wrong in (5, 95, 50.5, True):
            with pytest.raises(ValueError, match="10 to 90"):
                sheet.add_chart("K20", "doughnut", "A50:A55", hole_size=wrong)  # type: ignore[arg-type]
        with pytest.raises(ValueError, match="no hole"):
            sheet.add_chart("K20", "pie", "A50:A55", hole_size=75)
        assert book.charts == ()


def test_the_doughnut_s_hole_is_written(tmp_path: Path) -> None:
    part, _ = _made(tmp_path, "doughnut")
    assert '<c:holeSize val="75"/>' in part


def test_a_stock_chart_takes_three_series() -> None:
    with xlcraft.open(BASE) as book:
        with pytest.raises(xlcraft.RefusedError, match="three series") as e:
            book["Data"].add_chart("K2", "stock", "A1:C8")
        assert e.value.code == "chart.data"
        assert book.charts == ()


# xlio's capture chart_insert_bare (copied unchanged): its base's stock blocks, on the same cells
_BARE = {"stock_values_only": "B68:D71", "stock_values_headed": "B67:D71",
         "stock_numbers": "A79:D83", "stock_numbers_headed": "A85:D89"}  # fmt: skip


def _bare_book(path: Path) -> None:
    import datetime as dt

    prices = [(12, 8, 10), (14, 9, 13), (13, 10, 11), (15, 11, 14)]  # high, low, close
    with xlcraft.new() as book:
        book.rename_sheet("Sheet1", "Data")
        sheet = book["Data"]
        sheet.set_values("A67", [["Date", "High", "Low", "Close"]] + [
            [dt.datetime(2026, 1, 5 + k), *p] for k, p in enumerate(prices)
        ])  # fmt: skip
        sheet.format("A68:A71", number_format="yyyy-mm-dd")
        sheet.set_values("B79", [["High", "Low", "Close"]])
        sheet.set_values("A80", [[k + 1, *p] for k, p in enumerate(prices)])
        sheet.set_values("A85", [["Day", "High", "Low", "Close"]])
        sheet.set_values("A86", [[k + 1, *p] for k, p in enumerate(prices)])
        book.save(path)


def _bare_excel(folder: str) -> dict[str, str | None]:
    """Each stock case's chart part as Excel saved it; ``None`` where it refused the range or
    saved no chart."""
    path = Path(__file__).parent / "captures" / "xlio" / folder / "chart_insert_bare.tsv"
    out: dict[str, str | None] = {}
    for line in path.read_text("utf-8").splitlines():
        part = line.split("\t", 3)
        if part[0] in _BARE and part[0] not in out:
            out[part[0]] = None
        if part[0] in _BARE and part[1:3] == ["part", "xl/charts/chart1.xml"]:
            out[part[0]] = part[3]
    return out


def _axis_of(xml: str) -> tuple[list[str], str, list[str]]:
    """A part's references, its category axis's element and its number formats there."""
    axis = re.search(r"<c:(catAx|dateAx)>(.*?)</c:\1>", xml)
    assert axis is not None
    return (re.findall(r"<c:f>([^<]+)</c:f>", xml), axis[1],
            re.findall(r'<c:numFmt formatCode="([^"]*)"', axis[2]))  # fmt: skip


@pytest.mark.parametrize(("folder", "platform"), [("windows", "windows"), ("", "mac")])
def test_stock_charts_without_dates_are_made_or_refused_as_excel_does(
    folder: str, platform: str, tmp_path: Path
) -> None:
    """Values alone, a column of plain numbers under a blank top-left cell: made, with Excel's
    text axis. Numbers under a header row: read as a fourth series and refused, as Excel refuses
    the range (Windows' message; the Mac saves no chart)."""
    excel = _bare_excel(folder)
    assert set(excel) == set(_BARE)
    base = tmp_path / "bare.xlsx"
    _bare_book(base)
    for case, cells in _BARE.items():
        out = tmp_path / f"{case}.xlsx"
        with xlcraft.open(base, platform=platform) as book:  # type: ignore[arg-type]
            theirs = excel[case]
            if theirs is None:
                with pytest.raises(xlcraft.RefusedError, match="read as a series") as e:
                    book["Data"].add_chart("K2", "stock", cells)
                assert e.value.code == "chart.data"
                continue
            book["Data"].add_chart("K2", "stock", cells)
            book.save(out)
        assert _axis_of(_part(out)) == _axis_of(theirs), case


@pytest.mark.parametrize("kind", ["pie", "doughnut"])
def test_a_pie_or_doughnut_of_several_series_colors_each_by_point(
    kind: str, tmp_path: Path
) -> None:
    """Each ring as Excel colors it (capture chart_kinds_insert's doughnuts, both platforms)."""
    part, view = _made(tmp_path, kind, "A1:C8")
    assert len(view.series) == 2
    for ring in re.findall(r"<c:ser>.*?</c:ser>", part):
        assert ring.count("<c:dPt>") == 7
        assert re.findall(r'<c:dPt><c:idx val="0"/>.*?schemeClr val="(\w+)"', ring)[0] == "accent1"


@pytest.mark.parametrize(
    ("kind", "options", "error", "match"),
    [("radar", {"grouping": "stacked"}, ValueError, "no grouping"),
     ("doughnut", {"grouping": "stacked"}, ValueError, "no grouping"),
     ("radar", {"markers": True}, xlcraft.UnsupportedError, "markers"),
     ("area", {"gap_width": 50}, ValueError, "gap width"),
     ("doughnut", {"value_axis": ChartAxis(major_gridlines=True)}, ValueError, "no value_axis"),
     ("area", {"value_axis": ChartAxis(max=10)}, xlcraft.UnsupportedError, "max=10"),
     ("stock", {"category_axis": ChartAxis(deleted=True)}, xlcraft.UnsupportedError, "deleted"),
     ("doughnut", {"data_labels": DataLabels(value=True)}, xlcraft.UnsupportedError, "position"),
     ("area", {"data_labels": DataLabels(value=True, position="center")},
      xlcraft.UnsupportedError, "position")],
)  # fmt: skip
def test_what_the_new_kinds_have_not_or_no_capture_records_is_refused(
    kind: str, options: dict[str, object], error: type[Exception], match: str
) -> None:
    with xlcraft.open(BASE) as book:
        with pytest.raises(error, match=match):
            book["Data"].add_chart("K2", kind, RANGES[kind], **options)  # type: ignore[arg-type]
        assert book.charts == ()


@pytest.mark.parametrize(
    ("grouping", "stored"), [("stacked", "stacked"), ("percent_stacked", "percentStacked")]
)
def test_a_stacked_area_chart_is_made(grouping: str, stored: str, tmp_path: Path) -> None:
    """As Insert > Chart's stacked and 100% stacked areas (xlio's captures chart_kind_changes,
    ``area_stacked``, and chart_insert_percent: the value axis in percent)."""
    part, view = _made(tmp_path, "area", grouping=grouping)
    assert f'<c:grouping val="{stored}"/>' in part
    assert view.grouping == grouping
    assert ('formatCode="0%"' in part) == (grouping == "percent_stacked")


@pytest.mark.parametrize("kind", ["area", "radar", "stock"])
def test_data_labels_and_gridlines_on_the_new_kinds(kind: str, tmp_path: Path) -> None:
    part, _ = _made(tmp_path, kind, data_labels=DataLabels(value=True),
                    value_axis=ChartAxis(major_gridlines=False))  # fmt: skip
    assert '<c:showVal val="1"/>' in part
    assert "<c:dLblPos" not in part  # Excel's own place
    assert "<c:majorGridlines" not in part


@pytest.mark.parametrize("kind", NEW)
def test_the_new_kinds_are_changed_as_recorded(kind: str, tmp_path: Path) -> None:
    out = tmp_path / "changed.xlsx"
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        name = sheet.add_chart("K2", kind, RANGES[kind])
        book.save(out)
    with xlcraft.open(out) as book:
        sheet = book["Data"]
        sheet.change_chart(name, title="Sales", legend="top")
        if kind != "doughnut":
            sheet.change_chart(name, value_axis=ChartAxis(major_gridlines=False),
                               data_labels=DataLabels(value=True))  # fmt: skip
        refused: dict[str, object] = (
            {"data_labels": DataLabels(value=True)} if kind == "doughnut"
            else {"grouping": "stacked"}
        )  # fmt: skip
        with pytest.raises(xlcraft.UnsupportedError, match=r"data labels shown|grouping"):
            sheet.change_chart(name, **refused)  # type: ignore[arg-type]
        book.save(out)
    part = _part(out)
    assert '<c:legendPos val="t"/>' in part
    assert "Sales" in part
    if kind != "doughnut":
        assert '<c:showVal val="1"/>' in part
        assert "<c:majorGridlines" not in part


def test_a_stock_chart_keeps_three_series() -> None:
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        name = sheet.add_chart("K2", "stock", "A77:D81")
        with pytest.raises(xlcraft.UnsupportedError, match="removed"):
            sheet.remove_chart_series(name, 2)
        with pytest.raises(xlcraft.RefusedError, match="three"):
            sheet.set_chart_data(name, "A77:C81")
        sheet.set_chart_data(name, "A83:D87")
        (view,) = book.charts
        assert [s.categories for s in view.series] == ["Data!$A$84:$A$87"] * 3


@pytest.mark.parametrize("kind", NEW)
def test_a_chart_sheet_of_each_new_kind(kind: str, tmp_path: Path) -> None:
    out = tmp_path / "sheet.xlsx"
    with xlcraft.open(BASE) as book:
        book.add_chart_sheet("Chart1", kind, f"Data!{RANGES[kind]}", legend=None)
        book.save(out)
    with xlcraft.open(out) as book:
        (view,) = book.charts
        assert (view.sheet, view.kind, view.legend, view.modeled) == ("Chart1", kind, None, True)
    assert "<c:legend>" not in _part(out)


# What Excel writes that xlcraft does not (CAPTURING.md, "Known deviations"): a stock chart's
# lines 3 points wide (``38100``) where the template, as xlio's capture chart_kinds recorded it, has
# 2.25; and on the Mac a doughnut's hole, 50 by its route (its menu has no doughnut: the Pie item's
# chart given the type), where an operation is Windows' (Insert's 75) on both platforms
_LINES = (r'[-+]<a:ln w="(28575|38100)" cap="rnd">',)
_HOLE = (r'[-+]<c:holeSize val="(75|50)"/></c:doughnutChart>',)


def _known(case: str, platform: str) -> tuple[str, ...]:
    """The patterns of the lines in which Excel's part may differ from ours, for the case.

    Besides these, Excel for Mac's doughnut of several series has no title element: the Pie
    item's chart given the doughnut type through AppleScript loses it where its series have names
    (its pie of two series keeps one: xlio's capture chart_insert_axis), which the capture
    test allows apart.
    """
    kind = case.partition("_")[0]
    return (_HOLE if kind == "doughnut" and platform == "mac" else ()) + (
        _LINES if kind == "stock" else ()
    )


def _title_lines(xml: str) -> set[str]:
    """The lines of the chart's title element, as :func:`_lines` splits them."""
    found = re.search(r"<c:title>.*?</c:title>", xml)
    return set() if found is None else {f"-{line}" for line in _lines(found[0]) if line}


def _excel_parts(folder: str, suite: str) -> dict[str, str]:
    from capture.chart_kinds_insert import unescaped

    out = {}
    for line in (
        (Path(__file__).parent / "captures" / folder / f"{suite}.tsv")
        .read_text("utf-8")
        .splitlines()
    ):
        part = line.split("\t", 4)
        if len(part) == 5 and part[1] == "xml":
            out[part[0]] = unescaped(part[4])
    return out


_RANDOM = re.compile(r'((?:axId|crossAx) val=")\d+"|(uniqueId val=")\{[^"]*\}"')


def _lines(xml: str) -> list[str]:
    return re.sub(r"(<[^/])", r"\n\1", _RANDOM.sub(lambda m: (m[1] or m[2]) + '#"', xml)).split(
        "\n"
    )


@pytest.mark.parametrize(("platform", "folder", "suite"), [
    ("windows", "windows", "chart_kinds_insert"), ("mac", "", "chart_kinds_insert_mac"),
])  # fmt: skip
def test_the_new_kinds_are_inserted_as_excel_inserts_them(
    platform: str, folder: str, suite: str, tmp_path: Path
) -> None:
    """Capture chart_kinds_insert: each case's chart part, whole, against Excel's.

    Every case matches Excel's part but for its known differences, a doughnut of several rings
    included.
    """
    import difflib

    from capture.chart_kinds_insert import cases

    excel = _excel_parts(folder, suite)
    assert set(excel) == set(cases())
    for case, (cells, kind) in cases().items():
        out = tmp_path / f"{case}.xlsx"
        with xlcraft.open(BASE, platform=platform) as book:  # type: ignore[arg-type]
            book["Data"].add_chart("K2", kind, cells)
            book.save(out)
        diff = [
            d for d in difflib.unified_diff(_lines(_part(out)), _lines(excel[case]), lineterm="",
                                            n=0)
            if d[:1] in "+-" and d[:3] not in ("+++", "---")
        ]  # fmt: skip
        known = _known(case, platform)
        if platform == "mac" and kind == "doughnut" and excel[case].count("<c:ser>") > 1:
            untitled = _title_lines(_part(out))  # the Mac's route (_known), where it drops it
            if untitled <= set(diff):
                diff = [d for d in diff if d not in untitled]
        assert all(any(re.fullmatch(k, d) for k in known) for d in diff), (case, diff)
        assert bool(diff) == bool(known), (case, "a known difference is gone")


@pytest.mark.parametrize("folder", ["windows", ""])
def test_the_new_kinds_open_in_excel_as_written(folder: str) -> None:
    """Capture chart_kinds_open: Excel opens the workbook without a repair (Windows refuses one)
    and saves its ten charts' series, names and caches as xlcraft wrote them."""
    from capture.chart_read import rows

    from tests.test_captures import _chart_rows

    name = "chart_kinds_open.tsv" if folder else "chart_kinds_open_mac.tsv"
    tsv = Path(__file__).parent / "captures" / folder / name
    saved = [line.split("\t", 1)[1] for line in tsv.read_text("utf-8").splitlines()[1:]
             if line.startswith("saved\t")]  # fmt: skip
    assert saved != ["not saved"]
    ours = set(_chart_rows(rows(Path(__file__).parent / "captures" / "chart_kinds_open_base.xlsx")))
    assert ours == set(_chart_rows(saved))
    assert len({r.split("\t")[0] for r in ours}) == 10
