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


def test_a_doughnut_has_insert_s_hole() -> None:
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        sheet.add_chart("K2", "doughnut", "A50:A55", hole_size=75)
        with pytest.raises(xlcraft.UnsupportedError, match="hole_size=50") as e:
            sheet.add_chart("K20", "doughnut", "A50:A55", hole_size=50)
        assert e.value.code == "chart.feature"
        for wrong in (5, 95, 50.5, True):
            with pytest.raises(ValueError, match="10 to 90"):
                sheet.add_chart("K20", "doughnut", "A50:A55", hole_size=wrong)  # type: ignore[arg-type]
        with pytest.raises(ValueError, match="no hole"):
            sheet.add_chart("K20", "pie", "A50:A55", hole_size=75)
        assert len(book.charts) == 1


def test_the_doughnut_s_hole_is_written(tmp_path: Path) -> None:
    part, _ = _made(tmp_path, "doughnut")
    assert '<c:holeSize val="75"/>' in part


def test_a_stock_chart_takes_three_series() -> None:
    with xlcraft.open(BASE) as book:
        with pytest.raises(xlcraft.RefusedError, match="three") as e:
            book["Data"].add_chart("K2", "stock", "A1:C8")
        assert e.value.code == "chart.data"
        assert book.charts == ()


def test_a_doughnut_of_several_series_is_refused_until_its_rings_are_written() -> None:
    with xlcraft.open(BASE) as book:
        with pytest.raises(xlcraft.UnsupportedError, match="doughnut of 2 series") as e:
            book["Data"].add_chart("K2", "doughnut", "A1:C8")
        assert e.value.code == "chart.feature"
        assert book.charts == ()


@pytest.mark.parametrize(
    ("kind", "options", "error", "match"),
    [("radar", {"grouping": "stacked"}, ValueError, "no grouping"),
     ("doughnut", {"grouping": "stacked"}, ValueError, "no grouping"),
     ("area", {"grouping": "percent_stacked"}, xlcraft.UnsupportedError, "percent stacked"),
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


def test_a_stacked_area_chart_is_made(tmp_path: Path) -> None:
    """As Insert > Chart's stacked area (xlio's capture chart_kind_changes, ``area_stacked``)."""
    part, view = _made(tmp_path, "area", grouping="stacked")
    assert '<c:grouping val="stacked"/>' in part
    assert view.grouping == "stacked"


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


# What Excel writes that xlcraft does not yet, by the capture's cases (CAPTURING.md, "Known
# deviations"; each needs a setter xlio has not): the category axis as Insert > Chart makes it of
# its categories (a date axis of dates in their format, no number format without text labels, a
# text axis for a stock chart of text labels; the templates' axis is that of their own range), a
# doughnut's color for each point past the template's three, and a stock chart's lines 3 points
# wide (``38100``) where the template, as xlio's capture chart_kinds recorded it, has 2.25
_AXIS = (
    r"[-+]<c:(catAx|dateAx)>",
    r'[-+]<c:numFmt formatCode="[^"]*" sourceLinked="1"/>',
    r'[-+]<c:lblAlgn val="ctr"/>',
    r'[-+]<c:noMultiLvlLbl val="0"/></c:catAx>',
    r'[-+]<c:baseTimeUnit val="days"/></c:dateAx>',
    r'[-+]<c:majorTickMark val="(none|out)"/>',
)
_POINTS = (
    r"\+<c:dPt>",
    r'\+<c:idx val="\d+"/>',
    r'\+<c:bubble3D val="0"/>',
    r"\+<c:spPr>",
    r"\+<a:solidFill>",
    r'\+<a:schemeClr val="\w+"/></a:solidFill>',
    r'\+<a:ln w="19050">',
    r'\+<a:schemeClr val="lt1"/></a:solidFill></a:ln>',
    r"\+<a:effectLst/></c:spPr></c:dPt>",
    r'[-+]<a:pPr( rtl="0")?>',
)
_LINES = (r'[-+]<a:ln w="(28575|38100)" cap="rnd">',)
_NO_LABELS = ("numbers_only", "one_row", "one_column", "numbers_first")


# Excel for Mac's menu has no doughnut: the Pie item's chart given the type has a hole of 50, where
# an operation is Windows' (Insert's 75) on both platforms
_HOLE = (r'[-+]<c:holeSize val="(75|50)"/></c:doughnutChart>',)


def _known(case: str, platform: str) -> tuple[str, ...]:
    """The patterns of the lines in which Excel's part may differ from ours, for the case."""
    kind, _, shape = case.partition("_")
    out: tuple[str, ...] = _HOLE if kind == "doughnut" and platform == "mac" else ()
    if kind in ("area", "radar") and (shape in _NO_LABELS or shape == "dates_first"):
        out += _AXIS
    if kind == "doughnut" and shape in ("one_row", "one_column"):
        out += _POINTS
    if kind == "stock":
        out += _LINES + (_AXIS if shape == "days" else ())
    return out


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

    A doughnut of several series is refused (each further ring is colored by point, which xlio
    does not write yet); every other case matches Excel's part but for its known differences.
    """
    import difflib

    from capture.chart_kinds_insert import cases

    excel = _excel_parts(folder, suite)
    assert set(excel) == set(cases())
    for case, (cells, kind) in cases().items():
        out = tmp_path / f"{case}.xlsx"
        with xlcraft.open(BASE, platform=platform) as book:  # type: ignore[arg-type]
            if kind == "doughnut" and excel[case].count("<c:ser>") > 1:
                with pytest.raises(xlcraft.UnsupportedError, match="further series"):
                    book["Data"].add_chart("K2", kind, cells)
                continue
            book["Data"].add_chart("K2", kind, cells)
            book.save(out)
        diff = [
            d for d in difflib.unified_diff(_lines(_part(out)), _lines(excel[case]), lineterm="",
                                            n=0)
            if d[:1] in "+-" and d[:3] not in ("+++", "---")
        ]  # fmt: skip
        known = _known(case, platform)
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
