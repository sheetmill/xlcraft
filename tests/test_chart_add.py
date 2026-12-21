"""Sheet.add_chart: Insert > Chart's chart of a range, its arguments, and what it refuses."""

from __future__ import annotations

import re
import zipfile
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
        ref = "A1:B8" if kind == "pie" else "A1:C8"  # a pie of several series is refused
        assert book["Data"].add_chart("K2", kind, ref) == "Chart 1"
        book.save(out)
    with xlcraft.open(out) as book:
        view = _one(book)
        assert (view.kind, view.name, view.anchor) == (kind, "Chart 1", "K2:R16")
        assert [s.position for s in view.series] == ([1] if kind == "pie" else [1, 2])
        assert view.modeled, view.reasons


def test_grouping_title_legend_size_and_name(tmp_path: Path) -> None:
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        sheet.add_chart(
            "K2", "column", "A1:C8", grouping="stacked", title="Sales", legend="right",
            width=180, height=108, name="Sales chart",
        )  # fmt: skip
        sheet.add_chart("K20", "line", "A1:C8", title="=Data!A1", legend=None)
        sheet.add_chart("K40", "bar", "A1:C8", title=None, series_in="rows")
        book.save(out)
    with xlcraft.open(out) as book:
        first, second, third = book.charts
    assert (first.name, first.grouping, first.title, first.legend) == (
        "Sales chart", "stacked", "Sales", "right",
    )  # fmt: skip
    assert first.anchor == "K2:N9"  # half the size
    assert (second.title, second.legend, second.grouping) == ("=Data!$A$1", None, "standard")
    assert third.title is None
    assert len(third.series) == 7  # a series a row


def test_one_series_has_no_legend_by_default() -> None:
    with xlcraft.open(BASE) as book:
        book["Data"].add_chart("K2", "column", "A1:B8")
        assert _one(book).legend is None


@pytest.mark.parametrize(
    ("args", "error"),
    [
        (("K2", "bubble", "A1:C8"), ValueError),
        (("K2", "pie", "A1:C8", {"grouping": "stacked"}), ValueError),
        (("K2", "line", "A1:C8", {"grouping": "clustered"}), ValueError),
        (("K2", "column", "A1:C8", {"legend": "middle"}), ValueError),
        (("K2", "column", "A1:C8", {"width": 0}), ValueError),
        (("K2", "column", "A1:B4,A6:B8"), xlcraft.RefusedError),
        (("K2", "column", "Z1:Z9"), xlcraft.RefusedError),
        *[
            (("K2", "column", "A1:C8", given), xlcraft.UnsupportedError)
            for given in (
                {"vary_colors": True},
                {"vary_colors": False},
                {"value_axis": xlcraft.ChartAxis(title="=Data!A1")},
                {"category_axis": xlcraft.ChartAxis(number_format="0%")},
                {"category_axis": xlcraft.ChartAxis(log_base=10)},
                {"category_axis": xlcraft.ChartAxis(title="auto")},
                {"category_axis": xlcraft.ChartAxis(min=0)},
                {"data_labels": xlcraft.DataLabels(value=True)},
                {"data_labels": xlcraft.DataLabels(category=True)},
                *(
                    {"data_labels": xlcraft.DataLabels(value=True, position=p)}
                    for p in ("best_fit", "left", "right", "above", "below")
                ),
            )
        ],
        (("K2", "column", "A1:C8", {"value_axis": xlcraft.ChartAxis(kind="date")}), ValueError),
        (
            (
                "K2",
                "column",
                "A1:C8",
                {"data_labels": xlcraft.DataLabels(value=True, position="middle")},
            ),
            ValueError,
        ),
        (("K2", "pie", "A1:C8", {"value_axis": xlcraft.ChartAxis(deleted=True)}), ValueError),
        (("K2", "column", "A1:C8", {"x_axis": xlcraft.ChartAxis(deleted=True)}), ValueError),
        (("K2", "column", "A1:C8", {"smooth": True}), ValueError),
    ],
)
def test_what_is_refused_changes_nothing(args: tuple, error: type[Exception]) -> None:
    *given, extra = args if isinstance(args[-1], dict) else (*args, {})
    with xlcraft.open(BASE) as book:
        with pytest.raises(error) as caught:
            book["Data"].add_chart(*given, **extra)
        if isinstance(caught.value, xlcraft.EditError):
            assert caught.value.code in ("chart.data", "chart.feature")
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


# xlio's capture chart_features (copied unchanged): Excel's own chart parts after each change
FEATURES = Path(__file__).parent / "captures" / "xlio"
_IDS = re.compile(r'((?:axId|crossAx) val=")\d+"|((?:uniqueId val|id)=")\{[^"]*\}"')
_DATA = re.compile(r"<c:(tx|cat|val|xVal|yVal|extLst)>.*?</c:\1>", re.S)


def _excel_chart(folder: str, case: str) -> str | None:
    path = FEATURES / folder / "chart_features.tsv"
    for line in path.read_text("utf-8").splitlines():
        part = line.split("\t", 3)
        if part[:3] == [case, "part", "xl/charts/chart1.xml"]:
            return part[3].replace("\\r\\n", "\n")
    return None


def _elements(xml: str, kind: str) -> dict[str, str]:
    """The group without its series, each axis, and the first series without its data."""
    xml = _IDS.sub(r"\1\2", xml)
    out = {}
    group = re.search(rf"<c:{kind}>.*?</c:{kind}>", xml, re.S)
    assert group is not None
    out["group"] = re.sub(r"<c:ser>.*?</c:ser>", "", group[0], flags=re.S)
    first = re.search(r"<c:ser>.*?</c:ser>", group[0], re.S)
    assert first is not None
    out["series"] = re.sub(r"<c:(idx|order) val=\"\d+\"/>", "", _DATA.sub("", first[0]))
    for k, axis in enumerate(
        re.findall(r"<c:(?:catAx|valAx|dateAx)>.*?</c:(?:catAx|valAx|dateAx)>", xml, re.S)
    ):
        out[f"axis{k}"] = axis
    return out


_FEATURE_CASES = {
    "grouping_stacked": ("column", {"grouping": "stacked"}, ("group", "axis1")),
    "grouping_percent": ("column", {"grouping": "percent_stacked"}, ("group", "axis1")),
    "grouping_bar_stacked": ("bar", {"grouping": "stacked"}, ("group", "axis1")),
    "grouping_bar_percent": ("bar", {"grouping": "percent_stacked"}, ("group", "axis1")),
    "grid_major_none": ("column", {"value_axis": xlcraft.ChartAxis(major_gridlines=False)},
                        ("axis1",)),
    "grid_major_vertical": ("column", {"category_axis": xlcraft.ChartAxis(major_gridlines=True)},
                            ("axis0",)),
    "grid_minor_horizontal": ("column", {"value_axis": xlcraft.ChartAxis(minor_gridlines=True)},
                              ("axis1",)),
    "axis_val_deleted": ("column", {"value_axis": xlcraft.ChartAxis(deleted=True)}, ("axis1",)),
    "axis_cat_deleted": ("column", {"category_axis": xlcraft.ChartAxis(deleted=True)},
                         ("axis0",)),
    "axis_cat_text": ("column", {"category_axis": xlcraft.ChartAxis(kind="text")}, ("axis0",)),
    "axis_cat_date": ("column", {"category_axis": xlcraft.ChartAxis(kind="date")}, ("axis0",)),
    "axis_cat_reversed": ("column", {"category_axis": xlcraft.ChartAxis(reversed=True)},
                          ("axis0", "axis1")),
    "axis_val_min": ("column", {"value_axis": xlcraft.ChartAxis(min=5)}, ("axis1",)),
    "axis_val_max": ("column", {"value_axis": xlcraft.ChartAxis(max=30)}, ("axis1",)),
    "axis_val_major": ("column", {"value_axis": xlcraft.ChartAxis(major_unit=4)}, ("axis1",)),
    "axis_val_minor": ("column", {"value_axis": xlcraft.ChartAxis(minor_unit=1)}, ("axis1",)),
    "axis_title_cat": ("column", {"category_axis": xlcraft.ChartAxis(title="Region")},
                       ("axis0",)),
    "axis_title_val": ("column", {"value_axis": xlcraft.ChartAxis(title="Units")}, ("axis1",)),
    "axis_val_format": ("column", {"value_axis": xlcraft.ChartAxis(number_format="0.0")},
                        ("axis1",)),
    "line_markers": ("line", {"markers": True}, ("group", "series")),
    "scatter_lines": ("scatter", {"markers": False, "lines": True}, ("group", "series")),
    "scatter_lines_markers": ("scatter", {"lines": True}, ("group", "series")),
    "scatter_smooth": ("scatter", {"markers": False, "smooth": True, "lines": True},
                       ("group", "series")),
    "scatter_smooth_markers": ("scatter", {"smooth": True, "lines": True}, ("group", "series")),
    **{
        case: (kind, {"data_labels": xlcraft.DataLabels(value=True, position=position)},
               ("group", "series"))
        for case, kind, position in (
            ("labels_center", "column", "center"), ("labels_inside_end", "column", "inside_end"),
            ("labels_inside_base", "column", "inside_base"),
            ("labels_outside_end", "column", "outside_end"),
            ("barChart_bar_labels_center", "bar", "center"),
            ("barChart_bar_labels_outside_end", "bar", "outside_end"),
            ("lineChart_labels_center", "line", "center"),
            ("lineChart_labels_right", "line", "right"),
            ("pieChart_labels_center", "pie", "center"),
            ("pieChart_labels_outside_end", "pie", "outside_end"),
            ("scatterChart_labels_center", "scatter", "center"),
            ("scatterChart_labels_right", "scatter", "right"),
        )
    },
}  # fmt: skip


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("case", sorted(_FEATURE_CASES))
def test_a_feature_is_written_as_excel_writes_it(case: str, folder: str, tmp_path: Path) -> None:
    """Each argument against Excel making the same change (xlio's capture chart_features)."""
    excel = _excel_chart(folder, case)
    if excel is None:
        pytest.skip(f"{case}: not recorded on this platform")
    kind, given, compared = _FEATURE_CASES[case]
    out = tmp_path / "out.xlsx"
    platform = "windows" if folder else "mac"
    with xlcraft.open(BASE, platform=platform) as book:
        book["Data"].add_chart("K2", kind, "A1:B4" if kind == "pie" else "A1:C8", **given)
        book.save(out)
    with zipfile.ZipFile(out) as z:
        ours = z.read("xl/charts/chart1.xml").decode()
    element = {"column": "barChart", "bar": "barChart", "line": "lineChart",
               "scatter": "scatterChart", "pie": "pieChart"}[kind]  # fmt: skip
    theirs, mine = _elements(excel, element), _elements(ours, element)
    if not folder and case.startswith("grouping_"):
        # the Mac's cases change a clustered chart's type, which keeps its gap width (219);
        # Insert > Chart's stacked gallery, which Windows recorded, writes 150
        gap = re.compile(r'<c:gapWidth val="\d+"/>')
        theirs, mine = ({k: gap.sub("", v) for k, v in d.items()} for d in (theirs, mine))
    if kind == "scatter":
        # a scatter chart's hidden lines are as wide as the workbook's theme version makes them
        # (xlio's capture chart_theme_version, both platforms): 202300, this base's, 38100;
        # 124226, the base xlio recorded chart_features on, 28575
        mine = {k: v.replace('<a:ln w="38100" cap="rnd">', '<a:ln w="28575" cap="rnd">')
                for k, v in mine.items()}  # fmt: skip
    for name in compared:
        assert mine[name] == theirs[name], (case, name)


def _two(line: bool = False, secondary: bool = False) -> list[xlcraft.ChartSeries]:
    return [
        xlcraft.ChartSeries("Data!B2:B8", categories="Data!A2:A8", name="=Data!B1"),
        xlcraft.ChartSeries(
            "C2:C8", categories="A2:A8", name="=Data!C1", kind="line" if line else None,
            secondary=secondary,
        ),
    ]  # fmt: skip


def test_series_given_by_reference_are_those_the_rule_gives(tmp_path: Path) -> None:
    with xlcraft.open(BASE) as book:
        book["Data"].add_chart("K2", "column", series=_two())
        book["Data"].add_chart("K20", "column", "A1:C8")
        first, second = book.charts
    assert first.series == second.series


def test_a_series_named_by_a_text() -> None:
    with xlcraft.open(BASE) as book:
        book["Data"].add_chart("K2", "line", series=[
            xlcraft.ChartSeries("B2:B8", categories="A2:A8", name="North and South"),
        ])  # fmt: skip
        assert _one(book).series[0].name == "North and South"


def test_a_series_without_a_name_or_categories_holds_neither(tmp_path: Path) -> None:
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE) as book:
        book["Data"].add_chart("K2", "column", series=[
            xlcraft.ChartSeries("B2:B8", categories="A2:A8"),
            xlcraft.ChartSeries("C2:C8", name="=Data!C1"),
        ])  # fmt: skip
        book["Data"].add_chart("K20", "scatter", series=[xlcraft.ChartSeries("B2:B8")])
        book.save(out)
    with xlcraft.open(out) as book:
        first, second = book.charts
    assert [(s.name, s.categories) for s in first.series] == [
        (None, "Data!$A$2:$A$8"), ("=Data!$C$1", None),
    ]  # fmt: skip
    assert (second.series[0].name, second.series[0].x_values) == (None, None)


@pytest.mark.parametrize(
    ("folder", "case"),
    [("windows", "combo_line"), ("windows", "combo_secondary"),
     ("", "combo_line"), ("", "combo_secondary")],
)  # fmt: skip
def test_a_combination_is_written_as_excel_writes_it(
    case: str, folder: str, tmp_path: Path
) -> None:
    """A column chart's second series a line, on the primary or a secondary axis (xlio's
    capture chart_features): Insert > Combo's own form on Windows; the Mac's object model."""
    excel = _excel_chart(folder, case)
    assert excel is not None
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE, platform="windows" if folder else "mac") as book:
        book["Data"].add_chart(
            "K2", "column", series=_two(line=True, secondary=case.endswith("secondary"))
        )
        book.save(out)
        (view,) = book.charts
    assert [(s.kind, s.secondary) for s in view.series] == [
        ("column", False), ("line", case.endswith("secondary")),
    ]  # fmt: skip
    with zipfile.ZipFile(out) as z:
        ours = z.read("xl/charts/chart1.xml").decode()
    for element in ("barChart", "lineChart"):
        theirs, mine = _elements(excel, element), _elements(ours, element)
        assert mine["group"] == theirs["group"], (case, element)
        assert mine["series"] == theirs["series"], (case, element)
        assert {k: v for k, v in mine.items() if k.startswith("axis")} == {
            k: v for k, v in theirs.items() if k.startswith("axis")
        }, case


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize(
    ("case", "legend"),
    [("legend_r", "right"), ("legend_l", "left"), ("legend_t", "top"), ("legend_b", "bottom"),
     ("legend_tr", "top_right")],
)  # fmt: skip
def test_a_legend_is_written_as_excel_writes_it(
    case: str, legend: str, folder: str, tmp_path: Path
) -> None:
    excel = _excel_chart(folder, case)
    assert excel is not None
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE) as book:
        book["Data"].add_chart("K2", "column", "A1:B8", legend=legend)
        book.save(out)
    with zipfile.ZipFile(out) as z:
        ours = z.read("xl/charts/chart1.xml").decode()
    held = [re.findall(r"<c:legend>.*?</c:legend>", xml, re.S) for xml in (excel, ours)]
    assert len(held[0]) == 1
    assert held[1] == held[0]


@pytest.mark.parametrize("folder", ["windows", ""])
def test_colors_varied_by_point_are_written_as_excel_writes_them(
    folder: str, tmp_path: Path
) -> None:
    """One series of columns, a point in each color (xlio's capture chart_features)."""
    excel = _excel_chart(folder, "vary_colors")
    assert excel is not None
    out = tmp_path / "out.xlsx"
    points = len(re.findall(r"<c:dPt>", excel))
    with xlcraft.open(BASE, platform="windows" if folder else "mac") as book:
        book["Data"].add_chart("K2", "column", f"A1:B{points + 1}", vary_colors=True)
        book.save(out)
    with zipfile.ZipFile(out) as z:
        ours = z.read("xl/charts/chart1.xml").decode()
    theirs, mine = _elements(excel, "barChart"), _elements(ours, "barChart")
    assert points == 3
    assert mine["group"] == theirs["group"]
    assert mine["series"] == theirs["series"]


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_a_chart_sheet_is_the_one_excel_moves_a_chart_to(platform: str, tmp_path: Path) -> None:
    """Its sheet part, its frame and its chart, as Chart Design > Move Chart writes them."""
    folder = "windows" if platform == "windows" else ""
    excel = {}
    for line in (FEATURES / folder / "chart_features.tsv").read_text("utf-8").splitlines():
        part = line.split("\t", 3)
        if part[:2] == ["chart_sheet", "part"]:
            excel[part[2]] = part[3].replace("\\r\\n", "\n")
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE, platform=platform) as book:  # type: ignore[arg-type]
        assert book.add_chart_sheet("Chart1", "column", "Data!A1:B4") == "Chart1"
        (view,) = book.charts
        assert (view.sheet, view.name, view.anchor) == ("Chart1", None, None)
        book.save(out)
    with zipfile.ZipFile(out) as z:
        ours = {n: z.read(n).decode() for n in z.namelist() if n.startswith("xl/")}
        sheets = re.findall(r'<sheet name="([^"]*)"', ours["xl/workbook.xml"])
    assert sheets[0] == "Chart1"
    assert re.search(r'activeTab="[1-9]', ours["xl/workbook.xml"]) is None

    def plain(xml: str) -> str:
        xml = re.sub(r"\s*[\r\n]+", "", xml)
        return re.sub(r'(xr:uid|zoomScale|\bid)="[^"]*" ?', "", xml)

    sheet = "xl/chartsheets/sheet1.xml"
    tail = re.compile(r"<sheetPr/>.*</chartsheet>", re.S)
    (mine,), (theirs,) = (tail.findall(plain(p[sheet])) for p in (ours, excel))
    assert mine == theirs
    frame = re.compile(r"<xdr:absoluteAnchor>.*</xdr:absoluteAnchor>", re.S)
    drawing = "xl/drawings/drawing1.xml"
    (mine,), (theirs,) = (frame.findall(plain(p[drawing])) for p in (ours, excel))
    assert mine == theirs
    chart = "xl/charts/chart1.xml"
    assert _elements(ours[chart], "barChart") == _elements(excel[chart], "barChart")


def test_a_chart_sheet_s_place_options_and_refusals(tmp_path: Path) -> None:
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE) as book:
        book.create_sheet("Last")
        book.add_chart_sheet("Trend", "line", "Data!A1:C8", after="Data", title="Sales",
                             legend=None, activate=False)  # fmt: skip
        book.add_chart_sheet("End", "pie", series=[xlcraft.ChartSeries("Data!B2:B8")], after="Last")
        before = book.charts
        with pytest.raises(ValueError, match="name the sheet"):
            book.add_chart_sheet("More", "line", "A1:C8")
        with pytest.raises(ValueError, match="a sheet named"):
            book.add_chart_sheet("trend", "line", "Data!A1:C8")
        with pytest.raises(xlcraft.UnsupportedError):
            book.add_chart_sheet("More", "pie", "Data!A1:C8", vary_colors=True)
        assert book.charts == before
        book.save(out)
    with xlcraft.open(out) as book:
        assert [(c.sheet, c.kind, c.title) for c in book.charts] == [
            ("Trend", "line", "Sales"), ("End", "pie", "auto"),
        ]  # fmt: skip


def test_a_new_series_takes_the_color_given() -> None:
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        red = xlcraft.ChartSeries("B2:B8", color="FF0000")
        sheet.add_chart("K2", "column", series=[red], name="Red")
        with pytest.raises(xlcraft.UnsupportedError):
            sheet.add_chart("K20", "pie", series=[red])
        chart = next(c for c in book.charts if c.name == "Red")
        assert chart.modeled


@pytest.mark.parametrize("ref", ["M1", "M1:P1", "M1:N5"])
def test_a_range_of_blank_cells_is_refused(ref: str) -> None:
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        name = sheet.add_chart("K2", "column", "A1:C8")
        before = book.charts
        for kind in ("column", "scatter"):
            with pytest.raises(xlcraft.RefusedError) as caught:
                sheet.add_chart("K2", kind, ref)
            assert caught.value.code == "chart.data"
        with pytest.raises(xlcraft.RefusedError) as caught:
            sheet.set_chart_data(name, ref)
        assert caught.value.code == "chart.data"
        assert book.charts == before


def test_a_range_spelled_as_a_formula_is_refused() -> None:
    """``=`` is for a title or a name, which could be a text: a range goes without."""
    cells = "=Data!$B$2:$B$8"
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        name = sheet.add_chart("K2", "column", "A1:C8")
        before = book.charts
        for wrong in (
            lambda: sheet.add_chart("K2", "column", "=Data!A1:C8"),
            lambda: sheet.add_chart("K2", "column", series=[xlcraft.ChartSeries(cells)]),
            lambda: sheet.change_chart_series(name, 1, values=cells),
            lambda: sheet.change_chart_series(name, 1, categories="=Data!A2:A8"),
            lambda: sheet.set_chart_data(name, "=A1:C8"),
        ):
            with pytest.raises(ValueError, match="without ="):
                wrong()
        assert book.charts == before


@pytest.mark.parametrize(
    ("given", "read"),
    [
        ("=Data!B1", "=Data!$B$1"),
        ("='data'!$b$1", "=Data!$B$1"),
        ("Data!B1", "Data!B1"),
        ("Data!$B$1", "Data!$B$1"),
        ("B1", "B1"),
        ("= the total", "= the total"),
        ("=SUM(1)", "=SUM(1)"),
    ],
)
def test_a_title_and_a_name_are_references_with_an_equals_sign_alone(
    given: str, read: str, tmp_path: Path
) -> None:
    """Set when adding and when changing, read back from the file, and given again."""
    axis = xlcraft.ChartAxis(title="Data!B1")  # an axis's, a text: from a cell it is refused
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        series = [xlcraft.ChartSeries("B2:B8", name=given)]
        sheet.add_chart("K2", "column", series=series, title=given, value_axis=axis)
        sheet.add_chart("K20", "column", "A1:C8")
        sheet.change_chart("Chart 2", title=given)
        sheet.change_chart_series("Chart 2", 1, name=given)
        sheet.add_chart_series(
            "Chart 2", xlcraft.ChartSeries("C2:C8", categories="A2:A8", name=given)
        )
        book.save(tmp_path / "out.xlsx")
    with xlcraft.open(tmp_path / "out.xlsx") as book:
        first, second = before = book.charts
        assert [first.title, first.series[0].name] == [read, read]
        assert [second.title, second.series[0].name, second.series[2].name] == [read] * 3
        assert first.value_axis is not None
        assert first.value_axis.title == "Data!B1"
        sheet = book["Data"]
        for chart in before:  # what a view gives, given back, changes nothing
            assert chart.title is not None
            sheet.change_chart(chart, title=chart.title, value_axis=chart.value_axis)
            for one in chart.series:
                sheet.change_chart_series(chart, one.position, name=one.name)
        assert book.charts == before
        again = xlcraft.ChartSeries("B2:B8", name=first.series[0].name)
        sheet.add_chart("K40", "column", series=[again], title=first.title)
        assert (book.charts[-1].title, book.charts[-1].series[0].name) == (read, read)


@pytest.mark.parametrize(
    ("ref", "error"),
    [
        ("=B1", ValueError),  # no sheet
        ("=Data!#REF!", ValueError),
        ("=#REF!", ValueError),
        ("=(Data!$B$1,Data!$C$1)", ValueError),
        ("=[0]!Region", ValueError),
        ("=Nope!B1", KeyError),
    ],
)
def test_a_reference_no_title_or_name_is_written_with_is_refused(
    ref: str, error: type[Exception]
) -> None:
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        name = sheet.add_chart("K2", "column", "A1:C8")
        before = book.charts
        made = [xlcraft.ChartSeries("B2:B8", name=ref)]
        for wrong in (
            lambda: sheet.add_chart("K2", "column", "A1:C8", title=ref),
            lambda: sheet.add_chart("K2", "column", series=made),
            lambda: sheet.change_chart(name, title=ref),
            lambda: sheet.change_chart_series(name, 1, name=ref),
        ):
            # a ValueError says how a reference is written
            with pytest.raises(error, match="=Data!B1" if error is ValueError else "Nope"):
                wrong()
        assert book.charts == before


def test_what_names_no_sheet_or_range_changes_nothing() -> None:
    missing = "Nope!B2:B8"
    bars = [xlcraft.ErrorBars("custom", plus_values=r, minus_values=1) for r in (missing, "B 2")]
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        for error, given in (
            (KeyError, {"series": [xlcraft.ChartSeries(missing)]}),
            (KeyError, {"series": [xlcraft.ChartSeries("B2:B8", categories=missing)]}),
            (KeyError, {"series": [xlcraft.ChartSeries("B2:B8", y_error_bars=bars[0])]}),
            (ValueError, {"series": [xlcraft.ChartSeries("B2:B8", y_error_bars=bars[1])]}),
            (ValueError, {"data": "A1:C8", "title": "=Data!A1:B1"}),
        ):
            with pytest.raises(error):
                sheet.add_chart("K2", "column", **given)  # type: ignore[arg-type]
            assert book.charts == ()


def test_what_a_series_takes_is_named_past_the_first() -> None:
    with pytest.raises(TypeError):
        xlcraft.Trendline("polynomial", 3)  # type: ignore[misc]
    with pytest.raises(TypeError):
        xlcraft.ErrorBars("percent", 10)  # type: ignore[misc]
    for one in (xlcraft.ChartAxis, xlcraft.DataLabels):
        with pytest.raises(TypeError):
            one("Units")  # type: ignore[call-arg]
    with pytest.raises(TypeError):
        xlcraft.ChartSeries("B2:B8", "A2:A8")  # type: ignore[misc]
    with pytest.raises(TypeError):
        xlcraft.Gradient(("FF0000", "00FF00"), 45)  # type: ignore[misc]
