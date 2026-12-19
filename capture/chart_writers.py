"""Charts openpyxl and XlsxWriter write, edited by xlcraft and opened by Excel.

    uv run --with xlsxwriter==3.3.5 python -m capture.chart_writers base  # into tests/captures/
    uv run python -m capture.chart_writers edited DIR  # each operation made by xlcraft, saved
    uv run python -m capture.chart_writers job DIR EDITED  # Windows job: open each, and save
    uv run python -m capture.chart_writers mac EDITED      # drive Excel for Mac
    uv run python -m capture.chart_writers record PLATFORM EDITED RESULTS

Each base (``chart_openpyxl_base.xlsx``, ``chart_xlsxwriter_base.xlsx``) holds the same cells and
the same charts, as a script using the library writes them: on sheet ``Data`` seven regions over
three quarters and a table of sizes, with a column, a bar, a line, a pie and a scatter chart, and a
line on a secondary axis over columns, each with two series (the pie one), a title and axis titles;
on sheet ``Other`` a column chart of ``Data``. openpyxl writes no cached values and no names but
``Chart N``; its chart and drawing parts name their elements without a prefix, and leave a space
before ``/>``.
``edited`` makes each of xlcraft's chart operations (``CHANGES`` on every chart of a kind that
takes it, ``WHOLE`` on the workbook) on a copy of each base; Excel opens each (on Windows with
repairs refused) and saves it. ``record`` writes, for each, whether Excel opened it, how many
references its save holds, and those the file given did not. Nothing here drives Excel unless
told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from collections.abc import Callable
from pathlib import Path
from typing import Any

WRITERS = ("openpyxl", "xlsxwriter")
REGIONS = ("North", "South", "East", "West", "Central", "Coast", "Hills")
ROWS: list[list[Any]] = [
    ["Region", "Q1", "Q2", "Q3"],
    *([n, 10 + 3 * k, 24 - 2 * k, 8 + k * k % 11] for k, n in enumerate(REGIONS)),
]
SIZES: list[list[Any]] = [
    ["Size", "One", "Two"],
    *([10 * (k + 1), 3 + k, 12 - k] for k in range(4)),
]
# each chart's place on its sheet, in the order they are written; the last is on ``Other``
PLACES = {"column": "F1", "bar": "F17", "line": "F33", "pie": "F49", "scatter": "F65",
          "combo": "F81", "far": "B2"}  # fmt: skip
CREATED = dt.datetime(2026, 12, 18, 9, 0)


def base_name(writer: str) -> str:
    return f"chart_{writer}_base.xlsx"


def openpyxl_base(path: Path) -> None:
    import openpyxl
    from openpyxl.chart import BarChart, LineChart, PieChart, Reference, ScatterChart, Series

    wb = openpyxl.Workbook()
    wb.properties.created = wb.properties.modified = CREATED
    d = wb.active
    d.title = "Data"
    for row in ROWS:
        d.append(row)
    for r, row in enumerate(SIZES):
        for c, value in enumerate(row):
            d.cell(12 + r, 1 + c, value)
    other = wb.create_sheet("Other")

    def filled(chart: Any, first: int = 2, last: int = 3) -> Any:
        chart.add_data(
            Reference(d, min_col=first, max_col=last, min_row=1, max_row=8), titles_from_data=True
        )
        chart.set_categories(Reference(d, min_col=1, min_row=2, max_row=8))
        chart.title = "Sales"
        return chart

    def axes(chart: Any) -> Any:
        chart.x_axis.title, chart.y_axis.title = "Region", "Units"
        chart.x_axis.delete = chart.y_axis.delete = False  # openpyxl 3.1's charts hide them
        return chart

    charts = {"column": axes(filled(BarChart())), "bar": axes(filled(BarChart())),
              "line": axes(filled(LineChart())), "pie": filled(PieChart(), last=2),
              "far": axes(filled(BarChart()))}  # fmt: skip
    charts["bar"].type = "bar"
    scatter = ScatterChart()
    for column in (2, 3):
        scatter.series.append(Series(
            Reference(d, min_col=column, min_row=12, max_row=16),
            Reference(d, min_col=1, min_row=13, max_row=16), title_from_data=True,
        ))  # fmt: skip
    scatter.title = "Sizes"
    charts["scatter"] = axes(scatter)
    combo, line = axes(filled(BarChart(), last=2)), filled(LineChart(), 3, 3)
    line.y_axis.axId, line.y_axis.title, line.y_axis.crosses = 200, "Second", "max"
    line.y_axis.delete = False
    combo += line
    charts["combo"] = combo
    for kind, cell in PLACES.items():
        (other if kind == "far" else d).add_chart(charts[kind], cell)
    wb.save(path)


def xlsxwriter_base(path: Path) -> None:
    import xlsxwriter

    with xlsxwriter.Workbook(str(path)) as wb:
        wb.set_properties({"created": CREATED})
        d, other = wb.add_worksheet("Data"), wb.add_worksheet("Other")
        for r, row in enumerate(ROWS):
            d.write_row(r, 0, row)
        for r, row in enumerate(SIZES):
            d.write_row(11 + r, 0, row)

        def series(column: str, **more: Any) -> dict[str, Any]:
            return {"name": f"=Data!${column}$1", "categories": "=Data!$A$2:$A$8",
                    "values": f"=Data!${column}$2:${column}$8", **more}  # fmt: skip

        def titled(chart: Any) -> Any:
            chart.set_title({"name": "Sales"})
            chart.set_x_axis({"name": "Region"})
            chart.set_y_axis({"name": "Units"})
            return chart

        for kind, cell in PLACES.items():
            made = {"combo": "column", "far": "column"}.get(kind, kind)
            chart = wb.add_chart({"type": made})
            if kind == "scatter":
                for column in "BC":
                    chart.add_series({
                        "name": f"=Data!${column}$12", "categories": "=Data!$A$13:$A$16",
                        "values": f"=Data!${column}$13:${column}$16",
                    })  # fmt: skip
            else:
                for column in "B" if kind in ("pie", "combo") else "BC":
                    chart.add_series(series(column))
            if kind == "combo":
                line = wb.add_chart({"type": "line"})
                line.add_series(series("C", y2_axis=True))
                line.set_y2_axis({"name": "Second"})
                chart.combine(line)
            if kind == "pie":
                chart.set_title({"name": "Sales"})
            else:
                titled(chart)
            (other if kind == "far" else d).insert_chart(cell, chart)


def _steady(path: Path) -> None:
    """Without the names a library leaves empty or gives itself, and with the times fixed."""
    with zipfile.ZipFile(path) as z:
        parts = {i.filename: z.read(i) for i in z.infolist()}
    core = parts["docProps/core.xml"]
    core = re.sub(rb"<(dc:creator|cp:lastModifiedBy)>[^<]*</\1>", b"", core)
    core = re.sub(rb"(<dcterms:modified [^>]*>)[^<]*", rb"\g<1>2026-12-18T09:00:00Z", core)
    parts["docProps/core.xml"] = core
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(zipfile.ZipInfo(name, (1980, 1, 1, 0, 0, 0)), data, zipfile.ZIP_DEFLATED)


KINDS = tuple(PLACES)[:-1]
WITH_AXES = ("column", "bar", "line", "scatter", "combo")
Change = Callable[[Any, Any, str], object]  # the sheet, the chart, its kind


def _axis(kind: str, **given: Any) -> dict[str, Any]:
    from xlcraft import ChartAxis

    return {"y_axis" if kind == "scatter" else "value_axis": ChartAxis(**given)}


def _set(**given: Any) -> Change:
    return lambda sheet, chart, kind: sheet.change_chart(chart, **given)


def _value_axis(**given: Any) -> Change:
    return lambda sheet, chart, kind: sheet.change_chart(chart, **_axis(kind, **given))


def _labels(sheet: Any, chart: Any, kind: str) -> None:
    from xlcraft import DataLabels

    place = "right" if kind in ("line", "scatter") else "outside_end"
    sheet.change_chart(chart, data_labels=DataLabels(value=True, position=place))


def _category_axis(sheet: Any, chart: Any, kind: str) -> None:
    from xlcraft import ChartAxis

    sheet.change_chart(chart, category_axis=ChartAxis(reversed=True))


def _second(sheet: Any, chart: Any, kind: str) -> None:
    from xlcraft import ChartAxis

    sheet.change_chart(chart, secondary_axis=ChartAxis(min=1))


def _data(ref: str, sizes: str = "", **given: Any) -> Change:
    return lambda sheet, chart, kind: sheet.set_chart_data(
        chart, sizes if kind == "scatter" else ref.replace("C", "B") if kind == "pie" else ref,
        **given,
    )  # fmt: skip


def _added(sheet: Any, chart: Any, kind: str) -> None:
    from xlcraft import ChartSeries

    if kind == "scatter":
        made = ChartSeries("C13:C16", x_values="A13:A16", name="=Data!C12")
    else:
        made = ChartSeries("D2:D8", categories="A2:A8", name="=Data!D1")
    sheet.add_chart_series(chart, made)


def _series(sizes: str = "", **given: Any) -> Change:
    def change(sheet: Any, chart: Any, kind: str) -> None:
        settings = {"values": sizes} if sizes and kind == "scatter" else given
        sheet.change_chart_series(chart, 1, **settings)

    return change


def _fitted(name: str) -> Change:
    """A trendline with its equation, error bars or a gradient for a chart's first series."""

    def change(sheet: Any, chart: Any, kind: str) -> None:
        from xlcraft import ErrorBars, Gradient, Trendline

        given = {
            "trendlines": [Trendline("polynomial", equation=True), Trendline(forward=2)],
            "error_bars": ErrorBars("custom", plus_values="D2:D8", minus_values=1),
            "color": Gradient(("FF0000", "FFFFFF", "0000FF"), angle=45),
        }
        sheet.change_chart_series(chart, 1, **{name: given[name]})

    return change


# each change of a chart the sheet holds, and the kinds it is made of
CHANGES: dict[str, tuple[Change, tuple[str, ...]]] = {
    "title_text": (_set(title="New"), KINDS),
    "title_none": (_set(title=None), KINDS),
    "title_cell": (_set(title="=Data!A1"), KINDS),
    "legend_top": (_set(legend="top"), KINDS),
    "legend_none": (_set(legend=None), KINDS),
    "axis_bounds": (_value_axis(min=5, max=40), WITH_AXES),
    "axis_format": (_value_axis(number_format="0.0"), WITH_AXES),
    "axis_gridlines_off": (_value_axis(major_gridlines=False), WITH_AXES),
    "axis_minor_gridlines": (_value_axis(minor_gridlines=True), WITH_AXES),
    "axis_deleted": (_value_axis(deleted=True), WITH_AXES),
    "axis_reversed": (_value_axis(reversed=True), ("column", "bar", "line", "combo")),
    "categories_reversed": (_category_axis, ("column", "bar", "line", "combo")),
    "secondary_axis": (_second, ("combo",)),
    "stacked": (_set(grouping="stacked"), ("column", "bar")),
    "gap_and_overlap": (_set(gap_width=50, overlap=10), ("column", "bar")),
    "labels": (_labels, ("column", "bar", "line", "pie", "scatter")),
    "markers_off": (_set(markers=False), ("line", "scatter")),
    "data_wider": (_data("A1:D8"), ("column", "bar")),
    "data_shorter": (_data("A1:C5", "A12:C15"), ("column", "bar", "line", "pie", "scatter")),
    "data_rows": (_data("A1:C3", series_in="rows"), ("column",)),
    "series_added": (_added, ("column", "bar")),
    "series_values": (_series("C13:C16", values="D2:D8"), KINDS),
    "series_name": (_series(name="First"), KINDS),
    "series_categories": (_series(categories="B2:B8"), ("column", "line", "pie")),
    "series_color": (_series(color="FF0000"), WITH_AXES),
    "series_removed": (lambda s, c, k: s.remove_chart_series(c, 2),
                       ("column", "bar", "line", "scatter")),
    "trendlines": (_fitted("trendlines"), WITH_AXES[:-1]),
    "error_bars": (_fitted("error_bars"), WITH_AXES[:-1]),
    "gradient": (_fitted("color"), ("column", "bar")),
    "deleted": (lambda s, c, k: s.delete_chart(c), ("column", "line", "scatter")),
}  # fmt: skip
# and each edit of the workbook around its charts
WHOLE: dict[str, Callable[[Any], object]] = {
    "none": lambda book: None,
    "cell_read": lambda book: book["Data"].set("B3", 99),
    "cell_unread": lambda book: book["Data"].set("H200", 1),
    "sheet_copied": lambda book: book.copy_sheet("Data", after="Other"),
    "block_copied": lambda book: book["Data"].copy_range("E1:P16", "T1"),
    "block_copied_across": lambda book: book["Data"].copy_range("E1:P16", "Other!T1"),
    "block_cut": lambda book: book["Data"].move_range("E1:P16", "T1"),
    "block_cut_across": lambda book: book["Data"].move_range("A1:P16", "Other!T1"),
    "rows_inserted": lambda book: book["Data"].insert_rows(4, 2),
    "rows_deleted": lambda book: book["Data"].delete_rows(4, 1),
    "columns_inserted": lambda book: book["Data"].insert_columns("B", 1),
    "columns_deleted": lambda book: book["Data"].delete_columns("C", 1),
    "sheet_renamed": lambda book: book.rename_sheet("Data", "D 2"),
    "sheet_deleted": lambda book: book.delete_sheet("Data"),
    "chart_added": lambda book: book["Data"].add_chart("R1", "column", "A1:C8"),
}


def operate(book: Any, name: str, kind: str | None = None) -> dict[str, str]:
    """Make an operation on a base opened: each kind's refusal, by its code (``""``: made)."""
    import xlcraft

    out = {}
    whole = name in WHOLE
    for one in ("",) if whole else reversed(CHANGES[name][1]):  # the last first: one may go
        if kind is not None and one != kind:
            continue
        try:
            if whole:
                WHOLE[name](book)
            else:
                held = [c for c in book.charts if c.sheet == "Data"]
                CHANGES[name][0](book["Data"], held[KINDS.index(one)], one)
            out[one] = ""
        except xlcraft.EditError as refused:
            out[one] = refused.code
    return out


def edited(out: Path) -> None:
    import xlcraft
    from capture.excel import ROOT

    out.mkdir(parents=True, exist_ok=True)
    for writer in WRITERS:
        for name in [*WHOLE, *CHANGES]:
            base = ROOT / "tests" / "captures" / base_name(writer)
            with xlcraft.open(base, on_notice="ignore") as book:
                made = operate(book, name)
                if "" in made.values():
                    book.save(out / f"{writer}-{name}.xlsx")
            refused = {k or "all": c for k, c in made.items() if c}
            print(writer, name, f"refused {refused}" if refused else "made", sep="\t")


def mac(folder: Path) -> None:
    from capture.excel import BUILD, CONTAINER, note_run
    from capture.keys_probe import osascript

    note_run("chart_writers")
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log = {}
    osascript('tell application "Microsoft Excel"\nset display alerts to false\nend tell')
    for source in sorted(folder.glob("*.xlsx")):
        path = CONTAINER / f"writers-{source.name}"
        path.write_bytes(source.read_bytes())
        r = osascript(
            'tell application "Microsoft Excel"\n'
            f'open workbook workbook file name "{path}" update links do not update links\n'
            "set n to name of active workbook\nsave active workbook\n"
            "close active workbook saving no\nreturn n\nend tell"
        )
        log[source.stem] = f"{r.returncode} {(r.stdout + r.stderr).strip()[:200]}"
        (BUILD / path.name).write_bytes(path.read_bytes())
    osascript('tell application "Microsoft Excel"\nset display alerts to true\nend tell')
    (BUILD / "chart_writers_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")


def _series(path: Path) -> list[tuple[str, ...]]:
    """Each series' references: the chart's sheet and name, the series, its data, the cells."""
    from capture.chart_read import rows

    out = []
    for row in rows(path):
        fields = row.split("\t")
        if len(fields) == 7 and fields[5] == "f":
            _, place, series, data, _, _, cells = fields
            out.append((place, series, data, cells.replace("'Data'", "Data").replace("$", "")))
    return out


def record(platform: str, folder: Path, results: Path) -> Path:
    from capture.excel import ROOT, mac_head

    windows = platform == "windows"
    if windows:
        held = json.loads((results / "result.json").read_text(encoding="utf-8"))
        head = (
            f"# capture/chart_writers.py job {held['job_id']} (manifest_sha256 "
            f"{held['manifest_sha256']}); Excel {held['environment']['excel']['build']}"
        )
    else:
        head = mac_head("chart_writers.py mac", results, "chart_writers")
        log = json.loads((results / "chart_writers_mac_log.json").read_text(encoding="utf-8"))
    lines = [head, "writer\toperation\topened\tseries\tother references in Excel's save"]
    for path in sorted(folder.glob("*.xlsx")):
        saved = results / ("artifacts" if windows else "") / (
            path.name if windows else f"writers-{path.name}")  # fmt: skip
        opened = saved.exists() if windows else log[path.stem].startswith("0 ")
        given, kept = _series(path), _series(saved) if opened else []
        other = sorted({" ".join(r) for r in kept} - {" ".join(r) for r in given})
        writer, name = path.stem.split("-", 1)
        lines.append("\t".join([
            writer, name, "opened" if opened else "not opened", str(len(kept)), "; ".join(other),
        ]))  # fmt: skip
    target = ROOT / "tests" / "captures" / ("windows" if windows else "")
    target /= "chart_writers.tsv" if windows else "chart_writers_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def job(stamp: str, folder: Path) -> dict[str, Any]:
    files = sorted(folder.glob("*.xlsx"))
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-chart-writers",
        "package": "xlcraft",
        "purpose": "xlcraft charts: other programs' charts, edited, opened by Excel and saved",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [
            {"file": path.name, "steps": [
                {"op": "open", "repair": "refuse"},
                {"op": "save_as", "name": path.name, "format": "xlsx"},
                {"op": "close", "save": False},
            ]}
            for path in files
        ],
    }  # fmt: skip


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "edited", "job", "mac", "record"])
    parser.add_argument("paths", nargs="*", type=Path)
    args = parser.parse_args()
    from capture.excel import ROOT

    if args.action == "edited":
        edited(args.paths[0])
        return
    if args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        files = sorted(args.paths[1].glob("*.xlsx"))
        print(write_job(args.paths[0], job(stamp, args.paths[1]), files))
        return
    if args.action == "record":
        print(record(str(args.paths[0]), args.paths[1], args.paths[2]))
        return
    if args.action == "mac":
        mac(args.paths[0])
        return

    for writer, make in (("openpyxl", openpyxl_base), ("xlsxwriter", xlsxwriter_base)):
        target = ROOT / "tests" / "captures" / base_name(writer)
        make(target)
        _steady(target)
        print(target)


if __name__ == "__main__":
    main()
