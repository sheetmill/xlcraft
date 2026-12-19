"""What Excel writes when a chart that has formatting is changed: ``Sheet.change_chart``'s edits.

    uv run python -m capture.chart_change base          # the base, into tests/captures/
    uv run python -m capture.chart_change mac           # drive Excel for Mac
    uv run python -m capture.chart_change record BUILD  # chart_change_mac.tsv and Excel's file
    uv run python -m capture.chart_change job DIR       # Windows job, on the file Excel saved
    uv run python -m capture.chart_change record-windows RESULTS  # windows/chart_change.tsv
    uv run python -m capture.chart_change job-data DIR  # Windows job: other cells, by Select Data
    uv run python -m capture.chart_change record-data RESULTS  # windows/chart_change_data.tsv

The base (``chart_change_base.xlsx``, built with xlcraft): a sheet ``Data`` of seven regions and
three quarters, four rows of numbers, and eight charts: ``Columns``, ``Lines``, ``Points`` (a
scatter chart), ``Share`` (a pie), ``Bare`` (columns without a title or a legend), ``Auto`` (columns
with Excel's automatic title), ``Bars`` and ``Fixed`` (columns with fixed bounds and units, reversed
categories, data labels and a title read from a cell). The Mac run first gives them formatting
through AppleScript's object model (``FORMATS``: colors, font sizes, a plot area moved) and saves
the workbook, committed as ``chart_change_excel_mac.xlsx``; then each case (``CASES``) opens that
file, makes one change to one chart through the object model, and saves. On Windows (``WINDOWS``),
the same file: titles, legends, gridlines and data labels by Chart Design > Add Chart Element's key
tips on the chart selected, and an axis's scale, order and kind by the job format's
``chart_axis``. A second Windows job (``DATA``) gives a series, the categories or the whole chart
other cells by Chart Design > Select Data's access keys, the cases named as the Mac's that set the
same references. Recorded per case: the changed chart's part as saved, whole, or that the chart is
gone, or the error where Excel refused a statement. ``none`` changes nothing. Nothing here drives
Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import zipfile
from pathlib import Path
from typing import Any

BASE = "chart_change_base.xlsx"
EXCEL = "chart_change_excel_mac.xlsx"
VALUE = "(get axis c axis type value axis which axis primary axis)"
CATEGORY = "(get axis c axis type category axis which axis primary axis)"
_SERIES = "=SERIES({},{},{},{})"
# each chart's formatting, as statements on its chart ``c``
_TEXT = (
    "set font size of font object of chart title of c to 18\n"
    "set color of font object of chart title of c to {{192, 0, 0}}\n"
)
FORMATS = {
    "Columns": _TEXT.format() + "set color of interior object of series 1 of c to {0, 112, 192}\n"
    f"set font size of font object of tick labels of {VALUE} to 11\n"
    f"set color of border of major gridlines of {VALUE} to {{0, 176, 80}}\n"
    "set font size of font object of legend object of c to 12\n"
    "set top of plot area object of c to 40\n",
    "Lines": _TEXT.format() + "set color of border of series 1 of c to {0, 112, 192}\n",
    "Points": _TEXT.format(),
    "Share": _TEXT.format(),
    "Auto": "set font size of font object of chart title of c to 18\n",
    "Bars": "set color of interior object of series 1 of c to {0, 112, 192}\n",
    "Bare": "set color of interior object of series 1 of c to {255, 192, 0}\n",
    "Fixed": _TEXT.format() + "set color of interior object of series 2 of c to {112, 48, 160}\n",
}


def _formula(name: str, categories: str, values: str, order: int) -> str:
    return '"' + _SERIES.format(name, categories, values, order).replace('"', '\\"') + '"'


_CAT, _V1, _V2, _V3 = ("Data!$A$2:$A$8", "Data!$B$2:$B$8", "Data!$C$2:$C$8", "Data!$D$2:$D$8")
_FIRST = '"First"'
# case: the chart, and the statements on its chart ``c`` (its chart object ``o``)
CASES: dict[str, tuple[str, str]] = {
    "none": ("Columns", ""),
    "title_text": ("Columns", 'set chart title text of chart title of c to "Total"\n'),
    "title_reference": ("Columns", 'set formula of chart title of c to "=Data!$A$1"\n'),
    "title_none": ("Columns", "set has title of c to false\n"),
    "title_text_over_reference": (
        "Fixed", 'set chart title text of chart title of c to "Total"\n',
    ),
    "auto_title_text": ("Auto", 'set chart title text of chart title of c to "Total"\n'),
    "auto_title_reference": ("Auto", 'set formula of chart title of c to "=Data!$A$1"\n'),
    "bars_reversed": ("Bars", f"set reverse plot order of {CATEGORY} to true\n"),
    "bars_min": ("Bars", f"set minimum scale of {VALUE} to 5\n"),
    "bars_stacked": ("Bars", "set chart type of c to bar stacked\n"),
    "bars_gap": ("Bars", "set gap width of chart group 1 of c to 50\n"),
    "title_added": (
        "Bare", 'set has title of c to true\nset chart title text of chart title of c to "Total"\n',
    ),
    "legend_top": ("Columns", "set position of legend object of c to legend position top\n"),
    "legend_none": ("Columns", "set has legend of c to false\n"),
    "legend_added": (
        "Bare",
        "set has legend of c to true\n"
        "set position of legend object of c to legend position right\n",
    ),
    "val_min": ("Columns", f"set minimum scale of {VALUE} to 5\n"),
    "val_max": ("Columns", f"set maximum scale of {VALUE} to 40\n"),
    "val_units": (
        "Columns", f"set major unit of {VALUE} to 10\nset minor unit of {VALUE} to 2.5\n",
    ),
    "val_min_fixed": ("Fixed", f"set minimum scale of {VALUE} to 2\n"),
    "val_bounds_auto": (
        "Fixed",
        f"set minimum scale is auto of {VALUE} to true\n"
        f"set maximum scale is auto of {VALUE} to true\n",
    ),
    "val_units_auto": (
        "Fixed",
        f"set major unit is auto of {VALUE} to true\nset minor unit is auto of {VALUE} to true\n",
    ),
    "val_number_format": (
        "Columns", f'set number format of tick labels of {VALUE} to "0.0"\n',
    ),
    "val_log": ("Columns", f"set scale type of {VALUE} to scale logarithmic\n"),
    "val_reversed": ("Columns", f"set reverse plot order of {VALUE} to true\n"),
    "val_deleted": (
        "Columns",
        "set has axis c axis exists false axis type value axis axis group primary axis\n",
    ),
    "val_title": (
        "Columns",
        f'set has title of {VALUE} to true\nset caption of axis title of {VALUE} to "Units"\n',
    ),
    "cat_reversed": ("Columns", f"set reverse plot order of {CATEGORY} to true\n"),
    "cat_reversed_off": ("Fixed", f"set reverse plot order of {CATEGORY} to false\n"),
    "cat_text": ("Columns", f"set category type of {CATEGORY} to category scale\n"),
    "cat_date": ("Columns", f"set category type of {CATEGORY} to time scale\n"),
    "grid_major_off": ("Columns", f"set has major gridlines of {VALUE} to false\n"),
    "grid_minor_on": ("Columns", f"set has minor gridlines of {VALUE} to true\n"),
    "grid_category_on": ("Columns", f"set has major gridlines of {CATEGORY} to true\n"),
    "x_bounds": (
        "Points", f"set minimum scale of {CATEGORY} to 5\nset maximum scale of {CATEGORY} to 50\n",
    ),
    "gap_width": ("Columns", "set gap width of chart group 1 of c to 50\n"),
    "overlap": ("Columns", "set overlap of chart group 1 of c to 20\n"),
    "vary_colors": ("Bare", "set vary by categories of chart group 1 of c to true\n"),
    "stacked": ("Columns", "set chart type of c to column stacked\n"),
    "percent_stacked": ("Columns", "set chart type of c to column stacked 100\n"),
    "labels_added": (
        "Columns", "repeat with k from 1 to 2\nset has data labels of series k of c to true\n"
        "end repeat\n",
    ),
    "labels_none": (
        "Fixed", "repeat with k from 1 to 2\nset has data labels of series k of c to false\n"
        "end repeat\n",
    ),
    "series_values": (
        "Columns", f"set formula of series 2 of c to {_formula('Data!$C$1', _CAT, _V3, 2)}\n",
    ),
    "series_shorter": (
        "Columns",
        "set formula of series 1 of c to "
        + _formula("Data!$B$1", "Data!$A$2:$A$5", "Data!$B$2:$B$5", 1) + "\n",
    ),
    "series_name_text": (
        "Columns", f"set formula of series 1 of c to {_formula(_FIRST, _CAT, _V1, 1)}\n",
    ),
    "series_name_none": (
        "Columns", f"set formula of series 1 of c to {_formula('', _CAT, _V1, 1)}\n",
    ),
    "series_categories_none": (
        "Columns", f"set formula of series 1 of c to {_formula('Data!$B$1', '', _V1, 1)}\n",
    ),
    "series_added": (
        "Columns",
        "make new series at c\n"
        f"set formula of series 3 of c to {_formula('Data!$D$1', _CAT, _V3, 3)}\n",
    ),
    "series_longer": (
        "Columns",
        "set formula of series 1 of c to "
        + _formula("Data!$B$1", "Data!$A$2:$A$9", "Data!$B$2:$B$9", 1) + "\n",
    ),
    "series_later_start": (
        "Columns",
        "set formula of series 1 of c to "
        + _formula("Data!$B$1", "Data!$A$4:$A$8", "Data!$B$4:$B$8", 1) + "\n",
    ),
    "series_other_cells": (
        "Columns",
        "set formula of series 1 of c to "
        + _formula("Data!$B$1", _CAT, "Data!$D$2:$D$8", 1) + "\n",
    ),
    "series_name_cell": (
        "Columns", f"set formula of series 1 of c to {_formula('Data!$D$1', _CAT, _V1, 1)}\n",
    ),
    "series_second_categories": (
        "Columns", f"set formula of series 2 of c to {_formula('Data!$C$1', _V3, _V2, 2)}\n",
    ),
    "series_first_categories": (
        "Columns", f"set formula of series 1 of c to {_formula('Data!$B$1', _V3, _V1, 1)}\n",
    ),
    "x_values_other": (
        "Points", "set formula of series 1 of c to "
        + _formula("Data!$B$12", "Data!$C$13:$C$16", "Data!$B$13:$B$16", 1) + "\n",
    ),
    "data_longer": (
        "Columns", 'set source data c source range "A1:C9" of worksheet "Data" of active workbook '
        "plot by by columns\n",
    ),
    "legend_top_right": (
        "Columns", "set position of legend object of c to legend position corner\n",
    ),
    "markers_line_none": ("Lines", "set marker style of series 1 of c to marker style none\n"),
    "series_removed": ("Columns", "delete series 2 of c\n"),
    "series_first_removed": ("Columns", "delete series 1 of c\n"),
    "series_color": ("Columns", "set color of interior object of series 2 of c to {255, 0, 0}\n"),
    "markers_one": ("Lines", "set marker style of series 1 of c to marker style circle\n"),
    "markers_none": ("Points", "set marker style of series 1 of c to marker style none\n"),
    "smooth_one": ("Points", "set smooth of series 1 of c to true\n"),
    "data_wider": (
        "Columns", 'set source data c source range "A1:D8" of worksheet "Data" of active workbook '
        "plot by by columns\n",
    ),
    "data_narrower": (
        "Columns", 'set source data c source range "A1:B8" of worksheet "Data" of active workbook '
        "plot by by columns\n",
    ),
    "data_shorter": (
        "Columns", 'set source data c source range "A1:C5" of worksheet "Data" of active workbook '
        "plot by by columns\n",
    ),
    "data_rows": (
        "Columns", 'set source data c source range "A1:C3" of worksheet "Data" of active workbook '
        "plot by by rows\n",
    ),
    "deleted": ("Columns", "delete o\n"),
}  # fmt: skip


# Windows: the same file, the changes a person makes by the Chart Design tab's key tips on a chart
# selected by Ctrl+Alt+5 (the sheet's first object) and Tab, and the axis's by ``chart_axis``
_W = {"wait": 1}
_PLACES = ("Columns", "Lines", "Points", "Share", "Bare", "Fixed", "Auto", "Bars")


def _design(chart: str, *keys: object) -> list[dict[str, Any]]:
    select: list[object] = [{"chord": ["ctrl", "alt", "5"]}, _W]
    select += [{"key": "tab"}, _W] * _PLACES.index(chart)
    add = [{"key": "alt"}, "JC", _W, "A", _W]
    return [{"op": "press_keys", "sheet": "Data", "select": "A20",
             "keys": [*select, *add, *keys, _W, {"key": "escape"}]}]  # fmt: skip


def _scale(chart: str, axis: str = "value", **given: object) -> list[dict[str, Any]]:
    return [{"op": "chart_axis", "sheet": "Data", "chart": chart, "axis": axis, **given}]


WINDOWS: dict[str, tuple[str, list[dict[str, Any]]]] = {
    "none": ("Columns", []),
    "ribbon_title_added": ("Bare", _design("Bare", "C", _W, "A")),
    "ribbon_title_none": ("Columns", _design("Columns", "C", _W, "N")),
    "ribbon_legend_added": ("Bare", _design("Bare", "L", _W, "R")),
    "ribbon_legend_top": ("Columns", _design("Columns", "L", _W, "T")),
    "ribbon_legend_none": ("Columns", _design("Columns", "L", _W, "N")),
    "ribbon_grid_minor_on": ("Columns", _design("Columns", "G", _W, "Z")),
    "ribbon_grid_category_on": ("Columns", _design("Columns", "G", _W, "V")),
    "ribbon_grid_major_off": ("Columns", _design("Columns", "G", _W, "H")),
    "ribbon_labels_added": ("Columns", _design("Columns", "D", _W, "O")),
    "ribbon_labels_none": ("Fixed", _design("Fixed", "D", _W, "N")),
    "ribbon_labels_moved": ("Fixed", _design("Fixed", "D", _W, "C")),
    "val_min": ("Columns", _scale("Columns", minimum_scale=5)),
    "val_max": ("Columns", _scale("Columns", maximum_scale=40)),
    "val_units": ("Columns", _scale("Columns", major_unit=10, minor_unit=2.5)),
    "val_min_fixed": ("Fixed", _scale("Fixed", minimum_scale=2)),
    "val_number_format": ("Columns", _scale("Columns", number_format="0.0")),
    "val_reversed": ("Columns", _scale("Columns", reverse_plot_order=True)),
    "cat_reversed": ("Columns", _scale("Columns", "category", reverse_plot_order=True)),
    "cat_reversed_off": ("Fixed", _scale("Fixed", "category", reverse_plot_order=False)),
    "cat_text": ("Columns", _scale("Columns", "category", category_type="category")),
    "cat_date": ("Columns", _scale("Columns", "category", category_type="time")),
}


def _select_data(chart: str, *keys: object) -> list[dict[str, Any]]:
    """Select Data opened on a chart, ``keys`` in it, and its OK."""
    (step,) = _design(chart)
    select = step["keys"][: 2 + 2 * _PLACES.index(chart)]
    opened = [{"key": "alt"}, _W, "JC", _W, "E", {"wait": 2}]
    # the list of series takes the focus, where Enter is OK
    done = [{"chord": ["alt", "s"]}, _W, {"picture": "data"}, {"key": "enter"}, _W]
    return [{**step, "keys": [*select, *opened, *keys, *done, {"picture": "after"},
                              {"key": "escape"}]}]  # fmt: skip


def _fields(button: str, *fields: tuple[str, str], down: int = 0) -> list[object]:
    """A button of Select Data by its letter, and references typed over its box's fields."""
    keys: list[object] = []
    if down:  # another series than the first, in their list
        keys += [{"chord": ["alt", "s"]}, _W, *[{"key": "down"}, _W] * down]
    keys += [{"chord": ["alt", button]}, {"wait": 2}]
    for letter, text in fields:
        keys += [{"chord": ["alt", letter]}, _W, text, _W] if letter else [text, _W]
    return [*keys, {"picture": "box"}, {"key": "enter"}, _W]


def _range(text: str, *then: object) -> list[dict[str, Any]]:
    """The chart's whole data range given, in its field at the top; Tab takes it in."""
    return _select_data("Columns", {"chord": ["alt", "d"]}, _W, text, {"key": "tab"}, _W, *then)


def _labels(text: str) -> list[object]:
    return _fields("t", ("", text))


# Windows: the Mac's cases of the same name, by Select Data
DATA: dict[str, tuple[str, list[dict[str, Any]]]] = {
    "none": ("Columns", []),
    "series_values": (
        "Columns", _select_data("Columns", *_fields("e", ("v", f"={_V3}"), down=1)),
    ),
    "series_other_cells": ("Columns", _select_data("Columns", *_fields("e", ("v", f"={_V3}")))),
    "series_shorter": (
        "Columns",
        _select_data("Columns", *_fields("e", ("v", "=Data!$B$2:$B$5")),
                     *_labels("=Data!$A$2:$A$5")),
    ),
    "series_longer": (
        "Columns",
        _select_data("Columns", *_fields("e", ("v", "=Data!$B$2:$B$9")),
                     *_labels("=Data!$A$2:$A$9")),
    ),
    "series_later_start": (
        "Columns",
        _select_data("Columns", *_fields("e", ("v", "=Data!$B$4:$B$8")),
                     *_labels("=Data!$A$4:$A$8")),
    ),
    "series_name_cell": (
        "Columns", _select_data("Columns", *_fields("e", ("n", "=Data!$D$1"))),
    ),
    "series_name_text": ("Columns", _select_data("Columns", *_fields("e", ("n", "First")))),
    "series_first_categories": ("Columns", _select_data("Columns", *_labels(f"={_V3}"))),
    "x_values_other": (
        "Points", _select_data("Points", *_fields("e", ("x", "=Data!$C$13:$C$16"))),
    ),
    "data_wider": ("Columns", _range("=Data!$A$1:$D$8")),
    "data_narrower": ("Columns", _range("=Data!$A$1:$B$8")),
    "data_shorter": ("Columns", _range("=Data!$A$1:$C$5")),
    "data_longer": ("Columns", _range("=Data!$A$1:$C$9")),
    "data_rows": ("Columns", _range("=Data!$A$1:$C$3", {"chord": ["alt", "w"]}, _W)),
}  # fmt: skip


def job(stamp: str) -> dict[str, Any]:
    from capture.chart_caches import _job

    made = _job(stamp, "chart-change", EXCEL, {c: steps for c, (_, steps) in WINDOWS.items()})
    made["purpose"] = "xlcraft charts: what changes to a formatted chart write"
    return made


def job_data(stamp: str) -> dict[str, Any]:
    from capture.chart_caches import _job

    made = _job(stamp, "chart-change-data", EXCEL, {c: steps for c, (_, steps) in DATA.items()})
    made["purpose"] = "xlcraft charts: what giving a formatted chart other cells writes"
    return made


def base(path: Path) -> None:
    import xlcraft
    from xlcraft import ChartAxis, DataLabels

    names = ["North", "South", "East", "West", "Central", "Coast", "Hills"]
    with xlcraft.new(now=dt.datetime(2026, 12, 18, 9, 0)) as book:
        book.rename_sheet("Sheet1", "Data")
        sheet = book["Data"]
        sheet.set_values(
            "A1",
            [["Region", "Q1", "Q2", "Q3"]]
            + [[n, 10 + 3 * k, 24 - 2 * k, 8 + k * k % 11] for k, n in enumerate(names)],
        )
        sheet.set_values(
            "A12", [["Size", "One", "Two"]] + [[10 * (k + 1), 3 + k, 12 - k] for k in range(4)]
        )
        sheet.add_chart("F1", "column", "A1:C8", title="Sales", legend="right", name="Columns")
        sheet.add_chart("F17", "line", "A1:C8", title="Sales", legend="bottom", name="Lines")
        sheet.add_chart("F33", "scatter", "A12:C16", title="Sizes", name="Points")
        sheet.add_chart("F49", "pie", "A1:B8", title="Share", name="Share")
        sheet.add_chart("F65", "column", "A1:B8", title=None, legend=None, name="Bare")
        sheet.add_chart(
            "F81", "column", "A1:C8", title="=Data!A1", name="Fixed",
            value_axis=ChartAxis(min=4, max=32, major_unit=7, minor_unit=1),
            category_axis=ChartAxis(reversed=True),
            data_labels=DataLabels(value=True, position="outside_end"),
        )  # fmt: skip
        sheet.add_chart("F97", "column", "A1:C8", name="Auto")
        sheet.add_chart("F113", "bar", "A1:C8", title="Sales", name="Bars")
        book.save(path)


def mac(only: list[str]) -> None:
    from capture.excel import BUILD, CONTAINER, ROOT, note_run
    from capture.keys_probe import osascript

    note_run("chart_change")
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, list[str]] = {}

    def edit(case: str, source: Path, path: Path, changes: list[tuple[str, str]]) -> None:
        shutil.copy(source, path)
        scripts = [
            'tell application "Microsoft Excel"\nset display alerts to false\nactivate\n'
            f'open workbook workbook file name "{path}" update links do not update links\n'
            "delay 1\nend tell"
        ]
        for chart, statements in changes:
            head = (
                'tell application "Microsoft Excel"\n'
                f'set o to chart object "{chart}" of worksheet "Data" of active workbook\n'
                "set c to chart of o\n"
            )
            blocks = [statements] if "repeat" in statements else statements.splitlines()
            scripts += [f"{head}{s}\nend tell" for s in blocks]
        scripts.append(
            'tell application "Microsoft Excel"\nsave active workbook\n'
            "close active workbook saving no\nset display alerts to true\nend tell"
        )
        for script in scripts:
            r = osascript(script)
            log.setdefault(case, []).append(f"{r.returncode} {(r.stdout + r.stderr).strip()[:200]}")
        shutil.copy(path, BUILD / path.name)

    formatted = CONTAINER / "chart_change_formatted_mac.xlsx"
    edit("formats", ROOT / "tests" / "captures" / BASE, formatted, list(FORMATS.items()))
    for case, (chart, statements) in CASES.items():
        if not only or case in only:
            edit(case, formatted, CONTAINER / f"change_{case}_mac.xlsx", [(chart, statements)])
    (BUILD / "chart_change_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps({k: [x for x in v if x[0] != "0"] for k, v in log.items()}, indent=1)[:9000])


def charts(path: Path) -> dict[str, str]:
    """Each chart of the workbook's one drawing: its object's name, and its part on one line."""
    with zipfile.ZipFile(path) as z:
        rels = dict(re.findall(
            r'Id="(rId\d+)"[^>]*Target="\.\./charts/([^"]+)"',
            z.read("xl/drawings/_rels/drawing1.xml.rels").decode(),
        ))  # fmt: skip
        frames = re.findall(
            r'<xdr:cNvPr id="\d+" name="([^"]+)".*?<c:chart [^>]*r:id="(rId\d+)"',
            z.read("xl/drawings/drawing1.xml").decode(), re.S,
        )  # fmt: skip
        return {
            name: re.sub(r"[\r\n]+", " ", z.read(f"xl/charts/{rels[rid]}").decode()).strip()
            for name, rid in frames
        }


def _rows(case: str, chart: str, saved: Path) -> str:
    """A case's line: the changed chart's part, or that the chart is gone."""
    found = charts(saved)
    if chart in found:
        return f"{case}\t{chart}\tpart\t{found[chart]}"
    return f"{case}\t{chart}\tgone\t{' '.join(found)}"


def record_windows(
    results: Path, name: str = "chart_change", cases: dict[str, Any] = WINDOWS
) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/chart_change.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}",
        "case\tchart\tkind\tvalue",
    ]
    for case, (chart, _) in cases.items():
        saved = results / "artifacts" / f"{case}.xlsx"
        lines.append(
            _rows(case, chart, saved) if saved.exists() else f"{case}\t{chart}\tnot saved\t"
        )
    target = ROOT / "tests" / "captures" / "windows" / f"{name}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def record(results: Path) -> Path:
    from capture.enter_accept import scrubbed
    from capture.excel import ROOT, mac_head

    folder = ROOT / "tests" / "captures"
    scrubbed(results / "chart_change_formatted_mac.xlsx", folder / EXCEL)
    log = json.loads((results / "chart_change_mac_log.json").read_text(encoding="utf-8"))
    lines = [
        mac_head("chart_change.py mac", results, "chart_change"),
        "case\tchart\tkind\tvalue",
    ]
    for case, (chart, _) in CASES.items():
        refused = [x for x in log[case][1:-1] if not x.startswith("0")]
        if refused:
            said = " ".join(refused[0].split())
            lines.append(f"{case}\t{chart}\trefused\t{said}")
            continue
        lines.append(_rows(case, chart, results / f"change_{case}_mac.xlsx"))
    target = folder / "chart_change_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    actions = ["base", "mac", "job", "job-data", "record", "record-windows", "record-data"]
    parser.add_argument("action", choices=actions)
    parser.add_argument("paths", nargs="*", help="mac: cases, all if none; else the folder")
    args = parser.parse_args()
    from capture.excel import ROOT

    if args.action == "base":
        base(ROOT / "tests" / "captures" / BASE)
        print(ROOT / "tests" / "captures" / BASE)
    elif args.action == "mac":
        mac(args.paths)
    elif args.action in ("job", "job-data"):
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        source = ROOT / "tests" / "captures" / EXCEL
        print(write_job(Path(args.paths[0]),
                        (job if args.action == "job" else job_data)(stamp), [source]))  # fmt: skip
    elif args.action == "record-data":
        print(record_windows(Path(args.paths[0]), "chart_change_data", DATA))
    else:
        print((record if args.action == "record" else record_windows)(Path(args.paths[0])))


if __name__ == "__main__":
    main()
