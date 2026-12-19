"""What Excel writes into a chart's caches, and what a save without edits does to them.

    uv run python -m capture.chart_caches base                      # the base, into tests/captures/
    uv run python -m capture.chart_caches job DIR                   # Windows job: the cache cases
    uv run python -m capture.chart_caches mac                       # drive Excel for Mac
    uv run python -m capture.chart_caches stale-base PLATFORM SAVED # the stale base, from a save
    uv run python -m capture.chart_caches stale-job DIR             # Windows job: the stale cases
    uv run python -m capture.chart_caches stale-mac                 # drive Excel for Mac
    uv run python -m capture.chart_caches record PLATFORM RESULTS [STALE_RESULTS]

The base (``base``, built with openpyxl, which writes charts without caches): sheet ``D`` holds
eight rows of data under headers, a column each of dates, plain numbers, percentages, numbers with
blanks, numbers with errors (``NA()``, ``1/0``), numbers with texts, logicals, formulas over the
plain numbers, two columns of labels for multi-level categories (the outer label only on a group's
first row) and numbers each in a format of its own; sheet ``C`` holds a chart over each column
(dates as categories), a scatter chart, a chart with the labels as categories and one with both
label columns; sheet ``H`` a small table and two charts over it, one plotting visible cells only
(``plotVisOnly``) and one not; sheet ``F`` a filtered list and a chart over it. Each case
(``CASES``) opens a copy of the base, makes its edit by the object model and saves: ``none``
shows the caches Excel writes from nothing; the others show which caches an edit rewrites and how.

The stale base (``stale-base``) is a platform's own ``none`` save, scrubbed, with the first
chart's value cache set to 999 at every point and the label chart's category cache to ``old``:
caches that disagree with their cells, as a file may hold them. Its cases (``STALE``) save it with
no edit, after a full recalculation, and after an edit of an unrelated cell: whether Excel rewrites
caches it was not asked to. Nothing here drives Excel unless told to.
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

BASE = "chart_caches_base.xlsx"
CASES: dict[str, list[dict[str, Any]]] = {
    "none": [],
    "set_value": [{"op": "write", "range": "D!B3", "values": [[20]]}],
    "set_text": [{"op": "write", "range": "D!B4", "values": [["word"]]}],
    "clear_value": [{"op": "clear", "range": "D!B5", "what": "contents"}],
    "number_format": [{"op": "format", "range": "D!B2:B9", "number_format": "0.00"}],
    "label": [{"op": "write", "range": "D!J3", "values": [["Lyon"]]}],
    "hide_row": [{"op": "hide", "rows": "H!4:4", "hidden": True}],
    "filter": [
        {"op": "autofilter", "range": "F!A1:B9", "field": 2, "operator": "and", "criteria1": ">3"}
    ],
}
STALE: dict[str, list[dict[str, Any]]] = {
    "stale_none": [],
    "stale_full": [{"op": "calculate", "kind": "full"}],
    "stale_other": [{"op": "write", "range": "D!Z1", "values": [[1]]}],
}
# the base's charts: (title, values column, categories column or columns, kind)
CHARTS = [
    ("num", "B", "A", "line"),
    ("pct", "C", "A", "line"),
    ("gaps", "D", "A", "line"),
    ("gaps_zero", "D", "A", "line"),
    ("gaps_span", "D", "A", "line"),
    ("errs", "E", "A", "line"),
    ("texts", "F", "A", "line"),
    ("flags", "G", "A", "line"),
    ("formula", "H", "A", "line"),
    ("mixed", "K", "A", "column"),
    ("labels", "B", "J", "column"),
    ("multi", "B", "I:J", "column"),
    ("scatter", "C", "B", "scatter"),
]
_FORMATS = ["0.00", "#,##0", '"$"#,##0.00', "0%", "0.0E+00", "# ?/?", "@", "General"]


def base(path: Path) -> None:
    import openpyxl
    from openpyxl.chart import BarChart, LineChart, Reference, ScatterChart, Series

    wb = openpyxl.Workbook()
    d = wb.active
    d.title = "D"
    d.append(
        [
            "Day",
            "Num",
            "Pct",
            "Gaps",
            "Errs",
            "Texts",
            "Flags",
            "Formula",
            "Region",
            "City",
            "Mixed",
        ]
    )
    cities = ["Paris", "Rome", "Oslo", "Bern", "Kyiv", "Riga", "Bonn", "Nice"]
    for k in range(8):
        r = k + 2
        d.append(
            [
                dt.date(2026, 1, 1 + k),
                [1, 2, 2.5, 4, 5, 6, 7, 8][k],
                (k + 1) / 10,
                [1, None, 3, None, 5, 6, None, 8][k],
                [1, "=NA()", 3, "=1/0", 5, 6, 7, 8][k],
                [1, "x", 3, "4", 5, 6, 7, 8][k],
                [True, False, True, True, False, True, False, True][k],
                f"=B{r}*2",
                "North" if k == 0 else "South" if k == 4 else None,
                cities[k],
                k + 1,
            ]
        )
        d.cell(r, 1).number_format = "yyyy-mm-dd"
        d.cell(r, 3).number_format = "0.0%"
        d.cell(r, 11).number_format = _FORMATS[k]
    c = wb.create_sheet("C")
    for n, (title, values, cats, kind) in enumerate(CHARTS):
        col = openpyxl.utils.column_index_from_string(values)
        first, _, last = cats.partition(":")
        c1 = openpyxl.utils.column_index_from_string(first)
        c2 = openpyxl.utils.column_index_from_string(last or first)
        if kind == "scatter":
            chart = ScatterChart()
            series = Series(
                Reference(d, min_col=col, min_row=2, max_row=9),
                Reference(d, min_col=c1, min_row=2, max_row=9),
                title_from_data=False,
            )
            chart.series.append(series)
        else:
            chart = LineChart() if kind == "line" else BarChart()
            chart.add_data(Reference(d, min_col=col, min_row=1, max_row=9), titles_from_data=True)
            chart.set_categories(Reference(d, min_col=c1, max_col=c2, min_row=2, max_row=9))
        chart.title = title
        if title.startswith("gaps"):
            chart.display_blanks = {"gaps": "gap", "gaps_zero": "zero", "gaps_span": "span"}[title]
        c.add_chart(chart, f"{'AJ'[n % 2]}{1 + 16 * (n // 2)}")
    h = wb.create_sheet("H")
    for row in [["Item", "Value"], *([f"i{k}", k * 10] for k in range(1, 9))]:
        h.append(row)
    for n, visible in enumerate((True, False)):
        chart = LineChart()
        chart.add_data(Reference(h, min_col=2, min_row=1, max_row=9), titles_from_data=True)
        chart.set_categories(Reference(h, min_col=1, min_row=2, max_row=9))
        chart.title = f"visible_only_{visible}"
        chart.plot_visible_only = visible
        h.add_chart(chart, f"D{1 + 16 * n}")
    f = wb.create_sheet("F")
    for row in [["Item", "Value"], *([f"f{k}", k] for k in range(1, 9))]:
        f.append(row)
    chart = LineChart()
    chart.add_data(Reference(f, min_col=2, min_row=1, max_row=9), titles_from_data=True)
    chart.set_categories(Reference(f, min_col=1, min_row=2, max_row=9))
    chart.title = "filtered"
    f.add_chart(chart, "D1")
    f.auto_filter.ref = "A1:B9"
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    _plot_hidden(path)


def _plot_hidden(path: Path) -> None:
    """``plotVisOnly`` off in the chart titled ``visible_only_False``.

    openpyxl ignores the ``plot_visible_only`` set above, and writes it on.
    """
    with zipfile.ZipFile(path) as z:
        parts = [(info, z.read(info)) for info in z.infolist()]
    done = 0
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in parts:
            if info.filename.startswith("xl/charts/chart") and b"visible_only_False" in data:
                data, n = re.subn(rb'<plotVisOnly val="1"\s*/>', b'<plotVisOnly val="0"/>', data)
                done += n
            z.writestr(info, data)
    assert done == 1, done


def _job(
    stamp: str, name: str, source: str, cases: dict[str, list[dict[str, Any]]]
) -> dict[str, Any]:
    close = {"op": "close", "save": False}
    books = [
        {
            "file": source,
            "steps": [
                {"op": "open"},
                *({**s, "id": f"{case}_{i}"} for i, s in enumerate(steps)),
                {"op": "save_as", "name": f"{case}.xlsx", "format": "xlsx"},
                close,
            ],
        }
        for case, steps in cases.items()
    ]
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-{name}",
        "package": "xlcraft",
        "purpose": "xlcraft charts: what Excel writes into chart caches after an edit or a save",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def edit_with_xlcraft(base: Path, out: Path, platform: str, steps: list[dict[str, Any]]) -> None:
    """A case made by xlcraft on ``base``, saved to ``out``."""
    import xlcraft
    from xlcraft import filters

    with xlcraft.open(base, platform=platform, on_notice="ignore") as book:  # type: ignore[arg-type]
        for step in steps:
            op = step["op"]
            if op == "calculate":
                continue  # the save recomputes what Excel would
            if op == "refresh_pivot":
                held = next(t for t in book.pivot_tables if t.name == step["pivot"])
                book[held.sheet].refresh_pivot(held.name)
                continue
            if op == "hide":
                name, rows = step["rows"].split("!")
                book[name].hide_rows(rows.split(":")[0])
                continue
            name, ref = step["range"].split("!")
            sheet = book[name]
            if op == "write":
                sheet.set(ref, step["values"][0][0])
            elif op == "clear":
                sheet.clear(ref, "contents")
            elif op == "format":
                sheet.format(ref, number_format=step["number_format"])
            elif op == "autofilter":
                criterion = step["criteria1"]
                assert criterion.startswith(">")
                if sheet._filter_state()[0] is None:
                    sheet.add_autofilter(ref)
                first = ref.split(":")[0].rstrip("0123456789")
                column = chr(ord(first) + step["field"] - 1)
                sheet.filter_column(column, filters.Compare("greater_than", float(criterion[1:])))
            else:
                raise ValueError(op)
        book.save(out)


def _mac_line(step: dict[str, Any]) -> list[str]:
    def at(ref: str) -> str:
        sheet, cells = ref.split("!")
        return f'range "{cells}" of worksheet "{sheet}" of active workbook'

    op = step["op"]
    if op == "write":
        v = step["values"][0][0]
        return [f"set value of {at(step['range'])} to {json.dumps(v)}"]
    if op == "clear":
        return [f"clear contents {at(step['range'])}"]
    if op == "format":
        return [f'set number format of {at(step["range"])} to "{step["number_format"]}"']
    if op == "hide":
        return [f"set hidden of entire row of {at(step['rows'].replace(':', ':'))} to true"]
    if op == "autofilter":
        return [
            f"autofilter range {at(step['range'])} field {step['field']} "
            f'criteria1 "{step["criteria1"]}"'
        ]
    if op == "calculate":
        return ["calculate full"]
    raise ValueError(op)


def _mac(source: Path, cases: dict[str, list[dict[str, Any]]], prefix: str) -> None:
    from capture.excel import BUILD, CONTAINER, note_run
    from capture.keys_probe import osascript

    note_run(prefix)
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, list[str]] = {}
    osascript('tell application "Microsoft Excel"\nset display alerts to false\nend tell')
    for case, steps in cases.items():
        path = CONTAINER / f"{prefix}_{case}_mac.xlsx"
        shutil.copy(source, path)
        osascript(
            'tell application "Microsoft Excel"\nactivate\n'
            f'open workbook workbook file name "{path}" update links do not update links\n'
            "delay 1\nend tell"
        )
        for step in steps:
            for line in _mac_line(step):
                r = osascript(f'tell application "Microsoft Excel"\n{line}\nend tell')
                log.setdefault(case, []).append(f"{r.returncode} {r.stderr.strip()[:160]}")
        osascript(
            'tell application "Microsoft Excel"\nsave active workbook\n'
            "close active workbook saving no\nend tell"
        )
        shutil.copy(path, BUILD / path.name)
    osascript('tell application "Microsoft Excel"\nset display alerts to true\nend tell')
    (BUILD / f"{prefix}_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:3000])


def stale_base(saved: Path, target: Path) -> None:
    """``saved``, a platform's ``none`` save, scrubbed, with two caches made stale."""
    from capture.enter_accept import scrubbed

    scrubbed(saved, target)
    with zipfile.ZipFile(target) as z:
        parts = [(info, z.read(info)) for info in z.infolist()]
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in parts:
            text = data.decode("utf-8") if info.filename.startswith("xl/charts/chart") else None
            if text is not None and "<a:t>num</a:t>" in text:
                text = re.sub(
                    r"(<c:val>.*?<c:numCache>.*?)(</c:numCache>)",
                    lambda m: (
                        re.sub(r"<c:v>[^<]*</c:v>", "<c:v>999</c:v>", m.group(1)) + m.group(2)
                    ),
                    text,
                    count=1,
                    flags=re.S,
                )
                data = text.encode("utf-8")
            elif text is not None and "<a:t>labels</a:t>" in text:
                text = re.sub(
                    r"(<c:cat>.*?<c:strCache>.*?)(</c:strCache>)",
                    lambda m: (
                        re.sub(r"<c:v>[^<]*</c:v>", "<c:v>old</c:v>", m.group(1)) + m.group(2)
                    ),
                    text,
                    count=1,
                    flags=re.S,
                )
                data = text.encode("utf-8")
            z.writestr(info, data)


def record(platform: str, results: Path, stale: Path | None) -> Path:
    from capture.chart_read import rows
    from capture.excel import ROOT, headed, mac_head

    folder = ROOT / "tests" / "captures"
    lines: list[str] = []
    for cases, where in ((CASES, results), (STALE, stale)):
        if where is None:
            continue
        if platform == "windows":
            result = json.loads((where / "result.json").read_text(encoding="utf-8"))
            lines.append(
                f"# capture/chart_caches.py job {result['job_id']} (manifest_sha256 "
                f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
            )
            files = {c: where / "artifacts" / f"{c}.xlsx" for c in cases}
        else:
            prefix = "caches" if cases is CASES else "stale"
            action = "mac" if cases is CASES else "stale-mac"
            lines.append(mac_head(f"chart_caches.py {action}", where, prefix))
            files = {c: where / f"{prefix}_{c}_mac.xlsx" for c in cases}
        lines += [f"{case}\t{line}" for case, path in files.items() for line in rows(path)]
    target = folder / (
        "windows/chart_caches.tsv" if platform == "windows" else "chart_caches_mac.tsv"
    )
    target.write_text(headed("case\tpart\twhere\tfield\tvalues", lines), encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "action", choices=["base", "job", "mac", "stale-base", "stale-job", "stale-mac", "record"]
    )
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.accept import write_job
    from capture.excel import BUILD, ROOT

    folder = ROOT / "tests" / "captures"
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    if args.action == "base":
        base(folder / BASE)
        print(folder / BASE)
    elif args.action == "job":
        print(
            write_job(
                Path(args.paths[0]), _job(stamp, "chart-caches", BASE, CASES), [folder / BASE]
            )
        )
    elif args.action == "mac":
        _mac(folder / BASE, CASES, "caches")
    elif args.action == "stale-base":
        name = (
            "windows/chart_stale_base.xlsx"
            if args.paths[0] == "windows"
            else "chart_stale_base_mac.xlsx"
        )
        stale_base(Path(args.paths[1]), folder / name)
        print(folder / name)
    elif args.action == "stale-job":
        source = folder / "windows" / "chart_stale_base.xlsx"
        print(
            write_job(Path(args.paths[0]), _job(stamp, "chart-stale", source.name, STALE), [source])
        )
    elif args.action == "stale-mac":
        _mac(folder / "chart_stale_base_mac.xlsx", STALE, "stale")
        print(BUILD)
    else:
        stale = Path(args.paths[2]) if len(args.paths) > 2 else None
        print(record(args.paths[0], Path(args.paths[1]), stale))


if __name__ == "__main__":
    main()
