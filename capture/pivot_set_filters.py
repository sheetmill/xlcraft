"""What Excel writes setting label, value and date filters on a pivot table: ``pivot_set_filters``.

    uv run python -m capture.pivot_set_filters job OUT_DIR         # the Windows job's folder
    uv run python -m capture.pivot_set_filters record RESULTS      # windows/<suite>.tsv and the
                                                                   # workbook Excel saved

Excel is driven only by the job. The source is ``pivot_group_build``'s (``Data!A1:E13``: Item,
Date, Num, Region, Amount). Each case of :data:`CASES` has a pivot table of its own (the job
format's ``pivot_table``: the sum of Amount by Item, by Date, or by Region and Item), :data:`STEP`
rows under the one before on sheet ``Pivot``, and takes its filters through the object model
(``pivot_filter``: ``PivotFilters.Add2``, ``AllowMultipleFilters``, the clears). The cases of
:data:`APART`, which Excel may refuse or which change the source first (``write``), have a
workbook each. Operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
Excel for Mac's scripting sets no pivot filter. Recorded per case: each step's status, the table's
``filters`` element (the workbook of :data:`CASES` is kept, without names and paths), its own tag
and its filtered field's, its place, and its cells. The relative dates count from the day the
header names.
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

from capture.pivot_group_build import SOURCE, base

ROOT = Path(__file__).resolve().parents[1]
SUITE = "pivot_set_filters"
STEP = 24
SUM = "Sum of Amount"
Filter = dict[str, Any]


def _f(field: str, kind: str, *values: Any, **more: Any) -> Filter:
    named = {f"value{k + 1}": v for k, v in enumerate(values)}
    return {"field": field, "type": kind, **named, **more}


def _value(kind: str, *values: float) -> Filter:
    return _f("Item", kind, *values, data_field=SUM)


_DAYS = ("2024-01-05", "2024-06-15")
_RELATIVE = [
    *(f"date_{d}" for d in ("tomorrow", "today", "yesterday")),
    *(f"date_{w}_{p}" for p in ("week", "month", "quarter", "year")
      for w in ("next", "this", "last")),
    "year_to_date",
]  # fmt: skip
_PERIODS = [
    *(f"all_dates_in_period_quarter{q}" for q in range(1, 5)),
    *(f"all_dates_in_period_{m}" for m in (
        "january", "february", "march", "april", "may", "june", "july", "august", "september",
        "october", "november", "december")),
]  # fmt: skip
# case -> the table's rows, its filters in turn
CASES: dict[str, tuple[list[str], list[Filter]]] = {
    **{f"l_{k}": (["Item"], [_f("Item", f"caption_{k}", "a")]) for k in (
        "does_not_equal", "begins_with", "does_not_begin_with", "ends_with", "does_not_end_with",
        "contains", "does_not_contain", "is_greater_than", "is_greater_than_or_equal_to",
        "is_less_than", "is_less_than_or_equal_to")},
    "l_equals": (["Item"], [_f("Item", "caption_equals", "Apple")]),
    "l_is_between": (["Item"], [_f("Item", "caption_is_between", "b", "d")]),
    "l_is_not_between": (["Item"], [_f("Item", "caption_is_not_between", "b", "d")]),
    "l_wildcard": (["Item"], [_f("Item", "caption_equals", "?a*")]),
    **{f"v_{k}": (["Item"], [_value(f"value_{k}", 64)]) for k in (
        "equals", "does_not_equal", "is_greater_than", "is_greater_than_or_equal_to",
        "is_less_than", "is_less_than_or_equal_to")},
    "v_is_between": (["Item"], [_value("value_is_between", 16, 513)]),
    "v_is_not_between": (["Item"], [_value("value_is_not_between", 16, 513)]),
    "t_top_count": (["Item"], [_value("top_count", 3)]),
    "t_bottom_count": (["Item"], [_value("bottom_count", 3)]),
    "t_top_percent": (["Item"], [_value("top_percent", 50)]),
    "t_bottom_percent": (["Item"], [_value("bottom_percent", 10)]),
    "t_top_sum": (["Item"], [_value("top_sum", 2000)]),
    "t_bottom_sum": (["Item"], [_value("bottom_sum", 100)]),
    **{f"d_{k}": (["Date"], [_f("Date", k, _DAYS[0], whole_day=True)]) for k in (
        "specific_date", "not_specific_date", "before", "before_or_equal_to", "after",
        "after_or_equal_to")},
    "d_between": (["Date"], [_f("Date", "date_between", *_DAYS, whole_day=True)]),
    "d_not_between": (["Date"], [_f("Date", "date_not_between", *_DAYS, whole_day=True)]),
    **{f"r_{k}": (["Date"], [_f("Date", k)]) for k in _RELATIVE},
    **{f"p_{k.removeprefix('all_dates_in_period_')}": (["Date"], [_f("Date", k)])
       for k in _PERIODS},
    # an inner field's; a label and a value filter on two fields; allowed on one field; cleared
    "inner_top": (["Region", "Item"], [_value("top_count", 2)]),
    "two_fields": (["Region", "Item"], [_f("Region", "caption_equals", "East"),
                                        _value("top_count", 2)]),
    "allowed": (["Item"], [_f("Item", "caption_contains", "e", allow_multiple=True),
                           _value("top_count", 2)]),
    "cleared": (["Item"], [_value("top_count", 2), {"field": "Item", "clear": "value"}]),
    "cleared_all": (["Region", "Item"], [_f("Region", "caption_equals", "East"),
                                         _value("top_count", 2),
                                         {"field": "Item", "clear": "all"}]),
}  # fmt: skip
# one workbook each: a second filter on a field the table does not allow two on, of the same kind
# and of another; a negative sum; the source changed and the table not refreshed
APART: dict[str, tuple[list[str], list[Filter]]] = {
    "second_label": (["Item"], [_f("Item", "caption_contains", "e"),
                                _f("Item", "caption_begins_with", "E")]),
    "second_value": (["Item"], [_f("Item", "caption_contains", "e"), _value("top_count", 2)]),
    "negative_sum": (["Item"], [_value("top_sum", -5)]),
    "stale": (["Item"], [_value("top_count", 2)]),
}  # fmt: skip


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-set-filters"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    base(out / "files" / f"{SUITE}.xlsx")

    def steps(case: str, row: int, rows: list[str], filters: list[Filter]) -> list[dict[str, Any]]:
        made: list[dict[str, Any]] = [{
            "op": "pivot_table", "source": SOURCE, "destination": f"Pivot!A{row}", "name": case,
            "rows": rows, "values": [{"field": "Amount", "function": "sum"}],
        }]  # fmt: skip
        if case == "stale":
            made.append({"op": "write", "range": "Data!E2", "values": [[90000]]})
        return made + [
            {"op": "pivot_filter", "id": f"{case}__{k + 1}", "pivot": case, **f}
            for k, f in enumerate(filters)
        ]

    def book(name: str, inside: list[dict[str, Any]]) -> dict[str, Any]:
        return {"file": f"{name}.xlsx", "steps": [
            {"op": "open"}, *inside,
            {"op": "save_as", "name": f"{name}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]}  # fmt: skip

    together = [
        s for k, (case, (rows, filters)) in enumerate(CASES.items())
        for s in steps(case, 3 + k * STEP, rows, filters)
    ]  # fmt: skip
    workbooks = [book(SUITE, together)]
    for case, (rows, filters) in APART.items():
        shutil.copyfile(out / "files" / f"{SUITE}.xlsx", out / "files" / f"{case}.xlsx")
        workbooks.append(book(case, steps(case, 3, rows, filters)))
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: label, value and date filters set on a table",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def tables(data: Path) -> dict[str, list[str]]:
    """Each pivot table's filters, its tag, its fields with a filter, its place and its cells."""
    import xlio

    parts = []
    with zipfile.ZipFile(data) as z:
        for name in sorted(z.namelist()):
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", name):
                rels = z.read(f"xl/pivotTables/_rels/{name.rpartition('/')[2]}.rels").decode()
                cache = re.search(r'Target="\.\./([^"]*pivotCacheDefinition\d+\.xml)"', rels)
                assert cache is not None
                fields = re.findall(
                    r'<cacheField name="([^"]*)"', z.read(f"xl/{cache[1]}").decode()
                )
                parts.append((z.read(name).decode(), fields))
    with xlio.open(data) as book:
        cells = list(book["Pivot"].cells())
    out = {}
    for text, fields in parts:
        head = re.search(r"<pivotTableDefinition\b[^>]*>", text)
        own = re.search(r'\sname="([^"]*)"', head[0] if head else "")
        place = re.search(r'<location ref="([^"]*)"', text)
        assert head is not None
        assert own is not None
        assert place is not None
        filters = re.search(r"<filters\b.*</filters>", text, re.S)
        flags = re.findall(r'\s((?!xmlns|xr:|mc:|cacheId|name)[\w:]+="[^"]*")', head[0])
        lines = [f"filters\t{filters[0] if filters else ''}", "table\t" + " ".join(flags)]
        for k, tag in enumerate(re.findall(r"<pivotField\b[^>]*>", text)):
            if "axis=" in tag:
                lines.append(f"field\t{fields[k]}\t{tag}")
        lines.append(f"place\t{place[1]}")
        top = int(re.findall(r"\d+", place[1])[0])
        lines += [f"cell\t{c.column},{c.row - top + 1}\t{c.value!r}" for c in cells
                  if top <= c.row < top + STEP - 1]  # fmt: skip
        out[own[1]] = lines
    return out


def record(results: Path) -> Path:
    from capture.enter_accept import scrubbed

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    found = tables(results / "artifacts" / f"{SUITE}.win.xlsx")
    for case in APART:
        saved = results / "artifacts" / f"{case}.win.xlsx"
        if saved.exists():
            found |= tables(saved)
    today = next(line for line in found["r_date_today"] if line.startswith("filters"))
    serial = re.search(r'type="today" val="(\d+)"', today)
    assert serial is not None
    day = dt.date(1899, 12, 30) + dt.timedelta(days=int(serial[1]))
    lines = [
        f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}; relative dates count from {day}"
    ]
    for case, (_, filters) in {**CASES, **APART}.items():
        for k in range(len(filters)):
            step = steps.get(f"{case}__{k + 1}", {})
            why = " ".join(str((step.get("error") or {}).get("message") or "").split())[:160]
            lines.append(f"{case}\tstep\t{k + 1}\t{step.get('status', 'absent')}\t{why}")
        lines += [f"{case}\t{line}" for line in found.get(case, ["absent"])]
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
    scrubbed(results / "artifacts" / f"{SUITE}.win.xlsx", target.with_suffix(".xlsx"))
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record"])
    parser.add_argument("path")
    args = parser.parse_args()
    if args.action == "job":
        print(job(Path(args.path), dt.datetime.now().strftime("%Y%m%d-%H%M%S")))
    else:
        print(record(Path(args.path)))


if __name__ == "__main__":
    main()
