"""Two filters on one field of a pivot table, by route and setting: ``pivot_two_filters``.

    uv run python -m capture.pivot_two_filters job OUT_DIR         # the Windows job's folder
    uv run python -m capture.pivot_two_filters record RESULTS      # windows/<suite>.tsv

Excel is driven only by the job. Each case has a workbook of its own (``pivot_group_build``'s
source, a pivot table of the sum of Amount by Item or by Date), "Allow multiple filters per
field" (``PivotTable.AllowMultipleFilters``) turned off or on, then two filters set on the row
field in turn: by the object model (``pivot_filter``: ``PivotFilters.Add2``), or by a person's
keys (``press_keys``: the Row Labels cell's menu, Alt+Down, its Label Filters, Value Filters or
Date Filters, and the dialog). The menu of a field of dates offers no label filters, so those
pairs are the object model's alone. Operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
Recorded per case: each step's status, then what ``pivot_set_filters`` records of the table.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
from pathlib import Path
from typing import Any

from capture.pivot_group_build import SOURCE, base
from capture.pivot_set_filters import SUM, tables

ROOT = Path(__file__).resolve().parents[1]
SUITE = "pivot_two_filters"
_WAIT = {"wait": 1}
_ENTER = {"key": "enter"}
# a filter -> the object model's arguments; the menu's keys and the dialog's text
FILTERS: dict[str, tuple[dict[str, Any], str, str]] = {
    "label": ({"type": "caption_contains", "value1": "e"}, "LA", "e"),
    "label2": ({"type": "caption_contains", "value1": "a"}, "LA", "a"),
    "value": ({"type": "value_is_greater_than", "value1": 64, "data_field": SUM}, "VG", "64"),
    "value2": ({"type": "value_is_greater_than", "value1": 300, "data_field": SUM}, "VG", "300"),
    "date": ({"type": "after", "value1": "2024-01-05", "whole_day": True}, "DA", "1/5/2024"),
    "date2": ({"type": "after", "value1": "2024-07-04", "whole_day": True}, "DA", "7/4/2024"),
}
PAIRS: dict[str, tuple[str, str, str]] = {  # the row field, its filters in turn
    "label_label": ("Item", "label", "label2"),
    "label_value": ("Item", "label", "value2"),
    "value_label": ("Item", "value2", "label"),
    "value_value": ("Item", "value", "value2"),
    "date_date": ("Date", "date", "date2"),
    "date_value": ("Date", "date", "value"),
    "value_date": ("Date", "value", "date"),
    "date_label": ("Date", "date", "label2"),
    "label_date": ("Date", "label2", "date"),
}
CASES = {
    f"{route}_{setting}_{pair}": (route, setting == "on", pair)
    for route in ("model", "menu")
    for setting in ("off", "on")
    for pair in PAIRS
    if route == "model" or not ("date" in pair and "label" in pair)
}


def _keys(kind: str) -> list[Any]:
    """The menu, the kind's submenu and item, the dialog's text over what it holds."""
    _, path, text = FILTERS[kind]
    opened = [{"chord": ["alt", "down"]}, _WAIT, path[0], _WAIT, path[1], _WAIT]
    if path[0] == "D":  # two items share A: it goes to After, Enter opens its dialog
        return [*opened, _ENTER, _WAIT, {"chord": ["ctrl", "a"]}, text, _ENTER, _WAIT]
    return [*opened, {"chord": ["ctrl", "a"]}, text, _ENTER, _WAIT]


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-two-filters"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    base(out / "base.xlsx")
    workbooks = []
    for case, (route, allowed, pair) in CASES.items():
        shutil.copyfile(out / "base.xlsx", out / "files" / f"{case}.xlsx")
        field, *kinds = PAIRS[pair]
        steps: list[dict[str, Any]] = [
            {"op": "open"},
            {"op": "pivot_table", "source": SOURCE, "destination": "Pivot!A3", "name": case,
             "rows": [field], "values": [{"field": "Amount", "function": "sum"}]},
            {"op": "pivot_filter", "pivot": case, "field": field, "clear": "all",
             "allow_multiple": allowed},
        ]  # fmt: skip
        for k, kind in enumerate(kinds, start=1):
            if route == "model":
                steps.append({"op": "pivot_filter", "id": f"{case}__{k}", "pivot": case,
                              "field": field, **FILTERS[kind][0]})  # fmt: skip
            else:
                steps.append({"op": "press_keys", "id": f"{case}__{k}", "sheet": "Pivot",
                              "select": "A3", "keys": _keys(kind)})  # fmt: skip
        steps += [
            {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": f"{case}.xlsx", "steps": steps})
    (out / "base.xlsx").unlink()
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: two filters on a field, by menu and object model",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def record(results: Path) -> Path:
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for case in CASES:
        for k in (1, 2):
            step = steps.get(f"{case}__{k}", {})
            why = " ".join(str((step.get("error") or {}).get("message") or "").split())[:160]
            lines.append(f"{case}\tstep\t{k}\t{step.get('status', 'absent')}\t{why}")
        saved = results / "artifacts" / f"{case}.win.xlsx"
        found = tables(saved)[case] if saved.exists() else ["absent"]
        lines += [f"{case}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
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
