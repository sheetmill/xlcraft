"""A field on a pivot table's rows or columns put among its values too, by a person's keys.

    uv run python -m capture.pivot_add_values job OUT_DIR         # the Windows job's folder
    uv run python -m capture.pivot_add_values record RESULTS      # windows/pivot_add_values.tsv

Windows only. Each case opens ``pivot_group_build``'s ``item_columns.xlsx`` (the sum of Amount by
Region and Item) and goes by keys to the PivotTable Fields pane (F6 three times, Tab), down to a
field of its list, and opens the field's menu (Shift+F10): Add to Report Filter, Add to Row
Labels, Add to Column Labels, Add to Values, whose fourth is chosen. Operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
Recorded per case: the saved copy's row, column, page and data fields as the table's part holds
them (``-2`` is Σ Values), each field's ``axis`` and ``dataField``, and the cells of the table.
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

from capture import archives
from capture.pivot_group_build import HEADER

ROOT = Path(__file__).resolve().parents[1]
SUITE = "pivot_add_values"
BUILT = archives.workbook(ROOT / "tests/captures/windows/pivot_group_build/item_columns.xlsx")
_PAUSE = {"wait": 0.5}


def _add(*fields: str) -> list[Any]:
    """The keys that put each of ``fields`` among the values, from a cell of the table."""
    keys: list[Any] = []
    for field in fields:
        for key in ("f6", "f6", "f6", "tab", *["down"] * HEADER.index(field)):
            keys += [{"key": key}, _PAUSE]
        keys += [{"key": "shift_f10"}, {"wait": 1}]
        for _ in range(4):
            keys += [{"key": "down"}, _PAUSE]
        keys += [{"key": "enter"}, {"wait": 2}]
    return keys


CASES: dict[str, tuple[str, ...]] = {
    "row_field": ("Region",),
    "column_field": ("Item",),
    "off_the_table": ("Num",),
}


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-add-values"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for case, fields in CASES.items():
        shutil.copyfile(BUILT, out / "files" / f"{case}.xlsx")
        workbooks.append({"file": f"{case}.xlsx", "steps": [
            {"op": "open"},
            {"op": "press_keys", "id": case, "sheet": "Pivot", "select": "A5",
             "keys": _add(*fields)},
            {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]})  # fmt: skip
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: a row or column field added to the values by the field "
        "list's menu",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def table(path: Path) -> list[str]:
    """What the saved copy's pivot table holds, as the module says."""
    import xlcraft

    if not path.exists():
        return ["absent"]
    with zipfile.ZipFile(path) as z:
        text = z.read("xl/pivotTables/pivotTable1.xml").decode("utf-8")
    lines = []
    for tag in ("rowFields", "colFields", "pageFields"):
        found = re.search(rf"<{tag}\b.*?</{tag}>", text, re.S)
        held = re.findall(r'<(?:field x|pageField fld)="(-?\d+)"', found[0]) if found else []
        lines.append(f"{tag}\t{'; '.join(held)}")
    for m in re.findall(r"<dataField\b[^>]*>", text):
        lines.append(f"dataField\t{m}")
    for name, m in zip(HEADER, re.findall(r"<pivotField\b[^>]*>", text), strict=False):
        a = dict(re.findall(r'(\w+)="([^"]*)"', m))
        lines.append(f"pivotField\t{name}\taxis={a.get('axis')}\tdataField={a.get('dataField')}")
    ref = re.search(r'<location ref="([^"]*)"', text)
    assert ref is not None
    with xlcraft.open(path) as book:
        for row in book["Pivot"].cells(ref[1]):
            lines.append("cells\t" + "\t".join("" if c.value is None else str(c.value)
                                               for c in row))  # fmt: skip
    return lines


def record(results: Path) -> Path:
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for case in CASES:
        lines.append(f"{case}\tstep\t{steps.get(case, {}).get('status', 'absent')}")
        found = table(results / "artifacts" / f"{case}.win.xlsx")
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
