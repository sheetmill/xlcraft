"""Which pivot fields Excel gives a number format of their own: ``pivot_field_formats``.

    uv run python -m capture.pivot_field_formats job OUT_DIR       # the Windows job's folder
    uv run python -m capture.pivot_field_formats record RESULTS    # windows/pivot_field_formats.tsv

Excel is driven only by the job. One workbook per case, each xlio's ``pivot_refresh`` ``basic``
workbook (``tests/captures/xlio/files/pivot_refresh/basic.before.xlsx``: the source ``Data!A1:D9``,
Region, Product, Amount, Units). The job builds a new pivot table ``New`` at ``Pivot!H3``
(the job format's ``pivot_table``: the sum of Amount, Units placed as :data:`CASES` says, or
Region, a text field, on the rows or the columns), then
sets a field's number format through the object model (``pivot_settings``: ``PivotField.
NumberFormat``) and saves a copy, operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
Excel for Mac's AppleScript makes no pivot table. Recorded per case: the step's status, error
and result, and the saved table's ``pivotField`` elements and the cache's fields' ``numFmtId``.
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

BASE = archives.workbook(
    Path(__file__).resolve().parents[1]
    / "tests/captures/xlio/files/pivot_refresh/basic.before.xlsx"
)
# case -> (where Units goes in the build, the field whose number format is set)
CASES: dict[str, tuple[str, str]] = {
    "row": ("rows", "Units"),
    "column": ("columns", "Units"),
    "page": ("filters", "Units"),
    "none": ("", "Units"),
    "data_source": ("", "Amount"),
    "text_row": ("", "Region"),  # Region, a text field, on the rows
    "text_column": ("columns", "Region"),  # Units on the rows, Region on the columns
}


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-field-formats"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for case, (place, field) in CASES.items():
        shutil.copyfile(BASE, out / "files" / f"{case}.xlsx")
        build: dict[str, Any] = {
            "op": "pivot_table", "source": "Data!A1:D9", "destination": "Pivot!H3",
            "name": "New",
            "rows": ["Units"] if place == "rows" or case == "text_column" else ["Region"],
            "values": [{"field": "Amount", "function": "sum"}],
        }  # fmt: skip
        if place == "columns":
            build["columns"] = ["Region" if case == "text_column" else "Units"]
        if place == "filters":
            build["filters"] = ["Units"]
        steps: list[dict[str, Any]] = [
            {"op": "open"},
            build,
            {"op": "pivot_settings", "id": case, "pivot": "New",
             "settings": [{"field": field, "number_format": "0.00"}]},
            {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]  # fmt: skip
        workbooks.append({"file": f"{case}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: which fields take a number format of their own",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def fields(path: Path) -> list[str]:
    """The new table's pivot fields and its cache's fields' number formats."""
    lines = []
    with zipfile.ZipFile(path) as z:
        for name in sorted(z.namelist()):
            text = z.read(name).decode("utf-8", "replace")
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", name) and 'name="New"' in text:
                lines += [f"pivotField\t{m}" for m in re.findall(r"<pivotField\b[^>]*>", text)]
            elif re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", name):
                found = re.findall(r'<cacheField name="([^"]*)" numFmtId="(\d+)"', text)
                lines.append(f"cache\t{name}\t" + " ".join(f"{n}={f}" for n, f in found))
    return lines


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/pivot_field_formats.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for case in CASES:
        step = steps.get(case, {})
        error = step.get("error") or {}
        why = str(error.get("description") or error.get("message") or "")[:160]
        got = json.dumps(step.get("result"), sort_keys=True)
        lines.append(f"{case}\tstatus\t{step.get('status', 'absent')}\t{why}\t{got}")
        saved = results / "artifacts" / f"{case}.win.xlsx"
        lines += [f"{case}\t{line}" for line in (fields(saved) if saved.exists() else ["absent"])]
    target = ROOT / "tests" / "captures" / "windows" / "pivot_field_formats.tsv"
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
