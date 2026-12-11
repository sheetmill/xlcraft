"""What Excel does building a pivot table over cells that are not empty: ``pivot_destination``.

    uv run python -m capture.pivot_destination job OUT_DIR       # the Windows job's folder
    uv run python -m capture.pivot_destination record RESULTS    # windows/pivot_destination.tsv

Excel is driven only by the job. One workbook per case, each xlio's ``pivot_refresh`` ``basic``
workbook (``tests/captures/xlio/files/pivot_refresh/basic.before.xlsx``: the source
``Data!A1:D9``, its pivot table ``PT`` at ``Pivot!A3:E8``), with in the way of a new table at
``Pivot!H3`` (rows Region, columns Product, the sum of Amount: H3:L8) a value at ``I5``, a table
over ``I5:J6``, or a merge of ``I5:J5``; or the new table at ``Pivot!B5``, over ``PT``; or nothing
(``clear``). The new table is built through the object model (the job format's ``pivot_table``:
``PivotCaches.Create`` and ``CreatePivotTable``, the fields then placed), with Excel's alerts off as
the runner keeps them, so a question takes its default answer. Excel for Mac's AppleScript makes no
pivot table. Recorded per case: the step's status and error, the sheet's pivot tables (name and
place), its tables, its merges and the cells I5 and J5.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
from pathlib import Path
from typing import Any

from capture import archives

BASE = archives.workbook(
    Path(__file__).resolve().parents[1]
    / "tests/captures/xlio/files/pivot_refresh/basic.before.xlsx"
)
# case -> (destination, what is in the way)
CASES: dict[str, tuple[str, str]] = {
    "clear": ("Pivot!H3", "nothing"),
    "value": ("Pivot!H3", "value"),
    "table": ("Pivot!H3", "table"),
    "merged": ("Pivot!H3", "merge"),
    "pivot": ("Pivot!B5", "pivot table"),
}


def base(path: Path, case: str) -> None:
    import xlio.edit

    with xlio.edit.open(BASE) as package:
        sheet = package.sheet("Pivot")
        what = CASES[case][1]
        if what == "value":
            sheet.set(5, 9, "in the way")
        elif what == "table":
            sheet.set(5, 9, "Head")
            sheet.set(5, 10, "Other")
            sheet.set(6, 9, 1)
            sheet.set(6, 10, 2)
            columns = [xlio.edit.TableColumn(id=k, name=n) for k, n in ((1, "Head"), (2, "Other"))]
            sheet.add_table(5, 9, 6, 10, columns=columns, name="InTheWay")
        elif what == "merge":
            sheet.merge(5, 9, 5, 10)
        package.save(path)


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-destination"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for case, (dest, _) in CASES.items():
        base(out / "files" / f"{case}.xlsx", case)
        steps: list[dict[str, Any]] = [
            {"op": "open"},
            {"op": "pivot_table", "id": case, "source": "Data!A1:D9", "destination": dest,
             "name": "New", "rows": ["Region"], "columns": ["Product"],
             "values": [{"field": "Amount", "function": "sum"}]},
            {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]  # fmt: skip
        workbooks.append({"file": f"{case}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: building one over a value, a table, a merge or another "
        "pivot table",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def places(path: Path) -> list[str]:
    import re
    import zipfile

    import xlio

    lines = []
    with zipfile.ZipFile(path) as z:  # every pivot table of the workbook (all are on Pivot)
        for part in sorted(
            n for n in z.namelist() if re.fullmatch(r"xl/pivotTables/[^/]+\.xml", n)
        ):
            xml = z.read(part).decode()
            name = re.search(r'<pivotTableDefinition\b[^>]*?\sname="([^"]*)"', xml)
            ref = re.search(r'<location\b[^>]*?\sref="([^"]*)"', xml)
            lines.append(f"pivot\t{name[1] if name else '?'}\t{ref[1] if ref else '?'}")
    with xlio.open(path) as book:
        sheet = book.sheet("Pivot")
        cells = {(c.row, c.column): c.value for c in sheet.cells()}
        lines += [f"table\t{t.name}\t{t.ref}" for t in sheet.tables]
        lines += [f"merge\t{m}" for m in sheet.merges]
        lines += [f"cell\tI5\t{cells.get((5, 9))!r}", f"cell\tJ5\t{cells.get((5, 10))!r}"]
    return lines


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/pivot_destination.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for case in CASES:
        step = steps.get(case, {})
        error = step.get("error") or {}
        why = str(error.get("description") or error.get("message") or "")[:160]
        lines.append(f"{case}\tstatus\t{step.get('status', 'absent')}\t{why}")
        saved = results / "artifacts" / f"{case}.win.xlsx"
        lines += [f"{case}\t{line}" for line in (places(saved) if saved.exists() else ["absent"])]
    target = ROOT / "tests" / "captures" / "windows" / "pivot_destination.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record"])
    parser.add_argument("path")
    args = parser.parse_args()
    if args.action == "job":
        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(job(Path(args.path), stamp))
    else:
        print(record(Path(args.path)))


if __name__ == "__main__":
    main()
