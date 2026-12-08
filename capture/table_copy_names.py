"""The name Excel gives a table copied with its cells: ``table_copy_names``.

    uv run python -m capture.table_copy_names job OUT_DIR          # the Windows job's folder
    uv run python -m capture.table_copy_names record RESULTS       # windows/table_copy_names.tsv
    uv run python -m capture.table_copy_names mac                  # Excel for Mac: drives it
    uv run python -m capture.table_copy_names mac-record BUILD     # table_copy_names_mac.tsv

Excel is driven only by the job and the ``mac`` action. One workbook per case, built with
openpyxl: tables of two columns and two rows on sheet ``Data`` (and ``Two``), named and numbered
as the case says. Each copy is ``Range.Copy`` of a whole table onto an empty place (the job
format's ``copy_range``; AppleScript's ``copy range`` with a destination). Recorded per case: every
table's sheet, ``id``, name and range after the copies.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
from pathlib import Path
from typing import Any

# case -> (tables: (sheet, name, ref), copies: (source range, destination))
CASES: dict[str, tuple[list[tuple[str, str, str]], list[tuple[str, str]]]] = {
    "one": ([("Data", "Sales", "A1:B3")], [("Data!A1:B3", "Data!D1")]),
    "one_twice": (
        [("Data", "Sales", "A1:B3")],
        [("Data!A1:B3", "Data!D1"), ("Data!A1:B3", "Data!G1")],
    ),
    "two_tables": (
        [("Data", "Sales", "A1:B3"), ("Two", "Cost", "A1:B3")],
        [("Data!A1:B3", "Data!D1")],
    ),
    "three_tables": (
        [("Data", "Sales", "A1:B3"), ("Two", "Cost", "A1:B3"), ("Two", "Rate", "D1:E3")],
        [("Data!A1:B3", "Data!D1")],
    ),
    "digit_end": ([("Data", "T1", "A1:B3")], [("Data!A1:B3", "Data!D1")]),
    "taken": (
        [("Data", "Sales", "A1:B3"), ("Two", "Sales2", "A1:B3")],
        [("Data!A1:B3", "Data!D1")],
    ),
    "other_sheet": ([("Data", "Sales", "A1:B3")], [("Data!A1:B3", "Two!B2")]),
    "copy_of_copy": (
        [("Data", "Sales", "A1:B3")],
        [("Data!A1:B3", "Data!D1"), ("Data!D1:E3", "Data!G1")],
    ),
}


def base(path: Path, tables: list[tuple[str, str, str]]) -> None:
    from openpyxl import Workbook
    from openpyxl.worksheet.table import Table

    wb = Workbook()
    wb.active.title = "Data"
    wb.create_sheet("Two")
    for sheet, name, ref in tables:
        ws = wb[sheet]
        first = ref.split(":")[0]
        col, row = first[0], int(first[1:])
        nxt = chr(ord(col) + 1)
        ws[f"{col}{row}"], ws[f"{nxt}{row}"] = "Item", "Qty"
        for k in (1, 2):
            ws[f"{col}{row + k}"], ws[f"{nxt}{row + k}"] = f"i{k}", k
        ws.add_table(Table(displayName=name, ref=ref))
    wb.save(path)


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-table-copy-names"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for case, (tables, copies) in CASES.items():
        base(out / "files" / f"{case}.xlsx", tables)
        steps: list[dict[str, Any]] = [{"op": "open"}]
        for k, (source, dest) in enumerate(copies):
            steps.append(
                {"op": "copy_range", "id": f"{case}__{k + 1}", "range": source, "destination": dest}
            )
        steps += [
            {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": f"{case}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft copies: the name Excel gives a table copied with its cells",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def tables(path: Path) -> list[str]:
    """Each table's sheet, id, name and range."""
    import xlio

    out = []
    with xlio.open(path) as book:
        for sheet in book:
            for t in sheet.tables:
                out.append(f"{sheet.name}\t{t.id}\t{t.name}\t{t.ref}")
    return out


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/table_copy_names.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    statuses = {
        s["id"]: str(s.get("status"))
        for w in result["workbooks"]
        for s in w["steps"]
        if s.get("id")
    }
    for case in CASES:
        ended = ",".join(v for k, v in statuses.items() if k.startswith(case + "__"))
        saved = results / "artifacts" / f"{case}.win.xlsx"
        lines.append(f"{case}\tstatus\t{ended or 'absent'}")
        lines += [f"{case}\ttable\t{t}" for t in (tables(saved) if saved.exists() else [])]
    target = ROOT / "tests" / "captures" / "windows" / "table_copy_names.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Each case's copies in Excel for Mac through AppleScript; copies into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}
    for case, (tabs, copies) in CASES.items():
        src, dst = CONTAINER / f"{case}.xlsx", CONTAINER / f"{case}.mac.xlsx"
        src.unlink(missing_ok=True)
        dst.unlink(missing_ok=True)
        base(src, tabs)
        book = f'workbook "{src.name}"'
        script = [
            "activate",
            "set display alerts to false",
            f'open workbook workbook file name "{src}" update links do not update links',
        ]
        for source, dest in copies:
            s_sheet, s_ref = source.split("!")
            d_sheet, d_ref = dest.split("!")
            script.append(
                f'copy range (range "{s_ref}" of worksheet "{s_sheet}" of {book}) '
                f'destination (range "{d_ref}" of worksheet "{d_sheet}" of {book})'
            )
        script += [
            f'save workbook as {book} filename "{dst}" file format workbook normal file format',
            f'close workbook "{dst.name}" saving no',
        ]
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(script) + "\nend tell")
        log["steps"][case] = f"{r.returncode} {r.stderr.strip()[:160]}".strip()
        if dst.exists():
            shutil.copy(dst, BUILD / dst.name)
    osascript('tell application "Microsoft Excel" to set display alerts to true')
    (BUILD / "table_copy_names_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "table_copy_names_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/table_copy_names.py mac; Excel for Mac {log['excel']}, AppleScript's "
        "copy range with a destination"
    ]
    for case in CASES:
        ok = log["steps"].get(case, "absent")
        saved = build / f"{case}.mac.xlsx"
        lines.append(f"{case}\tstatus\t{'ok' if ok.startswith('0') else 'error ' + ok}")
        lines += [f"{case}\ttable\t{t}" for t in (tables(saved) if saved.exists() else [])]
    target = ROOT / "tests" / "captures" / "table_copy_names_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record", "mac", "mac-record"])
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "job":
        print(job(Path(args.path), dt.datetime.now().strftime("%Y%m%d-%H%M%S")))
    elif args.action == "record":
        print(record(Path(args.path)))
    elif args.action == "mac":
        mac()
    else:
        print(mac_record(Path(args.path)))


if __name__ == "__main__":
    main()
