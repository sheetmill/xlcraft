"""What Excel makes of a block holding a table pasted onto several of its sizes:
``table_copy_repeat``.

    uv run python -m capture.table_copy_repeat job OUT_DIR       # the Windows job's folder
    uv run python -m capture.table_copy_repeat record RESULTS    # windows/table_copy_repeat.tsv
    uv run python -m capture.table_copy_repeat mac               # Excel for Mac: drives it
    uv run python -m capture.table_copy_repeat mac-record BUILD  # table_copy_repeat_mac.tsv

Excel is driven only by the job and the ``mac`` action. One workbook per case, built as
``capture/table_copy_names.py`` builds its bases: the table ``Sales`` (A1:B3) on sheet ``Data``.
Each case copies A1:B3 onto a destination a whole multiple of its size, which Excel fills with
the block several times (``Range.Copy`` with a destination: the job format's ``copy_range``;
AppleScript's ``copy range`` with a destination). Recorded per case: whether Excel made the copy,
every table's sheet, ``id``, name and range, and sheet ``Data``'s cells.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
from pathlib import Path
from typing import Any

from capture.table_copy_names import base, tables

TABLES = [("Data", "Sales", "A1:B3")]
CASES = {"two_down": "D1:E6", "two_across": "D1:G3", "four": "D1:G6"}


def cells(path: Path) -> list[str]:
    import xlio

    with xlio.open(path) as book:
        return [f"{c.column},{c.row}\t{c.value!r}" for c in book["Data"].cells()]


def _lines(case: str, saved: Path, status: str) -> list[str]:
    out = [f"{case}\tstatus\t{status}"]
    if saved.exists():
        out += [f"{case}\ttable\t{t}" for t in tables(saved)]
        out += [f"{case}\tcell\t{c}" for c in cells(saved)]
    return out


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-table-copy-repeat"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for case, dest in CASES.items():
        base(out / "files" / f"{case}.xlsx", TABLES)
        steps: list[dict[str, Any]] = [
            {"op": "open"},
            {"op": "copy_range", "id": case, "range": "Data!A1:B3", "destination": f"Data!{dest}"},
            {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": f"{case}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft copies: a block holding a table pasted onto several of its sizes",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/table_copy_repeat.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    statuses = {
        s["id"]: str(s.get("status"))
        for w in result["workbooks"]
        for s in w["steps"]
        if s.get("id")
    }
    for case in CASES:
        saved = results / "artifacts" / f"{case}.win.xlsx"
        lines += _lines(case, saved, statuses.get(case, "absent"))
    target = ROOT / "tests" / "captures" / "windows" / "table_copy_repeat.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Each case's copy in Excel for Mac through AppleScript; copies into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}
    for case, dest in CASES.items():
        src, dst = CONTAINER / f"{case}.xlsx", CONTAINER / f"{case}.mac.xlsx"
        src.unlink(missing_ok=True)
        dst.unlink(missing_ok=True)
        base(src, TABLES)
        book = f'workbook "{src.name}"'
        script = [
            "activate",
            "set display alerts to false",
            f'open workbook workbook file name "{src}" update links do not update links',
            f'copy range (range "A1:B3" of worksheet "Data" of {book}) '
            f'destination (range "{dest}" of worksheet "Data" of {book})',
            f'save workbook as {book} filename "{dst}" file format workbook normal file format',
            f'close workbook "{dst.name}" saving no',
        ]
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(script) + "\nend tell")
        log["steps"][case] = f"{r.returncode} {r.stderr.strip()[:160]}".strip()
        if dst.exists():
            shutil.copy(dst, BUILD / dst.name)
    osascript('tell application "Microsoft Excel" to set display alerts to true')
    (BUILD / "table_copy_repeat_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "table_copy_repeat_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/table_copy_repeat.py mac; Excel for Mac {log['excel']}, AppleScript's "
        "copy range with a destination"
    ]
    for case in CASES:
        ok = log["steps"].get(case, "absent")
        status = "ok" if ok.startswith("0") else "error " + ok
        lines += _lines(case, build / f"{case}.mac.xlsx", status)
    target = ROOT / "tests" / "captures" / "table_copy_repeat_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record", "mac", "mac-record"])
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "job":
        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(job(Path(args.path), stamp))
    elif args.action == "mac":
        mac()
    elif args.action == "mac-record":
        print(mac_record(Path(args.path)))
    else:
        print(record(Path(args.path)))


if __name__ == "__main__":
    main()
