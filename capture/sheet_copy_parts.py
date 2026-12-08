"""What Excel writes when it copies a sheet holding a table, notes, a thread and drawings.

    uv run python -m capture.sheet_copy_parts job OUT_DIR       # the Windows job's folder
    uv run python -m capture.sheet_copy_parts record RESULTS    # windows/sheet_copy_parts.tsv
    uv run python -m capture.sheet_copy_parts mac               # Excel for Mac: drives it
    uv run python -m capture.sheet_copy_parts mac-record BUILD  # sheet_copy_parts_mac.tsv

Excel is driven only by the job and the ``mac`` action. The base is xlio's ``copies`` base
(``tests/captures/xlio/files/copies/copies_base.xlsx``: sheet ``Data`` with the table ``Sales``,
a note on E2, a threaded comment on E4, a picture over E8:F10 and a text box over H8:I10; sheet
``Other`` empty), with a formula naming the table on each sheet (``Data!K1`` and ``Other!A1``,
``SUM(Sales[Qty])``). Each case copies sheet ``Data`` after ``Other`` once or twice (the job
format's ``copy_sheet``, ``Worksheet.Copy``; AppleScript's ``copy worksheet``). Recorded per case:
the sheets in order, then what ``capture/copies_import.py``'s ``records`` records (xlio's record
step for its ``copies`` capture): every sheet's formulas, tables, notes, threads, note boxes and
drawings, the persons, names and differential formats, and the package's parts.
"""

from __future__ import annotations

import argparse
import datetime as dt
import io
import json
import re
import zipfile
from pathlib import Path
from typing import Any

from capture.copies_import import FILES, records

CASES = {"once": 1, "twice": 2}
FORMULAS = {("Data", 1, 11): "SUM(Sales[Qty])", ("Other", 1, 1): "SUM(Sales[Qty])"}


def base(path: Path) -> None:
    """xlio's ``copies`` base with a formula naming the table on each sheet."""
    import xlio.edit

    with xlio.edit.open(FILES / "copies_base.xlsx") as package:
        for (sheet, row, column), text in FORMULAS.items():
            package.sheet(sheet).set_formula(row, column, text)
        package.save(path)


def _sheets(data: bytes) -> str:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        book = z.read("xl/workbook.xml").decode()
    return " | ".join(re.findall(r'<sheet name="([^"]*)"', book))


def _lines(case: str, data: bytes | None, status: str) -> list[str]:
    out = [f"{case}\tstatus\t{status}"]
    if data is not None:
        out.append(f"{case}\tbook\tsheets\t{_sheets(data)}")
        out += ["\t".join([case, *r]) for r in records(data)]
    return out


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-sheet-copy-parts"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for case, times in CASES.items():
        base(out / "files" / f"{case}.xlsx")
        steps: list[dict[str, Any]] = [{"op": "open"}]
        steps += [{"op": "copy_sheet", "id": f"{case}__{k + 1}", "sheet": "Data",
                   "after": "Other"} for k in range(times)]  # fmt: skip
        steps += [
            {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": f"{case}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft sheet copies: what Excel writes copying a sheet holding a table, "
        "notes, a threaded comment and drawings",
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
        f"# capture/sheet_copy_parts.py job {result['job_id']} (manifest_sha256 "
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
        data = saved.read_bytes() if saved.exists() else None
        lines += _lines(case, data, ended or "absent")
    target = ROOT / "tests" / "captures" / "windows" / "sheet_copy_parts.tsv"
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
    for case, times in CASES.items():
        src, dst = CONTAINER / f"{case}.xlsx", CONTAINER / f"{case}.mac.xlsx"
        src.unlink(missing_ok=True)
        dst.unlink(missing_ok=True)
        base(src)
        book = f'workbook "{src.name}"'
        script = [
            "activate",
            "set display alerts to false",
            f'open workbook workbook file name "{src}" update links do not update links',
        ]
        script += [f'copy worksheet (worksheet "Data" of {book}) after (worksheet "Other" of '
                   f"{book})"] * times  # fmt: skip
        script += [
            f'save workbook as {book} filename "{dst}" file format workbook normal file format',
            f'close workbook "{dst.name}" saving no',
        ]
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(script) + "\nend tell")
        log["steps"][case] = f"{r.returncode} {r.stderr.strip()[:160]}".strip()
        if dst.exists():
            shutil.copy(dst, BUILD / dst.name)
    osascript('tell application "Microsoft Excel" to set display alerts to true')
    (BUILD / "sheet_copy_parts_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "sheet_copy_parts_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/sheet_copy_parts.py mac; Excel for Mac {log['excel']}, AppleScript's "
        "copy worksheet"
    ]
    for case in CASES:
        ok = log["steps"].get(case, "absent")
        saved = build / f"{case}.mac.xlsx"
        data = saved.read_bytes() if saved.exists() else None
        lines += _lines(case, data, "ok" if ok.startswith("0") else "error " + ok)
    target = ROOT / "tests" / "captures" / "sheet_copy_parts_mac.tsv"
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
