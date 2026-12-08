"""What moves with the rows when Excel sorts a range: ``sort_moves``.

    uv run python -m capture.sort_moves job OUT_DIR          # the Windows job's folder
    uv run python -m capture.sort_moves record RESULTS       # windows/sort_moves.tsv
    uv run python -m capture.sort_moves mac                  # Excel for Mac: drives it
    uv run python -m capture.sort_moves mac-record BUILD     # sort_moves_mac.tsv

Excel is driven only by the job and the ``mac`` action. A workbook built with openpyxl: the list
A1:D6 (Key, Qty, Note, Calc; Qty 30, 10, 50, 20, 40), a direct fill on B3, a note on B3, a link on
A4, a conditional format on C2 alone and one over C2:C6, a validation on C5 alone and one over
D2:D6, and ``=B<row>*2`` in D. Sorted by Qty ascending with a header row (the job format's
``sort``, ``Worksheet.Sort``; AppleScript's ``sort``), on two sheets: the whole list, and B2:D6
alone (column A left out). Recorded per sheet as saved: each row's cells (value, formula, fill),
the notes', links', conditional formats' and validations' places.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
from pathlib import Path
from typing import Any

ROWS = [
    ["Key", "Qty", "Note", "Calc"],
    ["a", 30, "c2", None],
    ["b", 10, "c3", None],
    ["c", 50, "c4", None],
    ["d", 20, "c5", None],
    ["e", 40, "c6", None],
]
SHEETS = {"whole": "A1:D6", "part": "B1:D6"}


def base(path: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = Workbook()
    wb.remove(wb.active)
    for name in SHEETS:
        ws = wb.create_sheet(name)
        for r, row in enumerate(ROWS, start=1):
            for c, value in enumerate(row, start=1):
                ws.cell(r, c, value)
            if r > 1:
                ws.cell(r, 4, f"=B{r}*2")
        ws["B3"].fill = PatternFill("solid", fgColor="FFFFFF00")
        ws["B3"].comment = Comment("note on b", "Author")
        ws["A4"].hyperlink = "https://example.com/c"
        red = PatternFill("solid", fgColor="FFFF0000", bgColor="FFFF0000")
        ws.conditional_formatting.add(
            "C2", CellIsRule(operator="equal", formula=['"c2"'], fill=red)
        )
        ws.conditional_formatting.add(
            "C2:C6", CellIsRule(operator="equal", formula=['"c4"'], fill=red)
        )
        one = DataValidation(type="list", formula1='"c5,x"')
        one.add("C5")
        column = DataValidation(type="whole", operator="greaterThan", formula1="0")
        column.add("D2:D6")
        ws.add_data_validation(one)
        ws.add_data_validation(column)
    wb.save(path)


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-sort-moves"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    base(out / "files" / "sort_moves.xlsx")
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for name, ref in SHEETS.items():
        steps.append(
            {
                "op": "sort",
                "id": name,
                "range": f"{name}!{ref}",
                "keys": [{"key": f"{name}!B1", "order": "ascending"}],
                "header": "yes",
            }
        )
    steps += [
        {"op": "save_as", "name": "sort_moves.win.xlsx", "format": "xlsx"},
        {"op": "close", "save": False},
    ]
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft sort: what moves with the rows (notes, links, formats, validations)",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"file": "sort_moves.xlsx", "steps": steps}],
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def places(path: Path) -> dict[str, list[str]]:
    """Each sheet's rows (value, formula, fill), notes, links, conditional formats, validations."""
    import xlio

    out: dict[str, list[str]] = {}
    with xlio.open(path) as book:
        fills = book.styles.cell_formats
        for name in SHEETS:
            sheet = book.sheet(name)
            lines = []
            cells = {(c.row, c.column): c for c in sheet.cells()}
            formulas = {(f.row, f.column): f.formula.text for f in sheet.formulas()}
            for r in range(2, 7):
                row = []
                for c in range(1, 5):
                    cell = cells.get((r, c))
                    value = "" if cell is None else str(cell.value)
                    fmt = (
                        fills[cell.style] if cell is not None and cell.style < len(fills) else None
                    )
                    fill = fmt.fill if fmt is not None else None
                    shade = getattr(getattr(fill, "foreground", None), "rgb", None) or ""
                    formula = formulas.get((r, c))
                    text = value + (f" ={formula}" if formula else "")
                    row.append(text + (f" [{shade}]" if shade else ""))
                lines.append(f"row{r}\t" + "\t".join(row))
            notes = ",".join(sorted(n.ref for n in sheet.comments))
            links = ",".join(sorted(h.ref for h in sheet.hyperlinks))
            lines += [f"notes\t{notes or '-'}", f"links\t{links or '-'}"]
            cfs = [
                f"{cf.sqref}:{'|'.join(r.formulas[0] if r.formulas else '' for r in cf.rules)}"
                for cf in sheet.conditional_formats
            ]
            lines.append("conditional\t" + ",".join(cfs))
            dvs = [f"{dv.sqref}:{dv.type}" for dv in sheet.data_validations]
            lines.append("validation\t" + ",".join(dvs))
            out[name] = lines
    return out


def _lines(saved: Path, statuses: dict[str, str]) -> list[str]:
    lines = []
    for name, found in places(saved).items():
        lines.append(f"{name}\tstatus\t{statuses.get(name, 'absent')}")
        lines += [f"{name}\t{line}" for line in found]
    return lines


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/sort_moves.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    statuses = {
        s["id"]: str(s.get("status")) for s in result["workbooks"][0]["steps"] if s.get("id")
    }
    lines += _lines(results / "artifacts" / "sort_moves.win.xlsx", statuses)
    target = ROOT / "tests" / "captures" / "windows" / "sort_moves.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Sort both sheets in Excel for Mac through AppleScript; the copy into ``capture/build``."""
    import shutil
    import subprocess

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    src, dst = CONTAINER / "sort_moves.xlsx", CONTAINER / "sort_moves.mac.xlsx"
    src.unlink(missing_ok=True)
    dst.unlink(missing_ok=True)
    base(src)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def tell(label: str, *lines: str) -> None:
        script = 'tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell"
        try:
            r = osascript(script)
            log["steps"][label] = f"{r.returncode} {r.stderr.strip()[:160]}".strip()
        except subprocess.TimeoutExpired:
            log["steps"][label] = "timeout"

    book = f'workbook "{src.name}"'
    tell(
        "open",
        "activate",
        "set display alerts to false",
        f'open workbook workbook file name "{src}" update links do not update links',
    )
    for name, ref in SHEETS.items():
        ws = f'worksheet "{name}" of {book}'
        tell(
            name,
            f'sort range "{ref}" of {ws} key1 (range "B1" of {ws}) '
            "order1 sort ascending header header yes",
        )
    tell(
        "save",
        "set display alerts to false",
        f'save workbook as {book} filename "{dst}" file format workbook normal file format',
        f'close workbook "{dst.name}" saving no',
        "set display alerts to true",
    )
    if dst.exists():
        shutil.copy(dst, BUILD / dst.name)
    (BUILD / "sort_moves_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    failed = {k: v for k, v in log["steps"].items() if not v.startswith("0")}
    print(json.dumps(failed, indent=1) if failed else "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "sort_moves_mac.json").read_text(encoding="utf-8"))
    failed = [k for k, v in log["steps"].items() if not v.startswith("0")]
    lines = [
        f"# capture/sort_moves.py mac; Excel for Mac {log['excel']}, AppleScript's sort; "
        f"{len(failed)} steps failed"
    ]
    statuses = {k: ("ok" if v.startswith("0") else "error " + v) for k, v in log["steps"].items()}
    lines += _lines(build / "sort_moves.mac.xlsx", statuses)
    target = ROOT / "tests" / "captures" / "sort_moves_mac.tsv"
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
