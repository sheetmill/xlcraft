"""The formats and sizes inserted rows, columns and cells take: ``insert_formats``.

    uv run python -m capture.insert_formats base               # the base, into tests/captures/
    uv run python -m capture.insert_formats job OUT_DIR        # the Windows job's folder
    uv run python -m capture.insert_formats record RESULTS     # windows/<suite>.tsv
    uv run python -m capture.insert_formats mac                # Excel for Mac: drives it
    uv run python -m capture.insert_formats mac-record BUILD   # <suite>_mac.tsv

Excel is driven only by the job and the ``mac`` action. The base (``insert_formats_base.xlsx``, made
by xlcraft) holds one sheet, ``Data``, with values in A1:F6: column B with a width and a format of
its own, dates and a bold cell in it, C with decimals, D hidden, E italic, a filled cell
in F, row 3 italic, row 4 of a height of its own, and B6:C6 merged. Each case of :data:`CASES`
inserts whole rows, whole columns or cells into a copy of its own (the job format's ``insert``:
``Range.Insert`` without an origin for the formats, as Insert on the Home tab makes it;
AppleScript's ``insert into range``) and saves. Recorded per case: the sheet's columns and rows with
a size or a format, and each cell stored with its value and its format's number format, bold,
italic, fill and wrapping.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
SUITE = "insert_formats"
BASE = ROOT / "tests/captures" / f"{SUITE}_base.xlsx"
# case -> the range inserted, and the way its cells shift (whole lines: their own)
CASES: dict[str, tuple[str, str | None]] = {
    "column_after_formats": ("C:C", None),
    "two_columns": ("C:D", None),
    "column_first": ("A:A", None),
    "column_after_plain": ("B:B", None),
    "column_after_hidden": ("E:E", None),
    "column_after_italic": ("F:F", None),
    "column_after_filled": ("G:G", None),
    "column_beyond": ("I:I", None),
    "row_after_italic": ("4:4", None),
    "row_after_tall": ("5:5", None),
    "row_first": ("1:1", None),
    "two_rows": ("3:4", None),
    "cells_right": ("C2:C3", "right"),
    "cells_right_first": ("A2:A3", "right"),
    "cells_right_two": ("C2:D4", "right"),
    "cells_down": ("C3:C4", "down"),
    "cells_down_two": ("B3:C4", "down"),
    "cells_down_first": ("B1:C1", "down"),
}


def base(path: Path) -> None:
    import xlcraft
    from xlcraft import Alignment, Fill, Font

    with xlcraft.new(platform="windows") as book:
        book.rename_sheet("Sheet1", "Data")
        sheet = book["Data"]
        sheet.set_values("A1", [[r * 10 + c for c in range(1, 7)] for r in range(1, 7)])
        yellow, red = Fill(color="#FFFF00"), Fill(color="#FF0000")
        sheet.set_column_width("B", 20)
        sheet.format("B:B", fill=yellow)
        sheet.format("B2:B4", number_format="yyyy-mm-dd")
        sheet.format("B5", font=Font(bold=True))
        sheet.format("C2:C4", number_format="0.00")
        sheet.format("E:E", font=Font(italic=True))
        sheet.hide_columns("D")
        sheet.format("F2", fill=red, alignment=Alignment(wrap_text=True))
        sheet.format("3:3", font=Font(italic=True))
        sheet.set_row_height(4, 30)
        sheet.clear("C6")
        sheet.merge_cells("B6:C6")
        book.save(path)


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-insert-formats"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    shutil.copyfile(BASE, out / "files" / "base.xlsx")
    workbooks = []
    for case, (ref, shift) in CASES.items():
        insert = {"op": "insert", "id": case, "range": f"Data!{ref}"}
        steps = [
            {"op": "open"},
            insert if shift is None else {**insert, "shift": shift},
            {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": "base.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft: the formats and sizes inserted rows, columns and cells take",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def sheet_lines(path: Path) -> list[str]:
    """What is recorded of sheet ``Data`` of a saved copy."""
    import xlio

    if not path.exists():
        return ["absent"]
    lines = []
    with xlio.open(path) as book:
        formats = book.styles.cell_formats

        def shown(style: int | None) -> str:
            if style is None:
                return ""
            f = formats[style]
            pattern = getattr(f.fill, "pattern", None)
            color = getattr(getattr(f.fill, "foreground", None), "rgb", None)
            said = [
                f.number_format or str(f.number_format_id or 0),
                "bold" if f.font is not None and f.font.bold else "",
                "italic" if f.font is not None and f.font.italic else "",
                str(color) if pattern == "solid" else "",
                "wrap" if f.alignment is not None and f.alignment.wrap_text else "",
            ]
            return " ".join(s for s in said if s)

        sheet = book["Data"]
        for c in sheet.columns:
            hidden = "hidden" if c.hidden else ""
            lines.append(f"column\t{c.min}:{c.max}\t{c.raw_width}\t{hidden}\t{shown(c.style)}")
        for n, r in sorted(sheet.rows.items()):
            own = r.height if r.custom_height else None
            style = shown(r.style) if r.style is not None else ""
            if own is not None or style:
                lines.append(f"row\t{n}\t{own}\t{style}")
        for cell in sheet.cells():
            lines.append(f"cell\t{cell.row},{cell.column}\t{cell.value!r}\t{shown(cell.style)}")
        lines.append("merges\t" + " ".join(sorted(str(m) for m in sheet.merges)))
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
        found = sheet_lines(results / "artifacts" / f"{case}.win.xlsx")
        lines += [f"{case}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Each case's insertion through AppleScript; the copies and the log in ``capture/build``."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def tell(*lines: str) -> str:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        return "ok" if r.returncode == 0 else f"error {' '.join(r.stderr.split())[:160]}"

    tell("activate", "set display alerts to false")
    for case, (ref, shift) in CASES.items():
        src, saved = CONTAINER / f"{SUITE}_{case}.xlsx", CONTAINER / f"{SUITE}_{case}.mac.xlsx"
        for p in (src, saved):
            p.unlink(missing_ok=True)
        shutil.copyfile(BASE, src)
        book = f'workbook "{src.name}"'
        way = shift or ("down" if ref[0].isdigit() else "right")
        way = {"down": "shift down", "right": "shift to right"}[way]
        steps = [
            tell(f'open workbook workbook file name "{src}" update links do not update links'),
            tell(f'insert into range (range "{ref}" of worksheet "Data" of {book}) shift {way}'),
            tell(f'save workbook as {book} filename "{saved}" '
                 "file format workbook normal file format"),
            tell(f'close workbook "{saved.name}" saving no'),
        ]  # fmt: skip
        log["steps"][case] = steps
        if saved.exists():
            shutil.copyfile(saved, BUILD / saved.name)
    tell("set display alerts to true")
    (BUILD / f"{SUITE}_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print("\n".join(f"{c}: {s}" for c, s in log["steps"].items() if set(s) != {"ok"}) or "all ok")


def mac_record(build: Path) -> Path:
    log = json.loads((build / f"{SUITE}_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}, AppleScript's insert into range, "
        "then save workbook as"
    ]
    for case, steps in log["steps"].items():
        lines.append(f"{case}\tstep\t{steps[1]}")
        found = sheet_lines(build / f"{SUITE}_{case}.mac.xlsx")
        lines += [f"{case}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / f"{SUITE}_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "job", "record", "mac", "mac-record"])
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "base":
        base(BASE)
        print(BASE)
    elif args.action == "job":
        print(job(Path(args.path), dt.datetime.now().strftime("%Y%m%d-%H%M%S")))
    elif args.action == "record":
        print(record(Path(args.path)))
    elif args.action == "mac":
        mac()
    else:
        print(mac_record(Path(args.path)))


if __name__ == "__main__":
    main()
