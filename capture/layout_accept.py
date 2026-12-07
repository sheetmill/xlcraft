"""Acceptance for widths, heights, hiding, merges and fitting: Excel's edits against xlcraft's.

    uv run python -m capture.layout_accept base DIR            # Windows job: the base workbook
    uv run python -m capture.layout_accept excel DIR BASE      # Windows job: the edits to BASE
    uv run python -m capture.layout_accept mac                 # drive Excel for Mac:
                                                               # base and edited copies into
                                                               # capture/build/
    uv run python -m capture.layout_accept xlcraft BASE OUT PLATFORM [full]  # xlcraft's edits;
                                                               # full: the Mac's sizes and fits
    uv run python -m capture.layout_accept compare EXCEL OURS  # sheet XML and cells, side by side
    uv run python -m capture.layout_accept record EXCEL BASE NAME SOURCE [--write-base]
                                                               # Excel's layout records as
                                                               # tests/captures/NAME.tsv; with
                                                               # --write-base, BASE beside it as
                                                               # NAME_base.xlsx, names removed

The base (``BASE``, ``BASE_FORMATS``, a merge ``G1:H2``) holds texts, numbers, a wrapped text and
a 20-point cell. The edits (``EDITS``) hide a column and two rows, merge an empty range, merge a
range discarding a value, unmerge, and type numbers and dates too wide for their default-width
columns (``TYPED``), with real keystrokes. ``MAC_ONLY`` sets a column's width and a row's
height and fits columns and rows on the Mac; the second Windows job (``full``) does the same
through ``set_size`` and ``autofit`` (the job format's), on a base holding
``MAC_BASE`` too, and sets one more height (22.3 points). Nothing here
drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import zipfile
from pathlib import Path
from typing import Any

BASE = [
    ("A1", "Name"), ("A2", "a fairly long text in column A"), ("A3", "12345.678"),
    ("B1", "x"), ("C1", "1234567"), ("C2", "7"), ("D4", "a long text that wraps over lines"),
    ("E1", "big"), ("D8", "kept"), ("E8", "lost"), ("F1", "hidden"), ("G1", "m"),
]  # fmt: skip
BASE_FORMATS = [("D4", {"align": {"wrap": True}}), ("E1", {"font": {"size": 20}})]
TYPED = [  # typed into row 1 of default-width columns
    ("J1", "1234567890"), ("K1", "123456789012"), ("L1", "12345678901234"),
    ("M1", "1234567.891"), ("N1", "1,234,567.89"), ("O1", "$1,234,567.89"),
    ("P1", "12/25/2026 13:45"), ("Q1", "0.123456789012"), ("R1", "=123456789012*10"),
    ("S1", "123456"),
]  # fmt: skip
MAC_BASE = [("A10", "size"), ("D11", "a long text that wraps over several lines"),
            ("U1", "1234567.89")]  # fmt: skip
MAC_FORMATS = [  # AppleScript, as edit_with_xlcraft's format calls: refits after a format change
    'set font size of font object of range "A10" of active sheet to 20',
    'set wrap text of range "D11" of active sheet to true',
    'set number format of range "U1" of active sheet to "#,##0.00"',
]
MAC_ONLY = [  # (xlcraft call, AppleScript)
    ("set_column_width B 18", "set column width of column 2 of active sheet to 18"),
    ("set_row_height 3 30", "set row height of row 3 of active sheet to 30"),
    ("autofit_columns A:A", 'autofit columns of range "A:A" of active sheet'),
    ("autofit_columns C:C", 'autofit columns of range "C:C" of active sheet'),
    ("autofit_rows 1:1", 'autofit rows of range "1:1" of active sheet'),
    ("autofit_rows 4:4", 'autofit rows of range "4:4" of active sheet'),
]


def _job(kind: str, steps: list[dict[str, Any]], file: str | None) -> dict[str, Any]:
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    book: dict[str, Any] = {"steps": steps}
    if file is not None:
        book["file"] = file
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-layout-{kind}",
        "package": "xlcraft",
        "purpose": f"xlcraft acceptance, {kind}: hiding, merges and typed widths",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [book],
    }


def base_job() -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    steps += [{"op": "set_text", "range": ref, "text": [[t]]} for ref, t in BASE + MAC_BASE]
    steps += [{"op": "format", "range": ref, **fmt} for ref, fmt in BASE_FORMATS]
    steps.append({"op": "merge", "range": "Sheet1!G1:H2"})
    steps.append({"op": "save_as", "name": "base.xlsx", "format": "xlsx"})
    return _job("base", steps, None)


def excel_job(base: Path) -> dict[str, Any]:
    from capture.typing_jobs import key_items

    steps: list[dict[str, Any]] = [
        {"op": "open"},
        {"op": "hide", "columns": "Sheet1!F:F", "hidden": True},
        {"op": "hide", "rows": "Sheet1!5:6", "hidden": True},
        {"op": "merge", "range": "Sheet1!B8:C9"},
        {"op": "merge", "range": "Sheet1!D8:E8"},
        {"op": "unmerge", "range": "Sheet1!G1:H2"},
    ]
    steps += [
        {"op": "type_keys", "id": f"typed_{ref.lower()}", "range": ref, "text": key_items(text)}
        for ref, text in TYPED
    ]
    steps += [  # what the Mac does by AppleScript (MAC_ONLY, MAC_FORMATS), and one height more
        {"op": "set_size", "columns": "B:B", "width": 18},
        {"op": "set_size", "rows": "3:3", "height": 30},
        {"op": "autofit", "columns": "A:A"},
        {"op": "autofit", "columns": "C:C"},
        {"op": "autofit", "rows": "1:1"},
        {"op": "autofit", "rows": "4:4"},
        {"op": "format", "range": "A10", "font": {"size": 20}},
        {"op": "format", "range": "D11", "align": {"wrap": True}},
        {"op": "format", "range": "U1", "number_format": "#,##0.00"},
        {"op": "set_size", "rows": "13:13", "height": 22.3},
    ]
    steps.append({"op": "save_as", "name": "excel_edited.xlsx", "format": "xlsx"})
    return _job("excel", steps, base.name)


def edit_with_xlcraft(base: Path, out: Path, platform: str, mac_only: bool) -> None:
    import xlcraft

    with xlcraft.open(base, platform=platform) as book:
        sheet = book.sheets[0]
        sheet.hide_columns("F")
        sheet.hide_rows("5:6")
        sheet.merge_cells("B8:C9")
        sheet.merge_cells("D8:E8", discard=True)
        sheet.unmerge_cells("G1")
        for ref, text in TYPED:
            sheet.enter(ref, text)
        if mac_only:
            sheet.set_column_width("B", 18)
            sheet.set_row_height(3, 30)
            sheet.autofit_columns("A:A")
            sheet.autofit_columns("C:C")
            sheet.autofit_rows("1:1")
            sheet.autofit_rows("4:4")
            if sheet.value("U1") is not None:  # the bases made after MAC_FORMATS was added
                sheet.format("A10", font=xlcraft.Font(size=20))
                sheet.format("D11", alignment=xlcraft.Alignment(wrap_text=True))
                sheet.format("U1", number_format="#,##0.00")
                if platform == "windows":
                    sheet.set_row_height(13, 22.3)
        book.save(out)


def mac() -> None:
    """Make the base and the edits in Excel for Mac; saves both copies into capture/build."""
    import shutil

    from capture.excel import BUILD, CONTAINER
    from capture.keys_probe import osascript, type_into

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    base, edited = CONTAINER / "layout_base_mac.xlsx", CONTAINER / "layout_edited_mac.xlsx"
    log: list[str] = []

    def tell(*lines: str) -> None:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log.append(f"{lines[0][:60]!r}: {r.returncode} {r.stderr.strip()[:200]}")

    def save(path: Path) -> None:
        tell("set display alerts to false",
             f'save workbook as active workbook filename "{path}" file format workbook normal '
             "file format", "set display alerts to true")  # fmt: skip

    for path in (base, edited):
        path.unlink(missing_ok=True)
    tell("activate", "make new workbook", "delay 1",
         "set enable autocomplete to false")  # fmt: skip
    for ref, text in BASE + MAC_BASE:
        value = text.replace('"', '\\"')
        tell(f'set formula of range "{ref}" of active sheet to "{value}"')
    tell('set wrap text of range "D4" of active sheet to true')
    tell('set font size of font object of range "E1" of active sheet to 20')
    tell('merge range "G1:H2" of active sheet')
    save(base)
    tell("close active workbook saving no")
    tell(f'open workbook workbook file name "{base}"', "delay 1")
    tell('set hidden of entire column of range "F1" of active sheet to true')
    tell('set hidden of entire row of range "A5:A6" of active sheet to true')
    tell("set display alerts to false", 'merge range "B8:C9" of active sheet',
         'merge range "D8:E8" of active sheet', 'unmerge range "G1:H2" of active sheet',
         "set display alerts to true")  # fmt: skip
    for ref, text in TYPED:
        stopped = type_into(ref, text)
        log.append(f"typed {ref}: {stopped or 'ok'}")
    for _, script in MAC_ONLY:
        tell(script)
    for script in MAC_FORMATS:
        tell(script)
    save(edited)
    tell("close active workbook saving no")
    for path in (base, edited):
        if path.exists():
            shutil.copy(path, BUILD / path.name)
    (BUILD / "layout_mac_log.txt").write_text("\n".join(log) + "\n", encoding="utf-8")
    print("\n".join(log))


def layout_records(path: Path) -> list[tuple[str, str]]:
    """The sheet's layout records: (kind, XML), rows without their ``spans``."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    out = []
    for kind, pattern in (("sheet_format", r"<sheetFormatPr[^>]*>"), ("cols", r"<cols>.*?</cols>"),
                          ("merges", r"<mergeCells.*?</mergeCells>")):  # fmt: skip
        m = re.search(pattern, xml)
        out.append((kind, m[0] if m else ""))
    for m in re.finditer(r'<row r="(\d+)"[^>]*>', xml):
        out.append((f"row {m[1]}", re.sub(r' spans="[^"]*"', "", m[0])))
    return out


def record(excel: Path, base: Path, name: str, source: str, *, write_base: bool = False) -> None:
    """``tests/captures/NAME.tsv``; the committed base is replaced only with ``write_base`` (the
    edits were made on it, so a record from a later run of the base job leaves it alone)."""
    from capture.enter_accept import scrubbed
    from capture.excel import ROOT

    target = ROOT / "tests" / "captures" / f"{name}.tsv"
    lines = [f"# capture/layout_accept.py; {source}"]
    lines += [f"{kind}\t{xml}" for kind, xml in layout_records(excel)]
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    if write_base:
        scrubbed(base, target.with_name(f"{target.stem}_base.xlsx"))


def compare(excel: Path, ours: Path) -> list[str]:
    """The sheet's layout records side by side, then the cells that differ."""
    from capture.accept import compare as compare_files

    out = []
    with zipfile.ZipFile(excel) as a, zipfile.ZipFile(ours) as b:
        xa = a.read("xl/worksheets/sheet1.xml").decode()
        xb = b.read("xl/worksheets/sheet1.xml").decode()
    for pattern in (r"<sheetFormatPr[^>]*>", r"<cols>.*?</cols>", r"<mergeCells.*?</mergeCells>"):
        ma, mb = re.search(pattern, xa), re.search(pattern, xb)
        ta, tb = (ma[0] if ma else "-"), (mb[0] if mb else "-")
        out.append(("same " if ta == tb else "DIFF ") + f"Excel {ta}\n     ours  {tb}")
    rows_a = {m[1]: m[0] for m in re.finditer(r'<row r="(\d+)"[^>]*>', xa)}
    rows_b = {m[1]: m[0] for m in re.finditer(r'<row r="(\d+)"[^>]*>', xb)}
    for r in sorted(set(rows_a) | set(rows_b), key=int):
        ra = re.sub(r' spans="[^"]*"', "", rows_a.get(r, "-"))
        rb = re.sub(r' spans="[^"]*"', "", rows_b.get(r, "-"))
        if ra != rb:
            out.append(f"row {r}: Excel {ra}\n        ours  {rb}")
    out += [line for line in compare_files(excel, ours) if not line.startswith("part")]
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "excel", "mac", "xlcraft", "compare", "record"])
    parser.add_argument("paths", nargs="*")
    parser.add_argument("--write-base", action="store_true", help="record: also replace the base")
    args = parser.parse_args()
    p = args.paths
    if args.action in ("base", "excel"):
        from capture.accept import write_job

        if args.action == "base":
            print(write_job(Path(p[0]), base_job(), []))
        else:
            print(write_job(Path(p[0]), excel_job(Path(p[1])), [Path(p[1])]))
    elif args.action == "mac":
        mac()
    elif args.action == "xlcraft":
        edit_with_xlcraft(Path(p[0]), Path(p[1]), p[2], p[2] == "mac" or p[3:] == ["full"])
    elif args.action == "record":
        record(Path(p[0]), Path(p[1]), p[2], p[3], write_base=args.write_base)
    else:
        print("\n".join(compare(Path(p[0]), Path(p[1]))))


if __name__ == "__main__":
    main()
