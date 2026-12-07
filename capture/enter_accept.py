"""Acceptance for enter and paste: texts typed and pasted by Excel for Windows and by xlcraft.

    uv run python -m capture.enter_accept base DIR           # job: Excel makes the base workbook
    uv run python -m capture.enter_accept excel DIR BASE     # job: Excel types and pastes into BASE
    uv run python -m capture.enter_accept xlcraft BASE OUT    # xlcraft enters and pastes the same
    uv run python -m capture.enter_accept record RESULT_DIR BASE_RESULT_DIR [--write-base]
                                                            # writes enter_accept.tsv; with
                                                            # --write-base also the base job's
                                                            # base, names and paths removed
    uv run python -m capture.enter_accept compare RESULT_DIR BASE OUT
                                                            # the differences, part by part, and
                                                            # the clipboard's texts against ours

The base holds cells formatted beforehand (``0.00``, ``0%``, Text, ``m/d/yyyy``), cells holding a
text that typing or pasting replaces, a text entered after an apostrophe, and a block of texts for
the clipboard (``CLIP``). Excel types each of ``TYPED`` with real keystrokes (``type_keys``:
Alt+Enter for a line break, then Enter) and pastes each of ``PASTED`` outside edit mode
(``paste_text``); then it copies ``CLIP`` and gives the clipboard's plain text and its ``Csv``
format. xlcraft makes the same entries with :meth:`Sheet.enter` and :meth:`Sheet.write_text`;
its ``read_text`` of ``CLIP`` is shown beside the clipboard's, which it does not follow (the
docs say how they differ). Nothing here drives Excel: the jobs are written for the Windows
runner.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

import xlrecalc

import xlcraft
from capture.accept import compare as compare_files
from capture.accept import write_job
from capture.typing_jobs import key_items

FORMATS = [("D1:D2", "0.00"), ("D3:D4", "0%"), ("D5:D7", "@"), ("D8", "m/d/yyyy"),
           ("F17", "0%"), ("J5", "#,##0.00")]  # fmt: skip
BASE = [  # (cell, text Excel is given by set_text)
    ("B20", "keep"), ("B21", "keep"), ("B22", "keep"), ("D7", "'p"), ("D9", "'abc"),
    ("F1", "old"), ("G1", "old"), ("H1", "old"), ("F2", "old"), ("G2", "old"), ("H2", "old"),
    ("F5", "old"), ("F13", "'abc"), ("F15", "old"), ("G15", "old"), ("H15", "old"),
    ("F20", "keep"),
]  # fmt: skip
CLIP = "J1:K6"
CLIP_TEXTS = [  # set_text, as a script writes them, for copy_text
    ("J1", "a,b"), ("K1", 'say "hi"'), ("J2", 'a,"b"'), ("K2", "x\ny"), ("J3", "a\tb"),
    ("K3", ' lead'), ("J4", '"q"'), ("K4", "€5 日本"), ("J5", "1234.5"), ("K6", "last"),
]  # fmt: skip
TYPED = [  # (cell, text typed)
    ("B1", "123"), ("B2", "1,234.5"), ("B3", "$5"), ("B4", "50%"), ("B5", "12/25/2026"),
    ("B6", "1:30 PM"), ("B7", "'007"), ("B8", "+1+1"), ("B9", "-1+1"), ("B10", "=B1*2"),
    ("B11", "TRUE"), ("B12", "#N/A"), ("B13", "a\nb"), ("B14", "="), ("B15", "+"),
    ("B16", "-"), ("B17", "1/2"), ("B18", "(5)"), ("B19", "123456789012"),
    ("B20", "=1+"), ("B21", "==1"), ("B22", "-5-"), ("B23", "1e3"),
    ("C1", "=SEQUENCE(2)"), ("C4", "=B1:B2"),
    ("D1", "1/2"), ("D2", "5"), ("D3", "50"), ("D4", "1/2"), ("D5", "=A1"), ("D6", "5"),
    ("D7", "plain"), ("D8", "5"), ("D9", "xyz"),
]  # fmt: skip
PASTED = [  # (cell, text pasted)
    ("F1", "x\t\t'7\n\"a\tb\"\t1/2\t=B1\n"),
    ("F4", "a\n\nb"),
    ("F8", '"x\ty'),
    ("F10", '"x\n""y"""\tz'),
    ("F13", "5"),
    ("F14", "a\tb\tc\nd"),
    ("F17", "50"),
    ("F18", "1/2"),
    ("F20", "=1+"),
]  # fmt: skip


def _job(kind: str, steps: list[dict[str, Any]], file: str | None) -> dict[str, Any]:
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    book: dict[str, Any] = {"steps": steps}
    if file is not None:
        book["file"] = file
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-enter-{kind}",
        "package": "xlcraft",
        "purpose": f"xlcraft acceptance, {kind}: texts typed and pasted, compared with xlcraft's",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [book],
    }


def base_job() -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    steps += [{"op": "format", "range": ref, "number_format": code} for ref, code in FORMATS]
    steps += [{"op": "set_text", "range": ref, "text": [[text]]} for ref, text in BASE]
    steps += [{"op": "set_text", "range": ref, "text": [[text]]} for ref, text in CLIP_TEXTS]
    steps.append({"op": "save_as", "name": "base.xlsx", "format": "xlsx"})
    return _job("base", steps, None)


def excel_job(base: Path) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "open"}]
    steps += [
        {"op": "copy_text", "id": "clip_text", "range": CLIP},
        {"op": "copy_text", "id": "clip_csv", "range": CLIP, "format": "csv"},
    ]
    steps += [
        {"op": "type_keys", "id": f"typed_{ref.lower()}", "range": ref, "text": key_items(text)}
        for ref, text in TYPED
    ]
    steps += [
        {"op": "paste_text", "id": f"pasted_{ref.lower()}", "range": ref, "text": text}
        for ref, text in PASTED
    ]
    steps.append({"op": "save_as", "name": "excel_edited.xlsx", "format": "xlsx"})
    return _job("excel", steps, base.name)


def edit_with_xlcraft(base: Path, out: Path) -> list[str]:
    """Make the entries; returns those xlcraft refused, as ``cell: error``."""
    refused = []
    with xlcraft.open(base) as book:
        sheet = book.sheets[0]
        for ref, text in TYPED:
            try:
                sheet.enter(ref, text)
            except xlrecalc.FormulaError as exc:
                refused.append(f"typed {ref}: {exc}")
        for ref, text in PASTED:
            try:
                sheet.write_text(ref, text)
            except xlrecalc.FormulaError as exc:
                refused.append(f"pasted {ref}: {exc}")
        book.save(out)
    return refused


def clipboard(result_dir: Path, base: Path) -> list[str]:
    """The clipboard's texts beside xlcraft's ``read_text`` of the base."""
    result = json.loads((result_dir / "result.json").read_text(encoding="utf-8"))
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"]}
    out = []
    with xlcraft.open(base) as book:
        sheet = book.sheets[0]
        for step, dialect in (("clip_text", "excel-tab"), ("clip_csv", "excel")):
            theirs = steps[step]["result"]["text"]
            ours = sheet.read_text(CLIP, dialect=dialect)  # type: ignore[arg-type]
            line = "same" if theirs == ours else f"Excel {theirs!r}\n  ours  {ours!r}"
            out.append(f"{dialect}: {line}")
        out.append(f"csv encoding: {steps['clip_csv']['result'].get('encoding')}")
    for ref, _ in TYPED:
        step = steps[f"typed_{ref.lower()}"]["result"]
        if step.get("dialogs"):
            out.append(f"typed {ref}: box {step['dialogs'][0].get('texts')}")
    return out


CAPTURES = Path(__file__).parent.parent / "tests" / "captures" / "windows"
FIELDS = ("cell", "value", "type", "formula", "number_format_id", "number_format",
          "quote_prefix", "wrap")  # fmt: skip


def _escape(text: object) -> str:
    return (
        str(text)
        .replace("\\", "\\\\")
        .replace("\t", "\\t")
        .replace("\n", "\\n")
        .replace("\r", "\\r")
    )


def scrubbed(source: Path, target: Path) -> None:
    """``source`` without the names and the path Excel wrote into it (CAPTURING.md)."""
    with zipfile.ZipFile(source) as z:
        parts = [(info, z.read(info)) for info in z.infolist()]
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in parts:
            if info.filename == "docProps/core.xml":
                data = re.sub(rb"<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>", b"", data)
                data = re.sub(rb"<dc:creator>[^<]*</dc:creator>", b"", data)
            elif re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", info.filename):
                data = re.sub(rb' refreshedBy="[^"]*"', b"", data)
            elif info.filename == "xl/workbook.xml":
                data = re.sub(
                    rb"<mc:AlternateContent\b(?:(?!</mc:AlternateContent>).)*?"
                    rb"absPath.*?</mc:AlternateContent>",
                    b"",
                    data,
                    flags=re.S,
                )
            z.writestr(info, data)


def record(result_dir: Path, base_dir: Path, *, write_base: bool = False) -> None:
    """Excel's cells after the entries, its sizes and its clipboard, as ``enter_accept.tsv``;
    with ``write_base``, the base job's workbook replaces ``enter_accept_base.xlsx`` (the
    entries were made on the committed one, so by default it is left alone)."""
    import xlio

    result = json.loads((result_dir / "result.json").read_text(encoding="utf-8"))
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"]}
    excel = next(result_dir.rglob("excel_edited.xlsx"))
    lines = [
        f"# capture/enter_accept.py; jobs {base_dir.name}, {result_dir.name}",
        f"# Excel {result['environment']['excel']['build']}, {result['environment'].get('locale')}",
    ]
    with zipfile.ZipFile(excel) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    cols = re.search(r"<cols>.*?</cols>", sheet)
    lines.append(f"# cols\t{cols[0] if cols else ''}")
    for m in re.finditer(r'<row r="(\d+)"[^>]*?\bht="([^"]+)"', sheet):
        lines.append(f"# row_height\t{m[1]}\t{m[2]}")
    for step in ("clip_text", "clip_csv"):
        lines.append(f"# {step}\t{_escape(steps[step]['result']['text'])}")
    lines.append("\t".join(FIELDS))
    with xlio.open(excel) as book:
        formats = book.styles.cell_formats
        for c in book.sheet(0).cells():
            f = formats[c.style]
            formula = "" if c.formula is None else c.formula.text
            wrap = bool(f.alignment and f.alignment.wrap_text)
            row = [
                f"{_letters(c.column)}{c.row}", repr(c.value), str(c.type), formula,
                f.number_format_id, f.number_format or "", int(f.quote_prefix), int(wrap),
            ]  # fmt: skip
            lines.append("\t".join(_escape(x) for x in row))
    (CAPTURES / "enter_accept.tsv").write_text("\n".join(lines) + "\n", encoding="utf-8")
    if write_base:
        scrubbed(next(base_dir.rglob("base.xlsx")), CAPTURES / "enter_accept_base.xlsx")


def _letters(column: int) -> str:
    out = ""
    while column:
        column, rem = divmod(column - 1, 26)
        out = chr(65 + rem) + out
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "excel", "xlcraft", "record", "compare"])
    parser.add_argument("paths", nargs="*", type=Path)
    parser.add_argument("--write-base", action="store_true", help="record: also replace the base")
    args = parser.parse_args()
    p = args.paths
    if args.action == "base":
        print(write_job(p[0], base_job(), []))
    elif args.action == "excel":
        print(write_job(p[0], excel_job(p[1]), [p[1]]))
    elif args.action == "xlcraft":
        for line in edit_with_xlcraft(p[0], p[1]):
            print(line)
    elif args.action == "record":
        record(p[0], p[1], write_base=args.write_base)
    else:
        excel = next(p[0].rglob("excel_edited.xlsx"))
        for line in clipboard(p[0], p[1]):
            print(line)
        for line in compare_files(excel, p[2]):
            print(line)


if __name__ == "__main__":
    main()
