"""Acceptance: the same edits made by Excel for Windows and by xlcraft, compared part by part.

    uv run python -m capture.accept base DIR             # job: Excel makes the base workbook
    uv run python -m capture.accept excel DIR BASE       # job: Excel makes the edits to BASE
    uv run python -m capture.accept xlcraft BASE OUT      # xlcraft makes the same edits
    uv run python -m capture.accept check DIR FILE       # job: Excel opens FILE, reads, saves
    uv run python -m capture.accept compare EXCEL OURS   # the differences, part by part

The base holds numbers, a text, a sum and a formula reading it, and a dynamic array whose size an
input sets. The edits (``EDITS``) change the sum's input and the array's size, and write a text, a
logical, an error, a date and a number; the formats (``FORMATS``) change a font, a fill, a border,
the alignment, a number format and the protection. Excel makes each edit through the object model
(``set_text``, ``format``), as a script does; xlcraft through ``set``, ``set_values`` and
``format``. Nothing here drives Excel: the jobs are written for a job runner (CAPTURING.md,
"Method").
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
import zipfile
from pathlib import Path
from typing import Any

import xlio
import xlrecalc

import xlcraft

BASE = [  # (cell, text Excel is given)
    ("A1", "1"), ("A2", "2"), ("A3", "3"), ("A4", "=SUM(A1:A3)"), ("E1", "=A4*2"),
    ("B1", "3"), ("C1", "=SEQUENCE(B1)"), ("D1", "hello"),
]  # fmt: skip
EDITS: list[tuple[str, Any, str]] = [  # (cell, value for xlcraft, text for Excel)
    ("A1", 10, "10"),
    ("B1", 5, "5"),
    ("G1", "abc", "abc"),
    ("G2", True, "TRUE"),
    ("G3", xlrecalc.ErrorValue("#N/A"), "#N/A"),
    ("G4", dt.date(2026, 12, 25), "12/25/2026"),
    ("G5", 12.5, "12.5"),
    ("D1", "hello again", "hello again"),
]
RED, YELLOW = 0x0000FF, 0x00FFFF  # Excel's object model gives colors as BGR integers
FORMATS: list[tuple[str, dict[str, Any], dict[str, Any]]] = [  # (range, xlcraft, job step)
    ("H1:I2", {"font": xlcraft.Font(bold=True, color="#FF0000")},
     {"font": {"bold": True, "color": RED}}),
    ("H1", {"fill": "#FFFF00"}, {"interior": {"color": YELLOW}}),
    ("H1:I1", {"border": xlcraft.Border(bottom="thin")},
     {"borders": {"bottom": {"line_style": 1, "weight": 2}}}),
    ("I2", {"alignment": xlcraft.Alignment(horizontal="center", wrap_text=True)},
     {"align": {"horizontal": -4108, "wrap": True}}),
    ("G5", {"number_format": "0.00%"}, {"number_format": "0.00%"}),
    ("H2", {"protection": xlcraft.Protection(locked=False)}, {"locked": False}),
]  # fmt: skip


def _job(kind: str, steps: list[dict[str, Any]], file: str | None) -> dict[str, Any]:
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    book: dict[str, Any] = {"steps": steps}
    if file is not None:
        book["file"] = file
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-accept-{kind}",
        "package": "xlcraft",
        "purpose": f"xlcraft acceptance, {kind}: set and format edits compared with Excel's",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [book],
    }


def write_job(root: Path, job: dict[str, Any], inputs: list[Path]) -> Path:
    out = root / job["job_id"]
    (out / "files").mkdir(parents=True)
    for path in inputs:
        shutil.copy(path, out / "files" / path.name)
    (out / "job.json").write_text(json.dumps(job, indent=1) + "\n", encoding="utf-8")
    return out


def base_job() -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    steps += [{"op": "set_text", "range": ref, "text": [[text]]} for ref, text in BASE]
    steps.append({"op": "save_as", "name": "base.xlsx", "format": "xlsx"})
    return _job("base", steps, None)


def excel_job(base: Path) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "open"}]
    steps += [{"op": "set_text", "range": ref, "text": [[text]]} for ref, _, text in EDITS]
    steps += [{"op": "format", "range": ref, **job} for ref, _, job in FORMATS]
    steps.append({"op": "save_as", "name": "excel_edited.xlsx", "format": "xlsx"})
    return _job("excel", steps, base.name)


def check_job(path: Path) -> dict[str, Any]:
    steps = [
        {"op": "open"},
        {"op": "read", "range": "A1:I5", "props": ["value2", "formula2", "number_format"]},
        {"op": "save_as", "name": "checked.xlsx", "format": "xlsx"},
    ]
    return _job("check", steps, path.name)


def edit_with_xlcraft(base: Path, out: Path) -> xlcraft.SaveReport:
    with xlcraft.open(base) as book:
        sheet = book.sheets[0]
        for ref, value, _ in EDITS:
            sheet.set(ref, value)
        for ref, kwargs, _ in FORMATS:
            sheet.format(ref, **kwargs)
        return book.save(out)


def _cells(path: Path) -> dict[str, tuple[Any, ...]]:
    with xlio.open(path) as book:
        styles = book.styles
        out = {}
        for c in book.sheet(0).cells():
            f = styles.cell_formats[c.style] if c.style < len(styles.cell_formats) else None
            fmt = None
            if f is not None:
                fmt = (
                    f.number_format_id, f.number_format,
                    None if f.font is None else (f.font.name, f.font.size, bool(f.font.bold),
                                                 f.font.color and f.font.color.rgb),
                    None if f.fill is None else repr(f.fill)[:120],
                    None if f.border is None else tuple(
                        getattr(getattr(f.border, s), "style", None)
                        for s in ("left", "right", "top", "bottom")),
                    None if f.alignment is None
                    else (f.alignment.horizontal, f.alignment.wrap_text),
                    None if f.protection is None else f.protection.locked,
                )  # fmt: skip
            formula = None if c.formula is None else (c.formula.text, c.formula.kind, c.formula.ref)
            ref = f"{_letters(c.column)}{c.row}"
            out[ref] = (repr(c.value), str(c.type), formula, fmt)
        return out


def _letters(column: int) -> str:
    out = ""
    while column:
        column, rem = divmod(column - 1, 26)
        out = chr(65 + rem) + out
    return out


def compare(excel: Path, ours: Path) -> list[str]:
    """Every difference: parts present and changed, then cells and their formats."""
    lines = []
    with zipfile.ZipFile(excel) as a, zipfile.ZipFile(ours) as b:
        names_a, names_b = set(a.namelist()), set(b.namelist())
        for name in sorted(names_a - names_b):
            lines.append(f"part only in Excel's: {name}")
        for name in sorted(names_b - names_a):
            lines.append(f"part only in ours: {name}")
        for name in sorted(names_a & names_b):
            if a.read(name) != b.read(name):
                lines.append(f"part differs: {name}")
    cells_a, cells_b = _cells(excel), _cells(ours)
    for ref in sorted(set(cells_a) | set(cells_b), key=lambda r: (len(r), r)):
        x, y = cells_a.get(ref), cells_b.get(ref)
        if x != y:
            fields = ("value", "type", "formula", "format")
            if x is None or y is None:
                lines.append(f"cell {ref}: Excel {x} / ours {y}")
                continue
            diff = [f"{n}: {u} / {v}" for n, u, v in zip(fields, x, y, strict=True) if u != v]
            lines.append(f"cell {ref}: " + "; ".join(diff))
    return lines


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "excel", "xlcraft", "check", "compare"])
    parser.add_argument("paths", nargs="*", type=Path)
    args = parser.parse_args()
    p = args.paths
    if args.action == "base":
        print(write_job(p[0], base_job(), []))
    elif args.action == "excel":
        print(write_job(p[0], excel_job(p[1]), [p[1]]))
    elif args.action == "check":
        print(write_job(p[0], check_job(p[1]), [p[1]]))
    elif args.action == "xlcraft":
        report = edit_with_xlcraft(p[0], p[1])
        print(report.path, [n.code for n in report.notices], report.recalculation)
    else:
        for line in compare(p[0], p[1]):
            print(line)


if __name__ == "__main__":
    main()
