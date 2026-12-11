"""The format Show Details gives its table's date column, by the column's cells:
``pivot_drill_dates``.

    uv run python -m capture.pivot_drill_dates job OUT_DIR       # the Windows job's folder
    uv run python -m capture.pivot_drill_dates record RESULTS    # windows/<suite>.tsv
    uv run python -m capture.pivot_drill_dates mac               # Excel for Mac: drives it
    uv run python -m capture.pivot_drill_dates mac-record BUILD  # <suite>_mac.tsv

Excel is driven only by the job and the ``mac`` action. Show Details makes a table whose date
column has a data format (``dataDxfId``) or none. Each of :data:`PATTERNS` is a column of dates
without (``.``) and with a time of day (``|``), blanks (``_``) and texts (``t``), top to bottom as
the new table shows them: every column of one to five dates, longer ones, and some with blanks or
texts. Each is the records of one name of a pivot table Excel built (xlrecalc's ``pivot_filter``
``n_date_between``, its filter taken out and its source, ``Data!A1:F21``, made longer in file
form; names in the row field), refreshed, and shown from the name's value, twenty-four or so to a
workbook. The source holds each column upside down under forty records of another name: Excel brings
records forward from the last (capture ``pivot_drill``).

Windows: the job format's ``refresh_pivot`` and ``drill_down`` (``Range.ShowDetail``), an ``.xlsx``
copy saved. Mac: AppleScript's ``refresh table`` and ``show detail``. Recorded per column: each
cell's kind (``.``, ``|``, ``_``, ``t``, by its value) and number format, and the ``dxf`` of the
table's Date column.
"""

from __future__ import annotations

import argparse
import datetime as dt
import io
import itertools
import json
import re
import shutil
import zipfile
from pathlib import Path
from typing import Any

from capture import archives
from capture.pivot_drill import ROOT, _parts, _pivot_active

SUITE = "pivot_drill_dates"
SOURCE = archives.workbook(ROOT / "tests/captures/xlrecalc/files/pivot_filter/n_date_between.xlsx")
_LEAD = 40
_LONGER = (
    "|||||.", "|||||..", "|||||...", ".....|", ".....||", ".....|||", "||||.|.|.", "....|.|.|",
    "...||...||", "|||..|||..", "|..|..|..|..", ".||.||.||.||", "||||||||...|.", "........|||.|",
    "||||||....", "......||||", "|.........", ".|||||||||",
)  # fmt: skip
_OTHERS = (
    "||||_", "...._", "||_..", "|_|_|", "._._.", "___|.", "____|", "|||__", "_____|", ".|||||_____",
    "|||__.", "||||t", "....t", "||t..", "tttt|", "|||tt",
)  # fmt: skip
PATTERNS: tuple[str, ...] = (
    *("".join(p) for n in range(1, 6) for p in itertools.product(".|", repeat=n)),
    *_LONGER, *_OTHERS,
)  # fmt: skip
_PER_BOOK = 24
BOOKS = [PATTERNS[k : k + _PER_BOOK] for k in range(0, len(PATTERNS), _PER_BOOK)]


def _cell(kind: str, k: int) -> Any:
    day = dt.datetime(2026, 1, 1) + dt.timedelta(days=k % 300)
    return {".": day, "|": day + dt.timedelta(hours=9, minutes=30), "_": None, "t": "n/a"}[kind]


def base(path: Path, book: int) -> None:
    """Write workbook ``book``'s, its pivot table to refresh, at ``path``."""
    import xlcraft

    rows: list[list[Any]] = [["C", "lead", 1, _cell(".", k), 1, 1] for k in range(_LEAD)]
    for n, pattern in enumerate(BOOKS[book], start=1):
        for kind in reversed(pattern):
            rows.append(["C", f"name {n:02d}", n, _cell(kind, len(rows)), 1, 1])

    def change(part: str, body: bytes) -> bytes:
        if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", part):
            body, n = re.subn(rb"<filters\b.*?</filters>", b"", body, flags=re.S)
            assert n == 1
        elif re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", part):
            old, new = b'<worksheetSource ref="A1:F21"', b'<worksheetSource ref="A1:F%d"'
            assert body.count(old) == 1
            body = body.replace(old, new % (len(rows) + 1))
        return body

    path.write_bytes(_parts(SOURCE.read_bytes(), change))
    with xlcraft.open(path, refit_columns=False) as opened:
        data = opened["Data"]
        for r, row in enumerate(rows, start=2):
            for column, value in zip("ABCDEF", row, strict=True):
                date = isinstance(value, dt.datetime)
                form = ("m/d/yyyy h:mm" if value.hour else "m/d/yyyy") if date else None
                data.set(f"{column}{r}", value, number_format=form)
        opened.save(path, recalculate="off")
    path.write_bytes(_pivot_active(path.read_bytes()))


def _cells(book: int) -> list[str]:
    """Each name's value cell: the names follow ``lead`` (``B4``), as the refresh meets them."""
    return [f"B{5 + k}" for k in range(len(BOOKS[book]))]


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-drill-dates"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for book in range(len(BOOKS)):
        base(out / "files" / f"book{book}.xlsx", book)
        steps: list[dict[str, Any]] = [{"op": "open"}, {"op": "refresh_pivot", "pivot": "PT"}]
        steps += [{"op": "drill_down", "range": f"Pivot!{cell}"} for cell in _cells(book)]
        steps += [
            {"op": "save_as", "name": f"book{book}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": f"book{book}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: the format Show Details gives its table's date column",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def records(data: bytes, book: int) -> list[str]:
    """Each name's shown column: its cells' kinds and formats, and the column's data format."""
    import xlio

    found: dict[str, str] = {}
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        dxfs = re.findall(r"<dxf>.*?</dxf>", z.read("xl/styles.xml").decode(), re.S)
        with xlio.open(io.BytesIO(data)) as read:
            formats = read.styles.cell_formats
            for sheet in read:
                if sheet.name in ("Data", "Pivot"):
                    continue
                cells = {(c.row, c.column): c for c in sheet.cells()}
                (table,) = sheet.tables
                last = int(table.ref.rpartition(":")[2].lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ"))
                name = str(cells[2, 2].value)
                kinds, shown = "", []
                for r in range(2, last + 1):
                    c = cells.get((r, 4))
                    value = c.value if c is not None else None
                    kinds += ("_" if value is None else "t" if isinstance(value, str)
                              else "|" if float(value) % 1 else ".")  # fmt: skip
                    xf = formats[c.style] if c is not None else None
                    shown.append("-" if xf is None else str(xf.number_format_id))
                body = z.read(table.part.lstrip("/")).decode()
                column = re.search(r'<tableColumn\b[^>]*\sname="Date"[^>]*>', body)
                assert column is not None
                at = re.search(r'\sdataDxfId="(\d+)"', column[0])
                dxf = dxfs[int(at[1])] if at is not None else ""
                found[name] = f"{kinds}\t{','.join(shown)}\t{dxf}"
    return [
        f"{book}\t{n}\t{pattern}\t{found.get(f'name {n:02d}', 'absent')}"
        for n, pattern in enumerate(BOOKS[book], start=1)
    ]


def _written(target: Path, head: str, copies: list[Path]) -> Path:
    lines = [head]
    for book, saved in enumerate(copies):
        lines += records(saved.read_bytes(), book) if saved.exists() else [f"{book}\tabsent"]
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def record(results: Path) -> Path:
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    return _written(
        ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv",
        f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}",
        [results / "artifacts" / f"book{k}.win.xlsx" for k in range(len(BOOKS))],
    )


def mac() -> None:
    """Each workbook by AppleScript; the copies and the log into ``capture/build``."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def tell(*lines: str) -> str:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        return "ok" if r.returncode == 0 else f"error {' '.join(r.stderr.split())[:160]}"

    tell("activate", "set display alerts to false")
    for book in range(len(BOOKS)):
        src, saved = (CONTAINER / f"drill_dates_{book}{end}.xlsx" for end in ("", ".mac"))
        for p in (src, saved):
            p.unlink(missing_ok=True)
        base(src, book)
        ws = f'worksheet "Pivot" of workbook "{src.name}"'
        log["steps"][book] = [
            tell(f'open workbook workbook file name "{src}" update links do not update links'),
            tell(f'refresh table (pivot table "PT" of {ws})'),
            *(tell(f'set show detail of range "{c}" of {ws} to true') for c in _cells(book)),
            tell(f'save workbook as workbook "{src.name}" filename "{saved}" '
                 "file format workbook normal file format"),
            tell(f'close workbook "{saved.name}" saving no'),
        ]  # fmt: skip
        if saved.exists():
            shutil.copyfile(saved, BUILD / f"{SUITE}_{book}.mac.xlsx")
    tell("set display alerts to true")
    (BUILD / f"{SUITE}_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"]))


def mac_record(build: Path) -> Path:
    log = json.loads((build / f"{SUITE}_mac.json").read_text(encoding="utf-8"))
    return _written(
        ROOT / "tests" / "captures" / f"{SUITE}_mac.tsv",
        f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}, AppleScript's refresh table and "
        "show detail of a range set true, then save workbook as",
        [build / f"{SUITE}_{k}.mac.xlsx" for k in range(len(BOOKS))],
    )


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
