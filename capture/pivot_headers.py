"""The names Excel gives a pivot table's fields whose headers are no texts: ``pivot_headers``.

    uv run python -m capture.pivot_headers job OUT_DIR         # the Windows job's folder
    uv run python -m capture.pivot_headers record RESULTS      # windows/<suite>.tsv and the table
                                                               # the Mac refreshes
    uv run python -m capture.pivot_headers mac                 # Excel for Mac: drives it
    uv run python -m capture.pivot_headers mac-record BUILD    # <suite>_mac.tsv

Excel is driven only by the job and the ``mac`` action. ``Data`` holds two records under the headers
of :data:`HEADERS`: numbers, dates and logicals in several number formats, one in a column too
narrow for it; an error heads the second column of a source of its own (``error``). On Windows
Excel builds a pivot table of them (the job format's ``pivot_table``: the first field on the rows)
and saves a copy (``built``); refreshes it (``again``); then, in a copy of its own, the number formats of some headers are changed
(:data:`FORMATS`) and the table refreshed (``formatted``). On the Mac the table Windows built
(``tests/captures/windows/pivot_headers/built.xlsx``) is refreshed through AppleScript, as it is and
with the formats changed. Operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
Recorded per copy: each field of the pivot cache with the column's number, its header's value and
format, and its name.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import zipfile
from pathlib import Path
from typing import Any
from xml.sax.saxutils import unescape

ROOT = Path(__file__).resolve().parents[1]
SUITE = "pivot_headers"
BUILT = ROOT / "tests/captures/windows" / SUITE / "built.xlsx"
DAY = dt.datetime(2024, 1, 5)
# a header's value or formula, and its number format
HEADERS: list[tuple[Any, str]] = [
    ("Item", "General"), (2023, "General"), (2024, "0.00"), (0.5, "0%"), (0.25, "General"),
    (DAY, "m/d/yyyy"), (dt.datetime(2024, 2, 6), "yyyy-mm-dd"),
    (dt.datetime(2024, 3, 7, 13, 30), "m/d/yyyy h:mm"), (45359, "General"), (1234567.891, "#,##0"),
    (0.1 + 0.2, "General"), (123456789012345, "General"), (1.5e-20, "General"),
    (-5, "0;(0)"), (7, 'General" kg"'), (True, "General"), (False, "General"),
    (123456789, "General"), (dt.datetime(2024, 4, 8), "mmm"), (1 / 3, "General"),
]  # fmt: skip
NARROW = 18  # the column of 123456789, two characters wide
# the headers' formats changed before a refresh, by column
FORMATS = {2: "0.0", 4: "0.00", 6: "d-mmm-yy", 9: "m/d/yyyy"}
LAST = "T"


def base(path: Path, headers: list[tuple[Any, str]] = HEADERS) -> None:
    import xlcraft
    from xlcraft._refs import address

    with xlcraft.new(platform="windows") as book:
        sheet = book["Sheet1"]
        book.rename_sheet("Sheet1", "Data")
        for c, (value, code) in enumerate(headers, start=1):
            cell = address(1, c)
            sheet.format(cell, number_format=code)
            if isinstance(value, str) and value.startswith("="):
                sheet.set_formula(cell, value)
            else:
                sheet.set(cell, value)
            sheet.set_values(address(2, c), [[c], [c * 2]])
        sheet.set_column_width(NARROW, 2)
        book.create_sheet("Pivot")
        book.save(path)


def job(root: Path, stamp: str) -> Path:
    from xlcraft._refs import address

    job_id = f"xlcraft-{stamp}-pivot-headers"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    table = {"op": "pivot_table", "id": "table", "source": f"Data!A1:{LAST}3",
             "destination": "Pivot!A3", "name": "PT", "rows": ["Item"]}  # fmt: skip
    refresh = {"op": "refresh_pivot", "id": "refresh", "pivot": "PT"}
    formats = [
        {"op": "format", "range": f"Data!{address(1, c)}", "number_format": code}
        for c, code in FORMATS.items()
    ]

    def copy(name: str) -> dict[str, Any]:
        return {"op": "save_as", "name": f"{name}.win.xlsx", "format": "xlsx"}

    workbooks = []
    for name, steps in {
        "plain": [table, copy("built"), refresh, copy("again")],
        "formats": [table, *formats, refresh, copy("formatted")],
        "error": [{**table, "source": "Data!A1:B3"}, copy("error")],
    }.items():
        headers = [("Item", "General"), ("=NA()", "General")] if name == "error" else HEADERS
        base(out / "files" / f"{name}.xlsx", headers)
        steps = [{"op": "open"}, *steps, {"op": "close", "save": False}]
        workbooks.append({"file": f"{name}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: the names of fields whose headers are no texts",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def fields(path: Path, formats: bool) -> list[str]:
    """The cache's fields of a saved copy, one a line, with their headers."""
    if not path.exists():
        return ["absent"]
    with zipfile.ZipFile(path) as z:
        (part,) = [n for n in z.namelist() if "pivotCacheDefinition" in n and n.endswith(".xml")]
        text = z.read(part).decode("utf-8")
    quotes = {"&quot;": '"', "&apos;": "'"}
    names = [unescape(n, quotes) for n in re.findall(r'<cacheField\b[^>]*?\sname="([^"]*)"', text)]
    lines = []
    for c, name in enumerate(names, start=1):
        value, code = HEADERS[c - 1] if c <= len(HEADERS) else (None, "")
        shown = value.isoformat() if isinstance(value, dt.datetime) else repr(value)
        lines.append(f"{c}\t{shown}\t{FORMATS.get(c, code) if formats else code}\t{name!r}")
    return lines


def record(results: Path) -> Path:
    from capture.enter_accept import scrubbed

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    for w in result["workbooks"]:
        for s in w["steps"]:
            if s.get("id"):
                why = " ".join(str((s.get("error") or {}).get("message") or "").split())[:160]
                lines.append(f"step\t{w['file']}\t{s['id']}\t{s['status']}\t{why}")
    for name in ("built", "again", "formatted"):
        found = fields(results / "artifacts" / f"{name}.win.xlsx", name == "formatted")
        lines += [f"{name}\t{line}" for line in found]
    lines += [f"error\t{x}" for x in fields(results / "artifacts" / "error.win.xlsx", False)]
    BUILT.parent.mkdir(parents=True, exist_ok=True)
    scrubbed(results / "artifacts" / "built.win.xlsx", BUILT)
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """The table Windows built refreshed, as it is and with the formats changed."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript
    from xlcraft._refs import address

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def tell(*lines: str) -> str:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        return "ok" if r.returncode == 0 else f"error {' '.join(r.stderr.split())[:160]}"

    tell("activate", "set display alerts to false")
    for name in ("again", "formatted"):
        src, saved = CONTAINER / f"{SUITE}_{name}.xlsx", CONTAINER / f"{SUITE}_{name}.mac.xlsx"
        for p in (src, saved):
            p.unlink(missing_ok=True)
        shutil.copyfile(BUILT, src)
        steps = log["steps"][name] = {}
        steps["open"] = tell(
            f'open workbook workbook file name "{src}" update links do not update links'
        )
        book = f'workbook "{src.name}"'
        if name == "formatted":
            for c, code in FORMATS.items():
                cell = f'range "{address(1, c)}" of worksheet "Data" of {book}'
                steps[f"format {c}"] = tell(f'set number format of {cell} to "{code}"')
        steps["refresh"] = tell(f'refresh table (pivot table "PT" of worksheet "Pivot" of {book})')
        steps["save"] = tell(
            f'save workbook as {book} filename "{saved}" file format workbook normal file format'
        )
        steps["close"] = tell(f'close workbook "{saved.name}" saving no')
        if saved.exists():
            shutil.copyfile(saved, BUILD / saved.name)
    tell("set display alerts to true")
    (BUILD / f"{SUITE}_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_record(build: Path) -> Path:
    log = json.loads((build / f"{SUITE}_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}, AppleScript's refresh table of "
        f"windows/{SUITE}/built.xlsx, then save workbook as"
    ]
    for name, steps in log["steps"].items():
        lines += [f"step\t{name}\t{what}\t{said}" for what, said in steps.items()]
    for name in log["steps"]:
        found = fields(build / f"{SUITE}_{name}.mac.xlsx", name == "formatted")
        lines += [f"{name}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / f"{SUITE}_mac.tsv"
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
