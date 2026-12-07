"""Acceptance for sheets and names: Excel's edits against xlcraft's, on both platforms.

    uv run python -m capture.book_accept base DIR             # Windows job: the base workbook
    uv run python -m capture.book_accept excel DIR BASE       # Windows job: the edits to BASE
    uv run python -m capture.book_accept mac                  # drive Excel for Mac:
                                                              # base and edited copies into
                                                              # capture/build/
    uv run python -m capture.book_accept xlcraft BASE OUT PLATFORM   # xlcraft's edits
    uv run python -m capture.book_accept compare EXCEL OURS   # the parts that differ, ids aside

The base has sheets ``Sheet1`` (active, holding A1), ``Two`` and ``Three``, and a name ``Gone``.
The edits (``EDITS``): a sheet added after the active one (the + button: on the Mac with Excel's
own name, on Windows named ``Sheet2`` as the job format needs a name), ``Data`` added before
``Sheet1``, ``Three`` moved before ``Two`` (each becomes active, as in Excel), ``Two`` hidden,
``Sheet1``'s tab colored red, names ``Rate`` (the workbook's) and ``Here`` (``Three``'s) set and
``Gone`` removed, and ``Sheet1`` made active. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import zipfile
from pathlib import Path
from typing import Any

WB = "active workbook"
RED = 255  # r + 256 g + 65536 b, as the job format takes a color


def _ws(name: str) -> str:
    return f'worksheet "{name}" of {WB}'


def _job(kind: str, steps: list[dict[str, Any]], file: str | None) -> dict[str, Any]:
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    book: dict[str, Any] = {"steps": steps}
    if file is not None:
        book["file"] = file
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-book-{kind}",
        "package": "xlcraft",
        "purpose": f"xlcraft acceptance, {kind}: sheets added, moved, hidden, colored; names",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [book],
    }


def base_job() -> dict[str, Any]:
    steps: list[dict[str, Any]] = [
        {"op": "new_workbook"},
        {"op": "set_text", "range": "A1", "text": [["1"]]},
        {"op": "add_sheet", "name": "Two", "after": "Sheet1"},
        {"op": "add_sheet", "name": "Three", "after": "Two"},
        {"op": "defined_name", "name": "Gone", "refers_to": "=Sheet1!$A$1"},
        {"op": "view", "sheet": "Sheet1"},
        {"op": "save_as", "name": "base.xlsx", "format": "xlsx"},
    ]
    return _job("base", steps, None)


def excel_job(base: Path) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [
        {"op": "open"},
        {"op": "add_sheet", "name": "Sheet2", "after": "Sheet1"},
        {"op": "add_sheet", "name": "Data", "before": "Sheet1"},
        {"op": "move_sheet", "sheet": "Three", "before": "Two"},
        {"op": "sheet_visibility", "sheet": "Two", "visibility": "hidden"},
        {"op": "tab_color", "sheet": "Sheet1", "color": RED},
        {"op": "defined_name", "name": "Rate", "refers_to": "=0.05"},
        {"op": "defined_name", "name": "Here", "sheet": "Three", "refers_to": "=Three!$B$2"},
        {"op": "defined_name", "name": "Gone", "delete": True},
        {"op": "view", "sheet": "Sheet1"},
        {"op": "save_as", "name": "excel_edited.xlsx", "format": "xlsx"},
    ]
    return _job("excel", steps, base.name)


def edit_with_xlcraft(base: Path, out: Path, platform: str) -> None:
    import xlcraft

    with xlcraft.open(base, platform=platform) as book:
        book.create_sheet()  # after the active sheet, Excel's name: Sheet2
        book.create_sheet("Data", before="Sheet1")
        book.move_sheet("Three", before="Two")
        book.set_sheet_visibility("Two", "hidden")
        book["Sheet1"].set_tab_color("#FF0000")
        book.define_name("Rate", "=0.05")
        book.define_name("Here", "=Three!$B$2", scope="Three")
        book.delete_name("Gone")
        book.set_active_sheet("Sheet1")
        book.save(out)


def mac() -> None:
    import shutil

    from capture.excel import BUILD, CONTAINER
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    base, edited = CONTAINER / "book_base_mac.xlsx", CONTAINER / "book_edited_mac.xlsx"
    log: list[str] = []

    def tell(*lines: str) -> None:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log.append(f"{lines[0][:80]!r}: {r.returncode} {r.stderr.strip()[:160]} {r.stdout.strip()}")

    def save(path: Path) -> None:
        tell("set display alerts to false",
             f'save workbook as active workbook filename "{path}" file format workbook normal '
             "file format", "set display alerts to true")  # fmt: skip

    for path in (base, edited):
        path.unlink(missing_ok=True)
    tell("activate", "make new workbook", "delay 1")
    tell(f'set value of range "A1" of {_ws("Sheet1")} to 1')
    tell(f'make new worksheet at after {_ws("Sheet1")} with properties {{name:"Two"}}')
    tell(f'make new worksheet at after {_ws("Two")} with properties {{name:"Three"}}')
    tell(f'make new named item at {WB} with properties {{name:"Gone", references:"=Sheet1!$A$1"}}')
    tell(f"activate object {_ws('Sheet1')}")
    save(base)
    tell("close active workbook saving no")
    tell(f'open workbook workbook file name "{base}"', "delay 1")
    tell(f"make new worksheet at after {_ws('Sheet1')}")  # Excel's own name
    tell(f'make new worksheet at before {_ws("Sheet1")} with properties {{name:"Data"}}')
    tell(f"move {_ws('Three')} to before {_ws('Two')}")
    tell(f"set visible of {_ws('Two')} to sheet hidden")
    tell(f"set color of sheet tab of {_ws('Sheet1')} to {{255, 0, 0}}")
    tell(f'make new named item at {WB} with properties {{name:"Rate", references:"=0.05"}}')
    tell(f'make new named item at {_ws("Three")} with properties '
         '{name:"Here", references:"=Three!$B$2"}')  # fmt: skip
    tell(f'delete named item "Gone" of {WB}')
    tell(f"activate object {_ws('Sheet1')}")
    tell(f"get name of every worksheet of {WB}")
    save(edited)
    tell("close active workbook saving no")
    for path in (base, edited):
        if path.exists():
            shutil.copy(path, BUILD / path.name)
    (BUILD / "book_mac_log.txt").write_text("\n".join(log) + "\n", encoding="utf-8")
    print("\n".join(log))


def volatile(data: bytes) -> bytes:
    """A part without what changes from save to save: ids, times, the save folder."""
    folder = rb'<mc:AlternateContent xmlns:mc="[^"]*"><mc:Choice Requires="x15"><x15ac:absPath'
    data = re.sub(folder + rb"[^>]*/></mc:Choice></mc:AlternateContent>", b"", data)
    data = re.sub(rb"\{[0-9A-F-]{36}\}", b"{ID}", data)
    data = re.sub(rb' spans="[^"]*"', b"", data)
    return re.sub(rb"\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ", b"TIME", data)


def _sheet_parts(z: zipfile.ZipFile) -> dict[str, str]:
    """Each sheet's name and its part, through the workbook's relationships."""
    book = z.read("xl/workbook.xml").decode()
    rels = z.read("xl/_rels/workbook.xml.rels").decode()
    targets = {
        m[1]: "xl/" + m[2]
        for m in re.finditer(r'<Relationship Id="([^"]+)"[^>]*?Target="([^"]+)"', rels)
    }
    return {
        m[1]: targets[m[2]] for m in re.finditer(r'<sheet name="([^"]+)"[^>]*?r:id="([^"]+)"', book)
    }


def compare(excel: Path, ours: Path) -> list[str]:
    """The parts that differ, sheets matched by name (Excel's save renames their parts in tab
    order and renumbers the workbook's relationships), ids, times and ``spans`` aside."""
    out = []
    with zipfile.ZipFile(excel) as a, zipfile.ZipFile(ours) as b:
        sa, sb = _sheet_parts(a), _sheet_parts(b)
        if list(sa) != list(sb):
            out.append(f"sheets: Excel {list(sa)} / ours {list(sb)}")
        for name in sorted(sa.keys() & sb.keys()):
            if volatile(a.read(sa[name])) != volatile(b.read(sb[name])):
                out.append(f"differs: sheet {name}")
        rid = re.compile(rb' r:id="[^"]*"')
        for part in ("xl/workbook.xml", "docProps/app.xml", "xl/styles.xml"):
            if rid.sub(b"", volatile(a.read(part))) != rid.sub(b"", volatile(b.read(part))):
                out.append(f"differs: {part}")
        rest = set(a.namelist()) ^ set(b.namelist())
        out += [f"only in one: {n}" for n in sorted(rest) if n not in sa.values() | sb.values()]
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "excel", "mac", "xlcraft", "compare"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    p = args.paths
    if args.action in ("base", "excel"):
        from capture.accept import write_job

        job = base_job() if args.action == "base" else excel_job(Path(p[1]))
        print(write_job(Path(p[0]), job, [] if args.action == "base" else [Path(p[1])]))
    elif args.action == "mac":
        mac()
    elif args.action == "xlcraft":
        edit_with_xlcraft(Path(p[0]), Path(p[1]), p[2])
    else:
        print("\n".join(compare(Path(p[0]), Path(p[1]))))


if __name__ == "__main__":
    main()
