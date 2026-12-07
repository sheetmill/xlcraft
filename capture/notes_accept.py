"""Notes and threaded comments added as Excel adds them, on both platforms.

    uv run python -m capture.notes_accept base PLATFORM    # the base, into tests/captures/
    uv run python -m capture.notes_accept job DIR          # Windows job: every case
    uv run python -m capture.notes_accept mac              # drive Excel for Mac
    uv run python -m capture.notes_accept record PLATFORM RESULTS

The base (``base``, made by xlcraft for each platform): sheet ``Data`` with column B widened,
row 3 made taller, a merge D5:E6 and column G hidden. Each case (``CASES``) adds notes (the job
format's ``add_note``, AppleScript's ``add comment``) or, on Windows, a threaded comment
(``add_threaded_comment``) to its own copy of the base, which is saved. ``notes`` reads each
note's cell, text and box (its anchor and its place and size), and each thread's cell and text.
Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

# (kind, cell, text): "note" or "thread"
Step = tuple[str, str, str]
CASES: dict[str, list[Step]] = {
    "note_a1": [("note", "A1", "first")],
    "note_tall_wide": [("note", "C3", "beside a wide column, in a tall row")],
    "note_merge": [("note", "D5", "on a merge")],
    "note_hidden": [("note", "F2", "its box over a hidden column")],
    "note_right_edge": [("note", "XFC10", "near the last column")],
    "note_bottom_edge": [("note", "A1048575", "near the last row")],
    "note_replace": [("note", "B8", "the first text"), ("note", "B8", "the second text")],
    "thread": [("thread", "B10", "a threaded comment")],
}
WINDOWS_ONLY = {"thread"}  # Excel for Mac's AppleScript adds no threaded comment


def base(platform: str, path: Path) -> None:
    import xlcraft

    with xlcraft.new(platform=platform) as book:  # type: ignore[arg-type]
        data = book["Sheet1"]
        book.rename_sheet("Sheet1", "Data")
        data.set("A1", 1)
        data.set_column_width("B", 30)
        data.set_row_height(3, 40)
        data.merge_cells("D5:E6")
        data.hide_columns("G")
        book.save(path)


def job(stamp: str) -> dict[str, Any]:
    close = {"op": "close", "save": False}
    books = []
    for name, steps in CASES.items():
        made = [
            {"op": "add_note" if kind == "note" else "add_threaded_comment", "id": f"{name}_{i}",
             "range": f"Data!{cell}", "text": text}
            for i, (kind, cell, text) in enumerate(steps)
        ]  # fmt: skip
        books.append({"file": "notes_base.xlsx", "steps": [
            {"op": "open"}, *made, {"op": "save_as", "name": f"{name}.xlsx", "format": "xlsx"},
            close,
        ]})  # fmt: skip
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-notes",
        "package": "xlcraft",
        "purpose": "xlcraft notes and threaded comments: their places, texts and boxes",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def mac() -> None:
    import shutil

    from capture.excel import BUILD, CONTAINER, ROOT
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / "notes_base_mac.xlsx"
    log: dict[str, list[str]] = {}
    for name, steps in CASES.items():
        if name in WINDOWS_ONLY:
            continue
        path = CONTAINER / f"notes_{name}_mac.xlsx"
        shutil.copy(source, path)
        osascript('tell application "Microsoft Excel"\nactivate\nset display alerts to false\n'
                  f'open workbook workbook file name "{path}" update links do not update links\n'
                  "delay 1\nend tell")  # fmt: skip
        for _, cell, text in steps:
            ws = 'worksheet "Data" of active workbook'
            r = osascript('tell application "Microsoft Excel" to add comment range '
                          f'"{cell}" of {ws} comment text "{text}"')  # fmt: skip
            log.setdefault(name, []).append(f"{r.returncode} {r.stderr.strip()[:160]}")
        osascript('tell application "Microsoft Excel"\nsave active workbook\n'
                  "close active workbook saving no\n"
                  "set display alerts to true\nend tell")  # fmt: skip
        shutil.copy(path, BUILD / path.name)
    (BUILD / "notes_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:2000])


_SHAPE = re.compile(r"<v:shape\b(.*?)</v:shape>", re.S)


def notes(path: Path) -> list[str]:
    """Each note's cell and text, each box's anchor, place and size, each thread's cell and
    text (the authors aside: Excel's user name is the machine's)."""
    import xlio

    out: list[str] = []
    with xlio.open(path) as book:
        sheet = book.sheet("Data")
        for c in sheet.comments:
            if not (c.author or "").startswith("tc="):
                out.append(f"note {c.ref} {c.text.text}")
        for t in sheet.threaded_comments:
            out.append(f"thread {t.ref} {t.text}")
    with zipfile.ZipFile(path) as z:
        for name in sorted(n for n in z.namelist() if n.endswith(".vml")):
            text = z.read(name).decode("utf-8", "replace")
            for m in _SHAPE.finditer(text):
                shape = m.group(1)
                if "x:ClientData" not in shape or 'ObjectType="Note"' not in shape:
                    continue
                anchor = re.search(r"<x:Anchor>\s*([^<]*?)\s*</x:Anchor>", shape)
                row = re.search(r"<x:Row>(\d+)</x:Row>", shape)
                column = re.search(r"<x:Column>(\d+)</x:Column>", shape)
                style = re.search(r"style=(?:\"([^\"]*)\"|'([^']*)')", shape)
                place = {
                    k: v
                    for k, v in re.findall(
                        r"([\w-]+):\s*([^;]+)", (style.group(1) or style.group(2)) if style else ""
                    )
                    if k in ("margin-left", "margin-top", "width", "height")
                }
                where = re.sub(r"\s+", "", anchor.group(1)) if anchor else "?"
                sizes = " ".join(f"{k}={place[k]}" for k in sorted(place))
                out.append(
                    f"box {row.group(1) if row else '?'} {column.group(1) if column else '?'} "
                    f"anchor {where} {sizes}"
                )
    return sorted(out)


def record(platform: str, results: Path) -> Path:
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {n: results / "artifacts" / f"{n}.xlsx" for n in CASES}
        build = result["environment"]["excel"]["build"]
        lines = [f"# capture/notes_accept.py job {result['job_id']} (manifest_sha256 "
                 f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
        target = folder / "windows" / "notes_accept.tsv"
    else:
        files = {n: results / f"notes_{n}_mac.xlsx" for n in CASES if n not in WINDOWS_ONLY}
        lines = ["# capture/notes_accept.py mac; Excel for Mac 16.115"]
        target = folder / "notes_accept_mac.tsv"
    for name, path in files.items():
        if not path.exists():  # a case Excel refused, which saved nothing
            lines.append(f"{name}\trefused")
            continue
        lines += [f"{name}\t{line}" for line in notes(path)]
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "job", "mac", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if args.action == "base":
        platform = args.paths[0]
        path = folder / (
            "windows/notes_base.xlsx" if platform == "windows" else "notes_base_mac.xlsx"
        )
        base(platform, path)
        print(path)
    elif args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.paths[0]), job(stamp), [folder / "windows" / "notes_base.xlsx"]))
    elif args.action == "mac":
        mac()
    else:
        print(record(args.paths[0], Path(args.paths[1])))


if __name__ == "__main__":
    main()
