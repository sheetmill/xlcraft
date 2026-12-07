"""Pasted text ending in line breaks, on both platforms; and typed texts with a trailing minus.

    uv run python -m capture.trailing_breaks cases          # list the cases, touching nothing
    uv run python -m capture.trailing_breaks job DIR        # write the Windows job into DIR
    uv run python -m capture.trailing_breaks mac            # drive Excel for Mac;
                                                            # its copy into capture/build/, then
                                                            # trailing_breaks_mac.tsv from it
    uv run python -m capture.trailing_breaks read FILE      # a saved copy's cells, as the TSV
    uv run python -m capture.trailing_breaks record windows RESULTS  # windows/trailing_breaks.tsv
                                                            # from a job's results folder
    uv run python -m capture.trailing_breaks record mac BUILD  # trailing_breaks_mac.tsv from
                                                            # the ``mac`` action's capture/build/

Each case's text is pasted outside edit mode into column B, at the top of a block of 4 rows by 2
columns filled with ``old`` beforehand, so a blank row the paste adds shows as an emptied cell.
On Windows through ``paste_text``; on the Mac the text is put on the clipboard and pasted with
Command+V into the selected cell (System Events). The Windows job also types ``TYPED`` (a trailing
minus) with real keystrokes. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
from pathlib import Path
from typing import Any

CASES = [  # (key, text pasted)
    ("none", "a"),
    ("lf1", "a\n"),
    ("lf2", "a\n\n"),
    ("crlf1", "a\r\n"),
    ("crlf2", "a\r\n\r\n"),
    ("cr1", "a\r"),
    ("tab_lf1", "a\tb\n"),
    ("two_lf1", "a\nb\n"),
]
TYPED = [("E1", "5-"), ("E2", "-5-"), ("E3", "1,234-"), ("E4", "+5-")]
BLOCK = 4  # rows filled with "old" from each case's cell, in columns B and C
STEP = 6  # rows from one case to the next


def cell_of(index: int) -> int:
    """The row of case ``index``'s cell in column B."""
    return 1 + STEP * index


def job(stamp: str) -> dict[str, Any]:
    from capture.typing_jobs import key_items

    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    for i, _ in enumerate(CASES):
        row = cell_of(i)
        steps.append({"op": "set_text", "range": f"B{row}", "text": [["old", "old"]] * BLOCK})
    for i, (key, text) in enumerate(CASES):
        steps.append({"op": "paste_text", "id": f"paste_{key}", "range": f"B{cell_of(i)}",
                      "text": text})  # fmt: skip
    for ref, text in TYPED:
        steps.append({"op": "type_keys", "id": f"typed_{ref.lower()}", "range": ref,
                      "text": key_items(text)})  # fmt: skip
    steps.append({"op": "save_as", "name": "trailing_breaks.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-trailing-breaks",
        "package": "xlcraft",
        "purpose": "xlcraft paste: text ending in line breaks; typed trailing minus",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def _as_applescript(text: str) -> str:
    """``text`` as an AppleScript expression, its control characters by id."""
    parts, run = [], ""
    for ch in text:
        if ch in "\r\n\t":
            if run:
                parts.append('"' + run.replace("\\", "\\\\").replace('"', '\\"') + '"')
                run = ""
            parts.append(f"(character id {ord(ch)})")
        else:
            run += ch
    if run:
        parts.append('"' + run.replace("\\", "\\\\").replace('"', '\\"') + '"')
    return " & ".join(parts) or '""'


def read(path: Path) -> list[str]:
    """Each case's block, as rows of ``B|C`` values; then the typed cells."""
    import xlio

    with xlio.open(path) as book:
        cells = {(c.row, c.column): c for c in book.sheet(0).cells()}
    out = ["case\ttext\tblock (rows of B|C)"]
    for i, (key, text) in enumerate(CASES):
        rows = []
        for r in range(cell_of(i), cell_of(i) + BLOCK):
            pair = []
            for col in (2, 3):
                c = cells.get((r, col))
                pair.append("" if c is None or c.value is None else str(c.value))
            rows.append("|".join(pair))
        out.append(f"{key}\t{json.dumps(text)}\t{' / '.join(rows)}")
    for ref, text in TYPED:
        c = cells.get((int(ref[1:]), 5))
        shown = "" if c is None else f"{c.type} {c.value!r} {c.formula.text if c.formula else ''}"
        out.append(f"typed {ref}\t{json.dumps(text)}\t{shown}")
    return out


def record(platform: str, results: Path) -> Path:
    """The TSV, header included, from saved results: a Windows job's folder (``result.json``,
    ``artifacts/``) or the Mac's ``capture/build/`` (the copy and the run's header line)."""
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        environment = result["environment"]
        lines = [f"# capture/trailing_breaks.py read; job {result['job_id']}; Excel "
                 f"{environment['excel']['build']}, {environment['locale']['name']}"]  # fmt: skip
        lines += read(results / "artifacts" / "trailing_breaks.xlsx")
        target = folder / "windows" / "trailing_breaks.tsv"
    else:
        lines = [(results / "trailing_breaks_mac_header.txt").read_text(encoding="utf-8").strip()]
        lines += [
            line
            for line in read(results / "trailing_breaks_mac.xlsx")
            if not line.startswith("typed")
        ]
        target = folder / "trailing_breaks_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> Path:
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import frontmost, osascript, screen_locked

    CONTAINER.mkdir(parents=True, exist_ok=True)
    copy = CONTAINER / "trailing_breaks_mac.xlsx"
    copy.unlink(missing_ok=True)
    setup = ['tell application "Microsoft Excel"', "activate", "make new workbook", "delay 1"]
    for i, _ in enumerate(CASES):
        row = cell_of(i)
        setup.append(f'set value of range "B{row}:C{row + BLOCK - 1}" of active sheet to '
                     + "{" + ", ".join(['{"old", "old"}'] * BLOCK) + "}")  # fmt: skip
    setup.append("end tell")
    made = osascript("\n".join(setup))
    if made.returncode:
        raise SystemExit(made.stderr.strip())
    try:
        for i, (key, text) in enumerate(CASES):
            if screen_locked():
                raise SystemExit("the screen is locked")
            osascript(
                f'tell application "Microsoft Excel"\nactivate\nselect range "B{cell_of(i)}" of '
                f"active sheet\nend tell\nset the clipboard to {_as_applescript(text)}\ndelay 0.3"
            )
            if frontmost() != "Microsoft Excel":
                raise SystemExit(f"{key}: Excel is not frontmost")
            pasted = osascript(
                'tell application "System Events" to keystroke "v" using command down\ndelay 0.8'
            )
            if pasted.returncode:
                raise SystemExit(f"{key}: {pasted.stderr.strip()}")
        osascript(
            'tell application "Microsoft Excel"\nset display alerts to false\n'
            f'save workbook as active workbook filename "{copy}" '
            "file format workbook normal file format\nset display alerts to true\nend tell"
        )
    finally:
        osascript('tell application "Microsoft Excel" to close active workbook saving no')
    BUILD.mkdir(parents=True, exist_ok=True)
    shutil.copy(copy, BUILD / copy.name)
    copy.unlink(missing_ok=True)
    header = f"# capture/trailing_breaks.py mac; Excel {excel_version()}; {dt.date.today()}"
    (BUILD / "trailing_breaks_mac_header.txt").write_text(header + "\n", encoding="utf-8")
    return record("mac", BUILD)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["cases", "job", "mac", "read", "record"])
    parser.add_argument("paths", nargs="*", type=Path)
    args = parser.parse_args()
    if args.action == "cases":
        for key, text in CASES:
            print(key, json.dumps(text), sep="\t")
    elif args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(args.paths[0], job(stamp), []))
    elif args.action == "mac":
        print(mac())
    elif args.action == "record":
        print(record(str(args.paths[0]), args.paths[1]))
    else:
        print("\n".join(read(args.paths[0])))


if __name__ == "__main__":
    main()
