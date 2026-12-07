"""Structural edits on a sheet with notes and threaded comments, on both platforms.

    uv run python -m capture.structure_notes job DIR           # Windows job
    uv run python -m capture.structure_notes mac               # drive Excel for Mac
    uv run python -m capture.structure_notes record PLATFORM RESULTS
    uv run python -m capture.structure_notes scrub SAVED OUT  # names removed, for committing

On Windows each sequence opens ``structure_accept``'s base, adds the notes (``NOTES``) and
threaded comments (``THREADS``) with the job format's ``add_note`` and ``add_threaded_comment``,
saves that as the sequence's base, makes the sequence's edits and saves again. Excel's
AppleScript adds no threaded comment, so the Mac edits the base Windows saved
(``structure_notes_base.xlsx``, committed): Excel for Mac moving notes and threads it did not
make. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

from capture.structure_accept import Step

NOTES = [("C2", "note on C2"), ("C5", "note on C5"), ("E8", "note on E8")]
THREADS = [("B9", "thread on B9"), ("D3", "thread on D3")]
SEQUENCES: dict[str, list[Step]] = {
    "rows_insert": [("insert", "Data!2:3", None)],
    "rows_delete": [("delete", "Data!5:5", None), ("delete", "Data!8:8", None)],
    "columns": [("insert", "Data!B:B", None), ("delete", "Data!E:E", None)],
    "cells_down": [("insert", "Data!C1:C2", "down")],
    "cells_left": [("delete", "Data!A9:A9", "left")],
}


def job(stamp: str) -> dict[str, Any]:
    from capture.structure_accept import _job_step

    adds = [{"op": "add_note", "range": f"Data!{c}", "text": t} for c, t in NOTES]
    adds += [{"op": "add_threaded_comment", "range": f"Data!{c}", "text": t} for c, t in THREADS]
    books = [
        {"file": "structure_base.xlsx", "steps": [
            {"op": "open"}, *adds, {"op": "save_as", "name": f"{name}_base.xlsx", "format": "xlsx"},
            *map(_job_step, steps), {"op": "save_as", "name": f"{name}.xlsx", "format": "xlsx"},
            {"op": "close", "save": False}]}
        for name, steps in SEQUENCES.items()
    ]  # fmt: skip
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-structure-notes",
        "package": "xlcraft",
        "purpose": "xlcraft structural edits with notes and threaded comments",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def mac() -> None:
    import shutil

    from capture.excel import BUILD, CONTAINER, ROOT
    from capture.keys_probe import osascript
    from capture.structure_accept import _mac_lines

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = ROOT / "tests" / "captures" / "windows" / "structure_notes_base.xlsx"
    log = []
    for name, steps in SEQUENCES.items():
        path = CONTAINER / f"notes_{name}_mac.xlsx"
        shutil.copy(source, path)
        lines = [
            "activate",
            "set display alerts to false",
            f'open workbook workbook file name "{path}" update links do not update links',
        ]
        for step in steps:
            lines += _mac_lines(step)
        lines += ["save active workbook", "close active workbook saving no",
                  "set display alerts to true"]  # fmt: skip
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log.append(f"{name}: {r.returncode} {r.stderr.strip()[:200]}")
        shutil.copy(path, BUILD / path.name)
    (BUILD / "structure_notes_mac_log.txt").write_text("\n".join(log) + "\n", encoding="utf-8")
    print("\n".join(log))


def scrubbed(source: Path, target: Path) -> None:
    """``source`` without the names Excel wrote: enter_accept's scrub, then note authors and
    threaded comments' persons written as ``Author``, with no account."""
    from capture.enter_accept import scrubbed as plain

    plain(source, target)
    with zipfile.ZipFile(target) as z:
        parts = [(info, z.read(info)) for info in z.infolist()]
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in parts:
            if re.fullmatch(r"xl/comments\d+\.xml", info.filename):
                data = re.sub(rb"<author>(?!tc=)[^<]*</author>", b"<author>Author</author>", data)
            elif info.filename.startswith("xl/persons/"):
                data = re.sub(rb' displayName="[^"]*"', b' displayName="Author"', data)
                data = re.sub(rb' userId="[^"]*"', b' userId="Author"', data)
                data = re.sub(rb' providerId="[^"]*"', b' providerId="None"', data)
            z.writestr(info, data)


def notes(path: Path) -> list[str]:
    """The notes, their boxes' anchors and the threaded comments, with the sheet's records."""
    from capture.structure_accept import records

    out = [line for line in records(path) if not line.startswith("titles")]
    with zipfile.ZipFile(path) as z:
        for name in sorted(z.namelist()):
            text = z.read(name).decode("utf-8", "replace")
            if re.fullmatch(r"xl/comments\d+\.xml", name):
                for ref, body in re.findall(
                    r'<comment ref="([^"]+)"[^>]*>(.*?)</comment>', text, re.S
                ):
                    out.append(f"note {ref} {re.sub(r'<[^>]+>', '', body)[-12:]}")
            elif name.endswith(".vml"):
                anchors = re.findall(r"<x:Anchor>\s*([^<]*?)\s*</x:Anchor>", text)
                cells = re.findall(r"<x:Row>(\d+)</x:Row>\s*<x:Column>(\d+)</x:Column>", text)
                out += [f"box {r} {c} {a}" for (r, c), a in zip(cells, anchors, strict=False)]
            elif re.fullmatch(r"xl/threadedComments/threadedComment\d*\.xml", name):
                for ref, body in re.findall(
                    r'<threadedComment ref="([^"]+)".*?<text>(.*?)</text>', text, re.S
                ):
                    out.append(f"thread {ref} {body}")
    return sorted(out)


def record(platform: str, results: Path) -> Path:
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        build = result["environment"]["excel"]["build"]
        comment = (f"# capture/structure_notes.py job {result['job_id']} (manifest_sha256 "
                   f"{result['manifest_sha256']}); Excel {build}")  # fmt: skip
        files = {name: results / "artifacts" / f"{name}.xlsx" for name in SEQUENCES}
        target = folder / "windows" / "structure_notes.tsv"
    else:
        comment = "# capture/structure_notes.py mac; Excel for Mac 16.115, on the Windows base"
        files = {name: results / f"notes_{name}_mac.xlsx" for name in SEQUENCES}
        target = folder / "structure_notes_mac.tsv"
    lines = [comment]
    for name, path in files.items():
        lines += [f"{name}\t{line}" for line in notes(path)]
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "mac", "record", "scrub"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    if args.action == "job":
        from capture.accept import write_job
        from capture.excel import ROOT

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        base = ROOT / "tests" / "captures" / "windows" / "structure_base.xlsx"
        print(write_job(Path(args.paths[0]), job(stamp), [base]))
    elif args.action == "mac":
        mac()
    elif args.action == "scrub":
        scrubbed(Path(args.paths[0]), Path(args.paths[1]))
    else:
        print(record(args.paths[0], Path(args.paths[1])))


if __name__ == "__main__":
    main()
