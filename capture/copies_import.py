"""xlio's copy captures, imported for xlcraft's end-to-end checks: ``copies_import``.

    git -C ../xlio archive main | tar -x -C XLIO
    uv run --locked --with xlsxwriter==3.3.1 python -m capture.copies_import build XLIO

Nothing is driven here. xlio's captures ``copies`` and ``note_copy`` (Excel for Windows by a
job, Excel for Mac by AppleScript) copy ranges holding a table, notes, a threaded comment, a
picture and a text box, and record what Excel wrote: each sheet's formulas, tables, notes,
threads, note boxes and drawings. xlio builds their bases at test time (XlsxWriter's workbook,
then ``xlio.edit``'s notes and thread); ``build`` runs xlio's own ``bases`` for both captures
from XLIO (an xlio source tree), writes ``copies_base.xlsx`` and ``note_copy_base.xlsx`` into
``tests/captures/xlio/files/copies/``, and copies both platforms' recordings and the Windows
jobs byte for byte into ``tests/captures/xlio/``.

A base made twice differs only in what its builders draw at random or from the clock: the
thread's and notes' ids, the thread's time and the file's times. ``build`` writes those fixed
(:func:`steady`), so the same XlsxWriter and xlio write the same bytes; the recordings compare
ids by their pattern, not their value. The (empty) names are taken out as from every committed
workbook (``capture.enter_accept.scrubbed``).
"""

from __future__ import annotations

import argparse
import io
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

from capture.enter_accept import scrubbed

TARGET = Path(__file__).resolve().parents[1] / "tests" / "captures" / "xlio"
FILES = TARGET / "files" / "copies"
SUITES = ("copies", "note_copy")
_GUID = re.compile(rb"\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}")
_TIMES = (
    (re.compile(rb'(\bdT=")[^"]*(")'), rb"\g<1>2026-12-01T12:00:00.00\2"),
    (
        re.compile(rb"(<dcterms:(?:created|modified)\b[^>]*>)[^<]*(<)"),
        rb"\g<1>2026-12-01T12:00:00Z\2",
    ),
)
_BUILD = """
import sys
from pathlib import Path
from capture import copies, note_copy
copies.bases(Path(sys.argv[1]))
note_copy.bases(Path(sys.argv[1]))
"""


def steady(data: bytes) -> bytes:
    """``data``, a package, with its ids numbered in order of first use and its times fixed."""
    with zipfile.ZipFile(io.BytesIO(data)) as src:
        infos = src.infolist()
        bodies = {i.filename: src.read(i) for i in infos}
    ids: dict[bytes, bytes] = {}
    for name in sorted(bodies):
        for guid in _GUID.findall(bodies[name]):
            ids.setdefault(guid, b"{00000000-0000-4000-8000-%012d}" % (len(ids) + 1))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as dst:
        for info in infos:
            body = _GUID.sub(lambda m: ids[m[0]], bodies[info.filename])
            for pattern, fixed in _TIMES:
                body = pattern.sub(fixed, body)
            dst.writestr(info, body)
    return out.getvalue()


def build(xlio: Path) -> list[Path]:
    """Build both bases with xlio's capture modules and copy the recordings and jobs."""
    FILES.mkdir(parents=True, exist_ok=True)
    scratch = FILES / "_built"
    scratch.mkdir(exist_ok=True)
    try:
        # xlio's capture package, imported from its own tree (``-c`` puts the cwd first)
        subprocess.run([sys.executable, "-c", _BUILD, str(scratch.resolve())], cwd=xlio,
                       check=True)  # fmt: skip
        made = []
        for suite in SUITES:
            path = FILES / f"{suite}_base.xlsx"
            steadied = scratch / f"{suite}_steady.xlsx"
            steadied.write_bytes(steady((scratch / f"{suite}_base.xlsx").read_bytes()))
            scrubbed(steadied, path)
            made.append(path)
    finally:
        shutil.rmtree(scratch)
    (TARGET / "windows").mkdir(parents=True, exist_ok=True)
    for suite in SUITES:
        for name in (f"{suite}.tsv", f"windows/{suite}.tsv", f"windows/{suite}.job.json"):
            made.append(Path(shutil.copyfile(xlio / "tests" / "captures" / name, TARGET / name)))
    return made


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["build"])
    parser.add_argument("xlio", help="an xlio source tree (an archive of its main)")
    args = parser.parse_args()
    for path in build(Path(args.xlio).resolve()):
        print(path)


if __name__ == "__main__":
    main()
