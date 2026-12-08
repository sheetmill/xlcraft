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
jobs byte for byte into ``tests/captures/xlio/``. :data:`COPIES`, :data:`NOTE_COPY` and
:func:`records` are xlio's cases and record step (``capture/copies.py``, ``COPIES``,
``TWICE_AT`` and ``records``; ``capture/note_copy.py``, ``CASES`` and ``AREA``), so a workbook
xlcraft copies in is read the way Excel's were.

A base made twice differs only in what its builders draw at random or from the clock: the
thread's and notes' ids, the thread's time and the file's times. ``build`` writes those fixed
(:func:`steady`), so the same XlsxWriter and xlio write the same bytes; the recordings compare
ids by their pattern, not their value. The (empty) names are taken out as from every committed
workbook (``capture.enter_accept.scrubbed``).
"""

from __future__ import annotations

import argparse
import io
import posixpath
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
# xlio's capture copies: copy -> (source range on Data, destination: a top-left cell, on Data
# unless the sheet is named); "table twice" pastes again at TWICE_AT
COPIES: dict[str, tuple[str, str]] = {
    "table same": ("A1:C6", "A13"),
    "table other": ("A1:C6", "Other!B2"),
    "table part": ("A2:C3", "A20"),
    "table twice": ("A1:C6", "A13"),
    "notes same": ("E1:E5", "K1"),
    "notes other": ("E1:E5", "Other!B2"),
    "drawings same": ("E7:I11", "E20"),
    "drawings other": ("E7:I11", "Other!B2"),
    "drawing part": ("E8:E9", "E30"),
    "everything": ("A1:I11", "Other!A1"),
}
TWICE_AT = "E13"
# xlio's capture note_copy: B1:B20 of Data copied to each destination
NOTE_COPY = {"same": "Data!E3", "other": "Other!C5"}
NOTE_COPY_AREA = "B1:B20"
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


def _one_line(text: str) -> str:
    return text.replace("\r", "\\r").replace("\n", "\\n").replace("\t", "\\t")


def _sheets(z: zipfile.ZipFile) -> list[tuple[str, str]]:
    """(name, part) of each sheet, in order."""
    book = z.read("xl/workbook.xml").decode()
    rels = z.read("xl/_rels/workbook.xml.rels").decode()
    out = []
    for m in re.finditer(r"<sheet\b[^>]*>", book):
        name = re.search(r'name="([^"]*)"', m[0])
        rid = re.search(r'r:id="([^"]*)"', m[0])
        if name and rid:
            target = _target(rels, rid[1])
            out.append((name[1], posixpath.normpath(posixpath.join("xl", target))))
    return out


def _target(rels: str, rid: str) -> str:
    for m in re.finditer(r"<Relationship\b[^>]*>", rels):
        if re.search(rf'Id="{re.escape(rid)}"', m[0]):
            t = re.search(r'Target="([^"]*)"', m[0])
            return t[1] if t else ""
    return ""


def records(data: bytes) -> list[list[str]]:
    """Each sheet's formulas and parts, the styles' dxfs, names, persons and the package's parts."""
    out: list[list[str]] = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        for sheet_name, part in _sheets(z):
            xml = z.read(part).decode()
            cell = r'<c r="([A-Z]+\d+)"[^>]*?>(?:(?!</c>).)*?<f\b[^>]*?(?:/>|>(.*?)</f>)'
            cells = re.findall(cell, xml, re.S)
            out.append([sheet_name, "formulas",
                        " | ".join(f"{r}={f}" for r, f in cells) or "none"])  # fmt: skip
            for name in ("tableParts", "drawing", "legacyDrawing"):
                m = re.search(rf"<{name}\b.*?</{name}>|<{name}\b[^>]*/>", xml, re.S)
                out.append([sheet_name, name, _one_line(m[0]) if m else "absent"])
            folder, base = posixpath.split(part)
            rels_name = f"{folder}/_rels/{base}.rels"
            rels = z.read(rels_name).decode() if rels_name in names else ""
            for m in re.finditer(r"<Relationship\b[^>]*>", rels):
                kind = re.search(r'Type="[^"]*/([^"/]*)"', m[0])
                target = re.search(r'Target="([^"]*)"', m[0])
                if not (kind and target):
                    continue
                child = posixpath.normpath(posixpath.join(folder, target[1]))
                if child in names and kind[1] in ("table", "comments", "threadedComment",
                                                  "vmlDrawing", "drawing"):  # fmt: skip
                    text = z.read(child).decode("utf-8", "replace")
                    out.append([sheet_name, f"{kind[1]} {child}", _one_line(text)])
                    if kind[1] == "drawing":
                        d_folder, d_base = posixpath.split(child)
                        d_rels = f"{d_folder}/_rels/{d_base}.rels"
                        if d_rels in names:
                            out.append([sheet_name, f"drawing rels {child}",
                                        _one_line(z.read(d_rels).decode())])  # fmt: skip
        persons = next((n for n in names if n.startswith("xl/persons/")), None)
        text = _one_line(z.read(persons).decode()) if persons else "absent"
        out.append(["book", "persons", text])
        book = z.read("xl/workbook.xml").decode()
        m = re.search(r"<definedNames>.*?</definedNames>", book, re.S)
        out.append(["book", "definedNames", _one_line(m[0]) if m else "absent"])
        styles = z.read("xl/styles.xml").decode()
        m = re.search(r"<dxfs\b.*?</dxfs>|<dxfs\b[^>]*/>", styles, re.S)
        out.append(["styles", "dxfs", _one_line(m[0]) if m else "absent"])
        m = re.search(r'<cellXfs count="(\d+)"', styles)
        out.append(["styles", "cellXfs count", m[1] if m else "0"])
    out.append(["package", "parts", " ".join(sorted(names))])
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["build"])
    parser.add_argument("xlio", help="an xlio source tree (an archive of its main)")
    args = parser.parse_args()
    for path in build(Path(args.xlio).resolve()):
        print(path)


if __name__ == "__main__":
    main()
