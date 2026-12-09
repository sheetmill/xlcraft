"""xlio's pivot refresh captures, copied for xlcraft's end-to-end checks: ``pivot_import``.

    uv run python -m capture.pivot_import extract XLIO   # tests/captures/xlio/ from ../xlio
    git -C ../xlio archive main | tar -x -C XLIO
    uv run python -m capture.pivot_import tabular XLIO   # the tabular bases, built in XLIO

Nothing is driven here. xlio's captures ``pivot_refresh`` and ``pivot_spill`` (Excel for Windows by
a job, Excel for Mac by AppleScript) keep each case's workbook before the refresh, Excel's
workbook after it (Windows), and both platforms' recordings: the pivot cache definition, its
records, the pivot table part and each cell of sheet ``Pivot``. Its capture ``pivot_widths``
records the columns Excel fits refreshing ``pivot_refresh``'s ``basic`` table with a long text
above it or a narrower source (:data:`WIDTHS_LONG`, :data:`WIDTHS_NARROW`); its capture
``pivot_fit`` the columns Excel fits refreshing that table with longer labels (:data:`FIT_LONG`)
after one change to its definition (:data:`FIT_CHANGES`: another style, headers off; its tabular
case is left out), and building it on them (Windows). ``extract`` copies them byte for byte from
an xlio checkout (its ``tests/files/pivot_refresh``, ``tests/files/pivot_spill``,
``tests/captures/pivot_*.tsv`` and ``tests/captures/windows/pivot_*.tsv``) into
``tests/captures/xlio/``. ``tabular`` imports xlio's captures ``pivot_tabular`` and
``pivot_tabular_formats`` (tables in tabular form, the latter with dates and numbers on the
rows): xlio builds their bases at test time, so it runs xlio's own ``_base`` for every case in
xlio's own environment (``uv run --locked`` in XLIO, an archive of xlio's main), writes each base
with its times fixed and revision ids numbered, without the document's names, into
``tests/captures/xlio/files/<suite>/<case>.xlsx`` with the range each case copies from ``Next``
(``<case>.ref``), and copies both platforms' recordings and the Windows jobs byte for byte.
:func:`records` and
:func:`widths_records` are xlio's record steps (``capture/pivot_refresh.py`` and
``capture/pivot_widths.py``, ``records``), so a workbook xlcraft refreshes is read the way
Excel's were.
"""

from __future__ import annotations

import argparse
import io
import itertools
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

TARGET = Path(__file__).resolve().parents[1] / "tests" / "captures" / "xlio"
_REFRESHED_BY = re.compile(rb'(\brefreshedBy=")[^"]*(")')


# xlio's capture pivot_widths (capture/pivot_widths.py): a long text put above the table, and the
# refresh's source narrowed to one product (``basic``'s rows with every Product Apple)
WIDTHS_LONG = "a text far wider than any of the pivot table's own cells"
WIDTHS_NARROW = [
    ["Region", "Product", "Amount", "Units"],
    *[[region, "Apple", amount, units] for region, amount, units in (
        ("East", 10, 1), ("East", 20, 2), ("West", 30, 3), ("West", 40, 4), ("North", 50, 5),
        ("North", 60, 6), ("East", 70, 7), ("West", 80, 8))],
]  # fmt: skip


# xlio's capture pivot_fit (capture/pivot_fit.py): pivot_refresh's BASIC_AFTER with longer labels,
# and each refresh case's change to the table's pivotTableStyleInfo
FIT_LONG = [
    ["Region", "Product", "Amount", "Units"],
    ["Eastern seaboard region", "Apple (Granny Smith)", 11, 1],
    ["Eastern seaboard region", "Banana", 20, 2],
    ["Western mountain region", "Apple (Granny Smith)", 30, 3],
    ["Western mountain region", "Avocado", 40, 4],
    ["South", "Banana", 50, 5],
    ["South", "Cherry, sour", 60, 6],
    ["Eastern seaboard region", "Cherry, sour", 70, 7],
    ["Western mountain region", "Banana", 80, 8],
]
FIT_CHANGES: dict[str, dict[str, str]] = {
    "long": {},
    "medium9": {"name": "PivotStyleMedium9"},
    "dark2": {"name": "PivotStyleDark2"},
    "light1": {"name": "PivotStyleLight1"},
    "headers_off": {"showRowHeaders": "0", "showColHeaders": "0"},
}


def fit_base(data: bytes, case: str) -> bytes:
    """``data``, a package, its pivot table's style info changed as ``pivot_fit``'s ``case``."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                for attr, value in FIT_CHANGES[case].items():
                    pattern = rb"(<pivotTableStyleInfo\b[^>]*?\s" + attr.encode() + rb')="[^"]*"'
                    part, n = re.subn(pattern, rb'\1="' + value.encode() + b'"', part)
                    assert n == 1
            dst.writestr(info, part, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def widths_records(data: bytes) -> list[list[str]]:
    """Sheet ``Pivot``'s columns and the pivot table's location (xlio's ``pivot_widths``)."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        book = z.read("xl/workbook.xml").decode()
        rels = z.read("xl/_rels/workbook.xml.rels").decode()
        rid = re.search(r'<sheet name="Pivot"[^>]*r:id="([^"]+)"', book)
        assert rid is not None
        target = re.search(rf'<Relationship\b[^>]*Id="{rid[1]}"[^>]*>', rels)
        assert target is not None
        name = re.search(r'Target="([^"]+)"', target[0])
        assert name is not None
        sheet = z.read("xl/" + name[1].removeprefix("/xl/")).decode()
        tables = [n for n in z.namelist() if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)]
        location = re.search(r"<location\b[^>]*>", z.read(tables[0]).decode()) if tables else None
    out = [["location", "", location[0] if location else "none"]]
    out += [["col", m[1], m[0]] for m in re.finditer(r'<col min="(\d+)"[^>]*/>', sheet)]
    return out


def extract(xlio: Path) -> list[Path]:
    """Copy xlio's pivot refresh files and recordings into ``tests/captures/xlio``."""
    made = []
    (TARGET / "windows").mkdir(parents=True, exist_ok=True)
    for sub, suite in itertools.product(("", "windows"), ("pivot_widths", "pivot_fit")):
        source = xlio / "tests" / "captures" / sub / f"{suite}.tsv"
        made.append(Path(shutil.copyfile(source, TARGET / sub / f"{suite}.tsv")))
    for suite in ("pivot_refresh", "pivot_spill"):
        files = TARGET / "files" / suite
        files.mkdir(parents=True, exist_ok=True)
        for path in sorted((xlio / "tests" / "files" / suite).glob("*.xlsx")):
            made.append(Path(shutil.copyfile(path, files / path.name)))
        (TARGET / "windows").mkdir(parents=True, exist_ok=True)
        for sub in ("", "windows"):
            source = xlio / "tests" / "captures" / sub / f"{suite}.tsv"
            made.append(Path(shutil.copyfile(source, TARGET / sub / f"{suite}.tsv")))
    return made


TABULAR = ("pivot_tabular", "pivot_tabular_formats")
_TABULAR_BUILD = """
import sys
from pathlib import Path
from capture import pivot_tabular, pivot_tabular_formats
out = Path(sys.argv[1])
for suite, refs in ((pivot_tabular, pivot_tabular._ref),
                    (pivot_tabular_formats, lambda case: pivot_tabular_formats.REF)):
    folder = out / suite.SUITE
    folder.mkdir(parents=True, exist_ok=True)
    for case in suite.CASES:
        (folder / f"{case}.xlsx").write_bytes(suite._base(case))
        (folder / f"{case}.ref").write_text(refs(case) + "\\n")
"""


_UID = re.compile(rb'(\bxr\d*:uid=")\{[0-9A-F-]{36}\}(")')


def _steady(data: bytes) -> bytes:
    """``data``, a package, with its revision ids numbered in order of first use and its times
    fixed, its parts' in the archive too (``copies_import``'s ids, apart from an extension's
    own ``uri``)."""
    from capture.copies_import import _TIMES

    with zipfile.ZipFile(io.BytesIO(data)) as src:
        infos = src.infolist()
        bodies = {i.filename: src.read(i) for i in infos}
    count = itertools.count(1)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as dst:
        for info in infos:
            body = _UID.sub(lambda m: m[1] + b"{00000000-0000-4000-8000-%012d}" % next(count)
                            + m[2], bodies[info.filename])  # fmt: skip
            for pattern, fixed in _TIMES:
                body = pattern.sub(fixed, body)
            info.date_time = (1980, 1, 1, 0, 0, 0)  # the parts xlio adds carry the clock's
            dst.writestr(info, body)
    return out.getvalue()


def _unnamed(data: bytes) -> bytes:
    """``data``, a package, without the document's creator and last author; its caches keep
    ``refreshedBy="user"``, the placeholder xlio's builder writes, which Excel's recordings hold
    as the capture's machine did."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == "docProps/core.xml":
                body = re.sub(rb"<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>", b"", body)
                body = re.sub(rb"<dc:creator>[^<]*</dc:creator>", b"", body)
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def tabular(xlio: Path) -> list[Path]:
    """Build the tabular captures' bases in xlio's own tree and copy their recordings."""

    made = []
    with tempfile.TemporaryDirectory() as scratch:
        subprocess.run(["uv", "run", "-q", "--locked", "python", "-c", _TABULAR_BUILD, scratch],
                       cwd=xlio, check=True)  # fmt: skip
        for suite in TABULAR:
            target = TARGET / "files" / suite
            target.mkdir(parents=True, exist_ok=True)
            for built in sorted((Path(scratch) / suite).glob("*.xlsx")):
                (target / built.name).write_bytes(_unnamed(_steady(built.read_bytes())))
                ref = built.with_suffix(".ref")
                made += [target / built.name, Path(shutil.copyfile(ref, target / ref.name))]
    for suite in TABULAR:
        for name in (f"{suite}.tsv", f"windows/{suite}.tsv", f"windows/{suite}.job.json"):
            made.append(Path(shutil.copyfile(xlio / "tests" / "captures" / name, TARGET / name)))
    return made


def _one_line(text: str) -> str:
    return text.replace("\r", "\\r").replace("\n", "\\n").replace("\t", "\\t")


def anonymous(data: bytes) -> bytes:
    """``data``, a package, with every pivot cache's ``refreshedBy`` set to ``user``."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename.startswith("xl/pivotCache/pivotCacheDefinition"):
                body = _REFRESHED_BY.sub(rb"\1user\2", body)
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def _xf(data: bytes, index: int) -> str:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
    block = re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", styles, re.S)
    if block is None:
        return ""
    xfs = re.findall(r"<xf\b[^>]*/>|<xf\b[^>]*>.*?</xf>", block[1], re.S)
    return xfs[index] if index < len(xfs) else ""


def records(data: bytes) -> list[list[str]]:
    """The cache definition, its records, the pivot table part and sheet ``Pivot``'s cells."""
    import xlio

    out = []
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        for name in sorted(z.namelist()):
            if name.startswith(("xl/pivotCache/", "xl/pivotTables/pivotTable")) and not (
                name.endswith(".rels")
            ):
                text = z.read(name).decode()
                text = re.sub(r'\brefreshedDate="[^"]*"', 'refreshedDate="*"', text)
                out.append(["part", re.sub(r"\d+\.xml$", ".xml", name), _one_line(text)])
    with xlio.open(io.BytesIO(data)) as book:
        styles = book.styles
        for cell in book["Pivot"].cells():
            xf = styles.cell_formats[cell.style] if cell.style < len(styles.cell_formats) else None
            form = "" if xf is None else f"{xf.number_format_id}:{xf.number_format or ''}"
            xml = _xf(data, cell.style)
            value = f"{cell.value!r}\t{cell.type}\t{form}\t{xml}"
            out.append(["cell", f"{cell.column},{cell.row}", value])
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["extract", "tabular"])
    parser.add_argument("xlio", help="an xlio checkout (tabular: an archive of its main)")
    args = parser.parse_args()
    run = extract if args.action == "extract" else tabular
    for path in run(Path(args.xlio)):
        print(path)


if __name__ == "__main__":
    main()
