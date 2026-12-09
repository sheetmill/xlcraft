"""xlio's pivot refresh captures, copied for xlcraft's end-to-end checks: ``pivot_import``.

    uv run python -m capture.pivot_import extract XLIO   # tests/captures/xlio/ from ../xlio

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
``tests/captures/xlio/``. :func:`records` and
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
    parser.add_argument("action", choices=["extract"])
    parser.add_argument("xlio", help="an xlio checkout")
    args = parser.parse_args()
    for path in extract(Path(args.xlio)):
        print(path)


if __name__ == "__main__":
    main()
