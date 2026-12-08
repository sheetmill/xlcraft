"""xlio's pivot refresh captures, copied for xlcraft's end-to-end checks: ``pivot_import``.

    uv run python -m capture.pivot_import extract XLIO   # tests/captures/xlio/ from ../xlio

Nothing is driven here. xlio's captures ``pivot_refresh`` and ``pivot_spill`` (Excel for Windows by
a job, Excel for Mac by AppleScript) keep each case's workbook before the refresh, Excel's
workbook after it (Windows), and both platforms' recordings: the pivot cache definition, its
records, the pivot table part and each cell of sheet ``Pivot``. ``extract`` copies them byte for
byte from an xlio checkout (its ``tests/files/pivot_refresh``, ``tests/files/pivot_spill``,
``tests/captures/pivot_*.tsv`` and ``tests/captures/windows/pivot_*.tsv``) into
``tests/captures/xlio/``. :func:`records` is xlio's record step (``capture/pivot_refresh.py``,
``records``), so a workbook xlcraft refreshes is read the way Excel's were.
"""

from __future__ import annotations

import argparse
import io
import re
import shutil
import zipfile
from pathlib import Path

TARGET = Path(__file__).resolve().parents[1] / "tests" / "captures" / "xlio"
_REFRESHED_BY = re.compile(rb'(\brefreshedBy=")[^"]*(")')


def extract(xlio: Path) -> list[Path]:
    """Copy xlio's pivot refresh files and recordings into ``tests/captures/xlio``."""
    made = []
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
