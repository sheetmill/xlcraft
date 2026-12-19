"""What Excel takes a chart's setting for where the file leaves its element out.

    uv run python -m capture.chart_defaults write DIR      # the workbooks
    uv run python -m capture.chart_defaults job DIR FILES  # Windows job: open each, and save
    uv run python -m capture.chart_defaults mac FILES      # drive Excel for Mac
    uv run python -m capture.chart_defaults record PLATFORM RESULTS

The charts of ``chart_openpyxl_base.xlsx`` (without the ``delete`` its script asks of the axes, as
openpyxl writes them otherwise) and of ``chart_xlsxwriter_base.xlsx`` leave the same elements out.
Excel takes them otherwise in the two, by what the workbook says wrote it: ``cases`` are
XlsxWriter's file with every pair of a ``fileVersion`` (``EDITED``, by its ``lastEdited``) and a
``docProps/app.xml`` (``APPS``, by ``Application`` and ``AppVersion``; or no such part), and each
file as written (``as_written``), with the other's chart parts (``other_charts``), and with its
pie chart, of one series, without a title (``untitled``).
``record`` writes what Excel's copy says of each chart: ``delete`` by axis, whether it has a title,
and each other setting the files leave out. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path

from capture import chart_writers

EXCEL, OTHER = "Microsoft Excel", "Other"
# what the workbook part says last edited it, and its build; none
EDITED = {"none": None, "4": 4505, "5": 9303, "7": 28526}
# the part's Application and AppVersion; none
APPS: dict[str, tuple[str, str] | None] = {
    "none": None, "excel_12": (EXCEL, "12.0000"), "excel_3": (EXCEL, "3.1"),
    "excel_14": (EXCEL, "14.0300"), "excel_16": (EXCEL, "16.0300"), "excel": (EXCEL, ""),
    "other_12": (OTHER, "12.0000"), "other_16": (OTHER, "16.0300"),
}  # fmt: skip
FLAGS = ("autoTitleDeleted", "varyColors", "smooth", "roundedCorners", "overlay",
         "noMultiLvlLbl", "invertIfNegative")  # fmt: skip
_APP, _BOOK, _PIE = "docProps/app.xml", "xl/workbook.xml", "xl/charts/chart4.xml"
_FILE_VERSION = '<fileVersion appName="xl" lastEdited="%d" lowestEdited="%d" rupBuild="%d"/>'
Parts = dict[str, bytes]


def _of(writer: str) -> Parts:
    from capture.excel import ROOT

    path = ROOT / "tests" / "captures" / chart_writers.base_name(writer)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    if writer == "openpyxl":
        for name, data in parts.items():
            if name.startswith("xl/charts/chart"):
                parts[name] = data.replace(b'<delete val="0" />', b"")
    return parts


def _app(parts: Parts, application: str, version: str) -> Parts:
    """The parts with what ``docProps/app.xml`` says wrote the file (``version`` empty: none)."""
    app = parts[_APP]
    for tag, value in (("Application", application), ("AppVersion", version)):
        new = f"<{tag}>{value}</{tag}>".encode() if value else b""
        app, count = re.subn(rf"<{tag}>[^<]*</{tag}>".encode(), new, app)
        assert count == 1, tag
    return {**parts, _APP: app}


def _without_app(parts: Parts) -> Parts:
    out = {n: d for n, d in parts.items() if n != _APP}
    for name, pattern in (
        ("[Content_Types].xml", rb'<Override [^>]*PartName="/docProps/app\.xml"[^>]*>'),
        ("_rels/.rels", rb'<Relationship [^>]*Target="/?docProps/app\.xml"[^>]*>'),
    ):
        out[name], count = re.subn(pattern, b"", out[name])
        assert count == 1, name
    return out


def _edited(parts: Parts, last: int | None, build: int = 0) -> Parts:
    """The parts with the ``fileVersion`` the workbook part holds (``None``: without one)."""
    book = re.sub(rb"<fileVersion [^>]*>", b"", parts[_BOOK])
    if last is not None:
        tag = (_FILE_VERSION % (last, last, build)).encode()
        book, count = re.subn(rb"(<workbook [^>]*>)", rb"\g<1>" + tag, book)
        assert count == 1
    return {**parts, _BOOK: book}


def _untitled(parts: Parts) -> Parts:
    pie, count = re.subn(rb"<(c:)?title>.*?</(c:)?title>", b"", parts[_PIE], count=1, flags=re.S)
    assert count == 1
    return {**parts, _PIE: pie}


def cases() -> dict[str, Parts]:
    held = {writer: _of(writer) for writer in chart_writers.WRITERS}
    out: dict[str, Parts] = {}
    for writer, parts in held.items():
        (other,) = (p for w, p in held.items() if w != writer)
        charts = {n: d for n, d in other.items() if n.startswith("xl/charts/chart")}
        out[f"{writer}-as_written"] = parts
        out[f"{writer}-other_charts"] = {**parts, **charts}
        out[f"{writer}-untitled"] = _untitled(parts)
    for edited, build in EDITED.items():
        for app, says in APPS.items():
            made = _edited(held["xlsxwriter"], None if build is None else int(edited), build or 0)
            out[f"edited_{edited}-app_{app}"] = (
                _without_app(made) if says is None else _app(made, *says)
            )
    return out


def write(folder: Path) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    for name, parts in cases().items():
        with zipfile.ZipFile(folder / f"{name}.xlsx", "w", zipfile.ZIP_DEFLATED) as z:
            for part, data in parts.items():
                z.writestr(zipfile.ZipInfo(part, (1980, 1, 1, 0, 0, 0)), data)


def _values(name: str, text: str) -> str:
    return ",".join(sorted(set(re.findall(rf'<c:{name} val="(\d)"', text))))


def read(path: Path) -> list[str]:
    """A row for each chart of a workbook: its part, ``delete`` by axis, and the settings."""
    out = []
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n)]
        for name in sorted(names):
            text = z.read(name).decode()
            kinds = re.findall(r"<c:(\w+Chart)>", text)
            axes = re.findall(r"<c:((?:cat|val|date)Ax)>(.*?)</c:\1>", text, re.S)
            deleted = [f"{k}={_values('delete', t)}" for k, t in axes]
            chart = text[text.index("<c:chart>") : text.index("<c:plotArea>")]
            flags = [f"{f}={_values(f, text)}" for f in FLAGS]
            title = "title" if "<c:title>" in chart else "no title"
            out.append("\t".join([
                name.rpartition("/")[2], "+".join(kinds), " ".join(deleted), title,
                " ".join(f for f in flags if not f.endswith("=")),
            ]))  # fmt: skip
    return out


def record(platform: str, results: Path) -> Path:
    from capture.excel import ROOT, mac_head

    windows = platform == "windows"
    if windows:
        held = json.loads((results / "result.json").read_text(encoding="utf-8"))
        head = (
            f"# capture/chart_defaults.py job {held['job_id']} (manifest_sha256 "
            f"{held['manifest_sha256']}); Excel {held['environment']['excel']['build']}"
        )
    else:
        head = mac_head("chart_defaults.py mac", results, "chart_writers")
    lines = [head, "case\tchart\tgroups\tdelete by axis\ttitle\tother settings"]
    for name in cases():
        saved = results / (f"artifacts/{name}.xlsx" if windows else f"writers-{name}.xlsx")
        lines += [f"{name}\t{row}" for row in read(saved)]
    target = ROOT / "tests" / "captures" / ("windows" if windows else "")
    target /= "chart_defaults.tsv" if windows else "chart_defaults_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=(__doc__ or "").splitlines()[0])
    parser.add_argument("action", choices=["write", "job", "mac", "record"])
    parser.add_argument("paths", nargs="+", type=Path)
    args = parser.parse_args()
    if args.action == "write":
        write(args.paths[0])
    elif args.action == "mac":
        chart_writers.mac(args.paths[0])
    elif args.action == "record":
        print(record(str(args.paths[0]), args.paths[1]))
    else:
        from capture.accept import write_job

        files = sorted(args.paths[1].glob("*.xlsx"))
        made = chart_writers.job(dt.datetime.now().strftime("%Y%m%d-%H%M%S"), args.paths[1])
        made["job_id"] = made["job_id"].replace("chart-writers", "chart-defaults")
        made["purpose"] = "xlcraft charts: settings a file leaves out, as Excel reads them"
        print(write_job(args.paths[0], made, files))


if __name__ == "__main__":
    main()
