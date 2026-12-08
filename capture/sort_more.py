"""How a sort treats threaded comments and links over several cells: ``sort_more``.

    uv run python -m capture.sort_more job OUT_DIR          # the Windows job's folder
    uv run python -m capture.sort_more record RESULTS       # windows/sort_more.tsv
    uv run python -m capture.sort_more mac                  # Excel for Mac: drives it
    uv run python -m capture.sort_more mac-record BUILD     # sort_more_mac.tsv

Excel is driven only by the job and the ``mac`` action. ``sort_moves``' list A1:D6 (Qty 30, 10,
50, 20, 40 in B), built with openpyxl, then given through xlcraft a threaded comment on B3 (and
its placeholder note), and in its sheet XML a link over A4:A5 (two rows that go apart) and one
over C2:D2 (one row, two columns). Sorted by Qty ascending with a header row (the job format's
``sort``; AppleScript's ``sort``). Recorded as saved: each row's cells, the notes', threaded
comments' and links' places.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import sort_moves

LINKS = [("A4:A5", "https://example.com/rows"), ("C2:D2", "https://example.com/columns")]


def base(path: Path) -> None:
    """``sort_moves``' list on one sheet, a threaded comment on B3 and links over several cells."""
    import xlcraft

    plain = path.with_name(path.stem + "_plain.xlsx")
    sort_moves.base(plain)
    with xlcraft.open(plain) as book:
        book.delete_sheet("part")
        sheet = book["whole"]
        sheet.delete_note("B3")
        sheet.add_comment("B3", "thread on b", author="Author")
        book.save(path)
    plain.unlink()
    _links(path)


def _links(path: Path) -> None:
    """The sheet's links replaced by ``LINKS``, each over its range, as the file writes them."""
    with zipfile.ZipFile(path) as src:
        parts = {i: src.read(i) for i in src.infolist()}
    sheet = next(i for i in parts if i.filename == "xl/worksheets/sheet1.xml")
    rels_info = next(
        (i for i in parts if i.filename == "xl/worksheets/_rels/sheet1.xml.rels"), None
    )
    rels = (
        parts[rels_info].decode()
        if rels_info
        else (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships '
            'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
        )
    )
    links = []
    for k, (ref, url) in enumerate(LINKS, start=1):
        rid = f"rIdLink{k}"
        rels = rels.replace(
            "</Relationships>",
            f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/'
            f'2006/relationships/hyperlink" Target="{url}" TargetMode="External"/></Relationships>',
        )
        links.append(f'<hyperlink ref="{ref}" r:id="{rid}"/>')
    xml = parts[sheet].decode()
    xml = re.sub(r"<hyperlinks>.*?</hyperlinks>", "", xml, flags=re.S)
    if 'xmlns:r="' not in xml[:600]:
        xml = xml.replace(
            "<worksheet ",
            '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/'
            'relationships" ',
            1,
        )
    anchor = re.search(r"<(printOptions|pageMargins)\b", xml)
    assert anchor is not None
    xml = (
        xml[: anchor.start()]
        + "<hyperlinks>"
        + "".join(links)
        + "</hyperlinks>"
        + xml[anchor.start() :]
    )
    parts[sheet] = xml.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as dst:
        for info, body in parts.items():
            dst.writestr(info, rels.encode() if info is rels_info else body)
        if rels_info is None:
            dst.writestr("xl/worksheets/_rels/sheet1.xml.rels", rels)


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-sort-more"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    base(out / "files" / "sort_more.xlsx")
    steps: list[dict[str, Any]] = [
        {"op": "open"},
        {
            "op": "sort",
            "id": "whole",
            "range": "whole!A1:D6",
            "keys": [{"key": "B1", "order": "ascending"}],
            "header": "yes",
        },
        {"op": "save_as", "name": "sort_more.win.xlsx", "format": "xlsx"},
        {"op": "close", "save": False},
    ]
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft sort: threaded comments and links over several cells in sorted rows",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"file": "sort_more.xlsx", "steps": steps}],
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def places(path: Path) -> list[str]:
    """The rows' cells, and the notes', threaded comments' and links' places."""
    import xlio

    lines = []
    with xlio.open(path) as book:
        sheet = book.sheet("whole")
        cells = {(c.row, c.column): c for c in sheet.cells()}
        for r in range(2, 7):
            row = [str(cells[r, c].value) if (r, c) in cells else "" for c in range(1, 5)]
            lines.append(f"row{r}\t" + "\t".join(row))
        notes = ",".join(sorted(n.ref for n in sheet.comments)) or "-"
        threads = ",".join(sorted(t.ref for t in sheet.threaded_comments)) or "-"
        links = ",".join(sorted(f"{h.ref}>{h.target}" for h in sheet.hyperlinks)) or "-"
    return [*lines, f"notes\t{notes}", f"threads\t{threads}", f"links\t{links}"]


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    status = next(s for s in result["workbooks"][0]["steps"] if s.get("id") == "whole")
    lines = [
        f"# capture/sort_more.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}",
        f"status\t{status.get('status')}",
    ]
    lines += places(results / "artifacts" / "sort_more.win.xlsx")
    target = ROOT / "tests" / "captures" / "windows" / "sort_more.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Sort the list in Excel for Mac through AppleScript; the copy into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    src, dst = CONTAINER / "sort_more.xlsx", CONTAINER / "sort_more.mac.xlsx"
    src.unlink(missing_ok=True)
    dst.unlink(missing_ok=True)
    base(src)
    book = f'workbook "{src.name}"'
    ws = f'worksheet "whole" of {book}'
    script = [
        "activate",
        "set display alerts to false",
        f'open workbook workbook file name "{src}" update links do not update links',
        f'sort range "A1:D6" of {ws} key1 (range "B1" of {ws}) order1 sort ascending '
        "header header yes",
        f'save workbook as {book} filename "{dst}" file format workbook normal file format',
        f'close workbook "{dst.name}" saving no',
        "set display alerts to true",
    ]
    r = osascript('tell application "Microsoft Excel"\n' + "\n".join(script) + "\nend tell")
    if dst.exists():
        shutil.copy(dst, BUILD / dst.name)
    log = {"excel": excel_version(), "sort": f"{r.returncode} {r.stderr.strip()[:160]}".strip()}
    (BUILD / "sort_more_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(log["sort"] or "ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "sort_more_mac.json").read_text(encoding="utf-8"))
    ok = "ok" if log["sort"].startswith("0") else "error " + log["sort"]
    lines = [
        f"# capture/sort_more.py mac; Excel for Mac {log['excel']}, AppleScript's sort",
        f"status\t{ok}",
    ]
    lines += places(build / "sort_more.mac.xlsx")
    target = ROOT / "tests" / "captures" / "sort_more_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record", "mac", "mac-record"])
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "job":
        print(job(Path(args.path), dt.datetime.now().strftime("%Y%m%d-%H%M%S")))
    elif args.action == "record":
        print(record(Path(args.path)))
    elif args.action == "mac":
        mac()
    else:
        print(mac_record(Path(args.path)))


if __name__ == "__main__":
    main()
