"""What Replace All makes of wildcards, numbers, dates and prefixed text: ``replace_more``.

    uv run python -m capture.replace_more job OUT_DIR          # the Windows job's folder
    uv run python -m capture.replace_more record RESULTS       # windows/replace_more.tsv
    uv run python -m capture.replace_more mac                  # Excel for Mac: drives it
    uv run python -m capture.replace_more mac-record BUILD     # replace_more_mac.tsv

Excel is driven only by the job and the ``mac`` action. A workbook built with openpyxl, one sheet
per case, each with the same cells in A1:A10: texts for a greedy ``*`` and for ``?``, a text
holding ``*``, the number 1234 under ``#,##0``, a date, TRUE, a quote-prefixed ``x12``, ``Low``,
an unprefixed ``x12`` and the formula ``=A4+2``. Then Replace All through the object model (the
job format's ``replace``, ``Range.Replace`` on A1:A10; AppleScript's ``replace``) with the case's
options. Recorded per cell, as saved: its type, formula, value, number format and quote prefix.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

CELLS: list[tuple[str, Any, str | None]] = [
    ("A1", "aXbYb", None),
    ("A2", "Law Low", None),
    ("A3", "2*3", None),
    ("A4", 1234, "#,##0"),
    ("A5", dt.date(2025, 3, 5), "m/d/yyyy"),
    ("A6", True, None),
    ("A7", "x12", "prefix"),
    ("A8", "Low", None),
    ("A9", "x12", None),
    ("A10", "=A4+2", None),
]
CASES: dict[str, dict[str, Any]] = {
    "greedy": {"what": "a*b", "replacement": "Z", "look_at": "part"},
    "question": {"what": "L?w", "replacement": "Q", "look_at": "part"},
    "tilde": {"what": "~*", "replacement": "+", "look_at": "part"},
    "comma": {"what": ",", "replacement": "", "look_at": "part"},
    "digits": {"what": "23", "replacement": "99", "look_at": "part"},
    "serial": {"what": "457", "replacement": "458", "look_at": "part"},
    "date_text": {"what": "3/", "replacement": "4/", "look_at": "part"},
    "boolean": {"what": "TRUE", "replacement": "FALSE", "look_at": "whole"},
    "prefix": {"what": "x", "replacement": "", "look_at": "part"},
    "emptied": {"what": "Low", "replacement": "", "look_at": "whole"},
    "reference": {"what": "A4", "replacement": "A9", "look_at": "part"},
}


def base(path: Path) -> None:
    """One sheet per case, each with ``CELLS``."""
    from openpyxl import Workbook

    wb = Workbook()
    wb.remove(wb.active)
    for name in CASES:
        ws = wb.create_sheet(name)
        for ref, value, form in CELLS:
            cell = ws[ref]
            cell.value = value
            if isinstance(value, str) and not value.startswith("="):
                cell.data_type = "s"
            if form == "prefix":
                cell.quotePrefix = True
            elif form:
                cell.number_format = form
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-replace-more"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    base(out / "files" / "replace_more.xlsx")
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for name, case in CASES.items():
        steps.append(
            {"op": "replace", "id": name, "range": f"{name}!A1:A10", "match_case": False, **case}
        )
    steps += [
        {"op": "save_as", "name": "replace_more.win.xlsx", "format": "xlsx"},
        {"op": "close", "save": False},
    ]
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft replace all: wildcards, numbers, dates, booleans, prefixed text",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"file": "replace_more.xlsx", "steps": steps}],
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def cells(path: Path) -> dict[str, list[str]]:
    """Each sheet's cells A1:A10: type, formula, value, number format and quote prefix."""
    with zipfile.ZipFile(path) as z:
        parts = {
            n: z.read(n).decode("utf-8", "replace")
            for n in z.namelist()
            if n.endswith((".xml", ".rels"))
        }
    rels = {}
    for rel in re.findall(r"<Relationship\b[^>]*>", parts["xl/_rels/workbook.xml.rels"]):
        rid, target = re.search(r'\bId="([^"]+)"', rel), re.search(r'\bTarget="([^"]+)"', rel)
        if rid and target:
            rels[rid[1]] = target[1]
    strings = [
        re.sub(r"<[^>]+>", "", si)
        for si in re.findall(r"<si>(.*?)</si>", parts.get("xl/sharedStrings.xml", ""), re.S)
    ]
    styles = parts["xl/styles.xml"]
    xfs = re.findall(
        r"<xf\b[^>]*?(?:/>|>.*?</xf>)", re.search(r"<cellXfs\b.*?</cellXfs>", styles, re.S)[0], re.S
    )  # type: ignore[index]
    codes = dict(re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"', styles))
    out: dict[str, list[str]] = {}
    book = parts["xl/workbook.xml"]
    for name, rid in re.findall(r'<sheet\b[^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', book):
        xml = parts["xl/" + rels[rid].removeprefix("/xl/")]
        found = []
        for ref, _, _ in CELLS:
            c = re.search(rf'<c r="{ref}"([^>]*?)(?:/>|>(.*?)</c>)', xml, re.S)
            if c is None:
                found.append(f"{ref}\t-\t-\t-\t-\t-")
                continue
            kind = re.search(r'\bt="(\w+)"', c[1])
            style = re.search(r'\bs="(\d+)"', c[1])
            formula = re.search(r"<f\b[^>]*>(.*?)</f>", c[2] or "", re.S)
            value = re.search(r"<v>(.*?)</v>", c[2] or "", re.S)
            inline = re.search(r"<is>(.*?)</is>", c[2] or "", re.S)
            text = value[1] if value else re.sub(r"<[^>]+>", "", inline[1]) if inline else ""
            if kind and kind[1] == "s" and value:
                text = strings[int(value[1])]
            xf = xfs[int(style[1])] if style else ""
            fmt_id = re.search(r'numFmtId="(\d+)"', xf)
            code = codes.get(fmt_id[1], fmt_id[1]) if fmt_id else "0"
            prefix = int('quotePrefix="1"' in xf)
            found.append(
                "\t".join(
                    [
                        ref,
                        kind[1] if kind else "n",
                        formula[1] if formula else "-",
                        text,
                        code,
                        str(prefix),
                    ]
                )
            )
        out[name] = found
    return out


def _lines(saved: Path, statuses: dict[str, str]) -> list[str]:
    lines = ["case\tcell\ttype\tformula\tvalue\tnumber_format\tquote_prefix"]
    for name, found in cells(saved).items():
        lines.append(f"{name}\tstatus\t{statuses.get(name, 'absent')}\t-\t-\t-\t-")
        lines += [f"{name}\t{line}" for line in found]
    return lines


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/replace_more.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    statuses = {}
    for step in result["workbooks"][0]["steps"]:
        if step.get("id"):
            count = (step.get("result") or {}).get("count", "-")
            statuses[step["id"]] = f"{step.get('status')} {count}"
    lines += _lines(results / "artifacts" / "replace_more.win.xlsx", statuses)
    target = ROOT / "tests" / "captures" / "windows" / "replace_more.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Replace All in Excel for Mac by AppleScript; the copy and a log into ``capture/build``."""
    import shutil
    import subprocess

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    src, dst = CONTAINER / "replace_more.xlsx", CONTAINER / "replace_more.mac.xlsx"
    src.unlink(missing_ok=True)
    dst.unlink(missing_ok=True)
    base(src)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def tell(label: str, *lines: str) -> None:
        script = 'tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell"
        try:
            r = osascript(script)
            log["steps"][label] = f"{r.returncode} {r.stderr.strip()[:160]}".strip()
        except subprocess.TimeoutExpired:
            log["steps"][label] = "timeout"

    book = f'workbook "{src.name}"'
    tell(
        "open",
        "activate",
        "set display alerts to false",
        f'open workbook workbook file name "{src}" update links do not update links',
    )
    for name, case in CASES.items():
        what = case["what"].replace('"', '\\"')
        tell(
            name,
            "set display alerts to false",
            f'replace range "A1:A10" of worksheet "{name}" of {book} what "{what}" '
            f'replacement "{case["replacement"]}" look at {case["look_at"]} match case false',
        )
    tell(
        "save",
        "set display alerts to false",
        f'save workbook as {book} filename "{dst}" file format workbook normal file format',
        f'close workbook "{dst.name}" saving no',
        "set display alerts to true",
    )
    if dst.exists():
        shutil.copy(dst, BUILD / dst.name)
    (BUILD / "replace_more_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    failed = {k: v for k, v in log["steps"].items() if not v.startswith("0")}
    print(json.dumps(failed, indent=1) if failed else "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "replace_more_mac.json").read_text(encoding="utf-8"))
    failed = [k for k, v in log["steps"].items() if not v.startswith("0")]
    lines = [
        f"# capture/replace_more.py mac; Excel for Mac {log['excel']}, AppleScript's "
        f"replace; {len(failed)} steps failed"
    ]
    statuses = {k: ("ok" if v.startswith("0") else "error " + v) for k, v in log["steps"].items()}
    lines += _lines(build / "replace_more.mac.xlsx", statuses)
    target = ROOT / "tests" / "captures" / "replace_more_mac.tsv"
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
