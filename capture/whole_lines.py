"""What Excel writes when it formats whole columns and rows: ``whole_lines``.

    uv run python -m capture.whole_lines job OUT_DIR       # the Windows job's folder
    uv run python -m capture.whole_lines record RESULTS    # tests/captures/windows/whole_lines.tsv
    uv run python -m capture.whole_lines mac               # Excel for Mac (AppleScript): drives it
    uv run python -m capture.whole_lines mac-record BUILD  # tests/captures/whole_lines_mac.tsv

Excel is driven only by the job and the ``mac`` action. A new workbook, one sheet per case, each
with a few cells (texts, numbers, cells with formats of their own) and, where the case needs it,
a row or column formatted first; then the case's edit, through the object model's range formats
on whole columns or rows (the job format's ``format``), or for Clear Formats on a column, a
person's keys (Ctrl+Space from the column's first cell, then Alt H E F). Recorded per sheet: its
``<col>`` elements, each row's element without its cells, and each cell with its value type and
its format resolved (number format, font, fill, border, alignment, protection), so the records do
not depend on how Excel numbers its formats.

The Mac twin makes the same cases through AppleScript (the Mac's object model), Clear Formats
included (``clear range formats``: the Mac's route there is the object model, not keys).
"""

from __future__ import annotations

import argparse
import datetime as dt
import itertools
import json
import re
import zipfile
from pathlib import Path
from typing import Any

YELLOW = 65535  # r + 256 g + 65536 b
# Each case: its sheet's name, the cells set first (ref -> text), formats applied first
# (job ``format`` steps without ``op``), then the edit (``format`` steps, or ``keys``).
SETUP_CELLS = {"B2": "x", "B4": "12.5", "C3": "y", "D6": "7"}
CASES: dict[str, dict[str, Any]] = {
    "col_bold": {"edit": [{"range": "B:B", "font": {"bold": True}}]},
    "col_over_formats": {
        "before": [{"range": "B4", "interior": {"color": YELLOW}, "number_format": "0.00"}],
        "edit": [{"range": "B:B", "font": {"bold": True}}],
    },
    "col_crosses_row": {
        "before": [{"range": "5:5", "interior": {"color": YELLOW}}],
        "edit": [{"range": "B:B", "font": {"bold": True}}],
    },
    "row_crosses_col": {
        "before": [{"range": "C:C", "font": {"italic": True}}],
        "edit": [{"range": "4:4", "font": {"bold": True}}],
    },
    "col_in_span": {"widths": "B:D", "edit": [{"range": "C:C", "font": {"bold": True}}]},
    "cols_several": {"edit": [{"range": "B:D", "interior": {"color": YELLOW}}]},
    "rows_several": {"edit": [{"range": "2:4", "interior": {"color": YELLOW}}]},
    "whole_sheet": {"edit": [{"range": "A:XFD", "font": {"italic": True}}]},
    "col_borders": {
        "edit": [
            {
                "range": "B:B",
                "borders": {
                    e: {"line_style": 1, "weight": 2} for e in ("left", "top", "bottom", "right")
                },
            }
        ],
    },
    "col_number_format": {"edit": [{"range": "B:B", "number_format": "0.00"}]},
    "col_font_size": {"edit": [{"range": "B:B", "font": {"size": 20}}]},
    "row_font_size": {"edit": [{"range": "3:3", "font": {"size": 20}}]},
    "col_unlocked": {"edit": [{"range": "B:B", "locked": False}]},
    "clear_col_keys": {
        "before": [{"range": "C:C", "font": {"bold": True}, "interior": {"color": YELLOW}}],
        "keys": "C",
    },
}


def job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    names = list(CASES)
    steps.append({"op": "rename_sheet", "sheet": "Sheet1", "name": names[0]})
    for before, name in itertools.pairwise(names):
        steps.append({"op": "add_sheet", "name": name, "after": before})
    for name, case in CASES.items():
        steps += [{"op": "set_text", "range": f"{name}!{ref}", "text": [[text]]}
                  for ref, text in SETUP_CELLS.items()]  # fmt: skip
        if "widths" in case:
            steps.append({"op": "set_size", "columns": f"{name}!{case['widths']}", "width": 15})
        steps += [{"op": "format", **f, "range": f"{name}!{f['range']}"}
                  for f in case.get("before", [])]  # fmt: skip
        steps += [{"op": "format", "id": name, **f, "range": f"{name}!{f['range']}"}
                  for f in case.get("edit", [])]  # fmt: skip
        if "keys" in case:
            # the column selected by Ctrl+Space from its first cell (the op selects cells only)
            keys: list[Any] = [
                {"chord": ["ctrl", "space"]},
                {"wait": 1},
                {"key": "alt"},
                {"wait": 1},
                "h",
                {"wait": 1},
                "e",
                {"wait": 1},
                "f",
                {"wait": 2},
            ]
            steps.append({"op": "press_keys", "id": name, "sheet": name,
                          "select": f"{name}!{case['keys']}1", "keys": keys})  # fmt: skip
    steps.append({"op": "save_as", "name": "whole_lines.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-whole-lines",
        "package": "xlcraft",
        "purpose": "xlcraft whole-line formats: what Excel writes formatting whole columns and "
        "rows",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def _one(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def _records(styles: str, tag: str, group: str) -> list[str]:
    block = re.search(rf"<{group}\b.*?</{group}>", styles, re.S)
    if block is None:
        return []
    found = re.findall(rf"<{tag}\b[^>]*?(?:/>|>.*?</{tag}>)", block.group(0), re.S)
    return [_one(x) for x in found]


def _resolver(styles: str) -> Any:
    fonts, fills = _records(styles, "font", "fonts"), _records(styles, "fill", "fills")
    borders, xfs = _records(styles, "border", "borders"), _records(styles, "xf", "cellXfs")
    codes = dict(re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"', styles))

    def resolve(index: int) -> str:
        xf = xfs[index]

        def attr(name: str) -> str:
            m = re.search(rf'\b{name}="([^"]*)"', xf)
            return m.group(1) if m else "0"

        inner = re.sub(r"^<xf\b[^>]*?/?>|</xf>$", "", xf)
        number = attr("numFmtId")
        parts = [
            f"numFmt={codes.get(number, number)}",
            f"font={fonts[int(attr('fontId'))]}",
            f"fill={fills[int(attr('fillId'))]}",
            f"border={borders[int(attr('borderId'))]}",
        ]
        return " | ".join(parts + ([inner] if inner else []))

    return resolve


def sheets(path: Path) -> dict[str, list[str]]:
    """Each case's records in the saved workbook, by sheet name."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n).decode("utf-8", "replace") for n in z.namelist()
                 if n.endswith((".xml", ".rels"))}  # fmt: skip
    book = parts["xl/workbook.xml"]
    rels = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"',
                           parts["xl/_rels/workbook.xml.rels"]))  # fmt: skip
    resolve = _resolver(parts["xl/styles.xml"])
    out: dict[str, list[str]] = {}
    for name, rid in re.findall(r'<sheet name="([^"]+)" sheetId="\d+"[^>]*?r:id="([^"]+)"', book):
        xml = parts["xl/" + rels[rid].removeprefix("/xl/")]
        rows: list[str] = []
        fmt = re.search(r"<sheetFormatPr\b[^>]*/>", xml)
        rows.append(f"sheetFormatPr\t{_one(fmt.group(0)) if fmt else '-'}")
        for col in re.findall(r"<col\b[^>]*/>", xml):
            style = re.search(r'\bstyle="(\d+)"', col)
            rows.append(f"col\t{_one(col)}\t{resolve(int(style.group(1))) if style else '-'}")
        for row, body in re.findall(r"(<row\b[^>]*?)(?:/>|>(.*?)</row>)", xml, re.S):
            style = re.search(r'\bs="(\d+)"', row)
            rows.append(f"row\t{_one(row)}>\t{resolve(int(style.group(1))) if style else '-'}")
            for cell in re.findall(r"<c\b[^>]*?(?:/>|>)", body or ""):
                ref = re.search(r'\br="([A-Z]+\d+)"', cell)
                kind = re.search(r'\bt="(\w+)"', cell)
                style = re.search(r'\bs="(\d+)"', cell)
                rows.append(
                    f"cell\t{ref.group(1) if ref else '?'} t={kind.group(1) if kind else 'n'}"
                    f"\t{resolve(int(style.group(1)) if style else 0)}"
                )
        out[name] = rows
    return out


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/whole_lines.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"] if s.get("id")}
    for name, rows in sheets(results / "artifacts" / "whole_lines.xlsx").items():
        status = steps.get(name, {}).get("status", "absent")
        lines.append(f"{name}\tstatus\t{status}")
        lines += [f"{name}\t{row}" for row in rows]
    target = ROOT / "tests" / "captures" / "windows" / "whole_lines.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def _mac_format(target: str, fmt: dict[str, Any]) -> list[str]:
    """AppleScript statements for one ``format`` step on ``target``."""
    out: list[str] = []
    if "number_format" in fmt:
        out.append(f'set number format of {target} to "{fmt["number_format"]}"')
    font = fmt.get("font", {})
    for key in ("bold", "italic"):
        if key in font:
            out.append(f"set {key} of font object of {target} to {str(font[key]).lower()}")
    if "size" in font:
        out.append(f"set font size of font object of {target} to {font['size']}")
    if "interior" in fmt:
        color = fmt["interior"]["color"]
        rgb = (color % 256, color // 256 % 256, color // 65536)
        out.append(f"set color of interior object of {target} to {{{rgb[0]}, {rgb[1]}, {rgb[2]}}}")
    for edge in fmt.get("borders", {}):
        border = f"(get border {target} which border edge {edge})"
        out.append(f"set line style of {border} to continuous")
    if "locked" in fmt:
        out.append(f"set locked of {target} to {str(fmt['locked']).lower()}")
    return out


def mac() -> None:
    """Run every case in Excel for Mac and save the workbook into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "whole_lines_mac.xlsx"
    path.unlink(missing_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": []}

    def tell(*lines: str) -> None:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log["steps"].append(f"{lines[0][:90]!r}: {r.returncode} {r.stderr.strip()[:160]}")

    def ws(name: str) -> str:
        return f'worksheet "{name}" of active workbook'

    names = list(CASES)
    tell("activate", "make new workbook", "delay 1")
    tell(f'set name of worksheet 1 of active workbook to "{names[0]}"')
    for before, name in itertools.pairwise(names):
        tell(f'make new worksheet at after {ws(before)} with properties {{name:"{name}"}}')
    for name, case in CASES.items():
        for ref, text in SETUP_CELLS.items():
            value = text if re.fullmatch(r"[\d.]+", text) else f'"{text}"'
            tell(f'set value of range "{ref}" of {ws(name)} to {value}')
        if "widths" in case:
            tell(f'set column width of range "{case["widths"]}" of {ws(name)} to 15')
        for fmt in [*case.get("before", []), *case.get("edit", [])]:
            for line in _mac_format(f'range "{fmt["range"]}" of {ws(name)}', fmt):
                tell(line)
        if "keys" in case:
            tell(f'clear range formats range "{case["keys"]}:{case["keys"]}" of {ws(name)}')
    tell(f"activate object {ws(names[0])}")
    tell("set display alerts to false",
         f'save workbook as active workbook filename "{path}" file format workbook normal '
         "file format", "set display alerts to true")  # fmt: skip
    tell("close active workbook saving no")
    shutil.copy(path, BUILD / path.name)
    (BUILD / "whole_lines_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print("\n".join(s for s in log["steps"] if ": 0 " not in s) or "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "whole_lines_mac.json").read_text(encoding="utf-8"))
    failed = [s for s in log["steps"] if ": 0 " not in s]
    lines = [f"# capture/whole_lines.py mac; Excel for Mac {log['excel']}, AppleScript; "
             f"{len(failed)} steps failed"]  # fmt: skip
    for name, rows in sheets(build / "whole_lines_mac.xlsx").items():
        lines += [f"{name}\t{row}" for row in rows]
    target = ROOT / "tests" / "captures" / "whole_lines_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record", "mac", "mac-record"])
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.path), job(stamp), []))
    elif args.action == "mac":
        mac()
    elif args.action == "mac-record":
        print(mac_record(Path(args.path)))
    else:
        print(record(Path(args.path)))


if __name__ == "__main__":
    main()
