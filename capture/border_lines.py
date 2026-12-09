"""What Excel writes giving whole lines a style with medium or double borders: ``border_lines``.

    uv run python -m capture.border_lines job OUT_DIR       # the Windows job's folder
    uv run python -m capture.border_lines record RESULTS    # windows/border_lines.tsv
    uv run python -m capture.border_lines mac               # Excel for Mac (AppleScript): drives it
    uv run python -m capture.border_lines mac-record BUILD  # border_lines_mac.tsv
    uv run python -m capture.border_lines mac-heights       # a probe: rows' heights as shown

Excel is driven only by the job and the ``mac`` action. ``capture/style_lines.py``'s method and
records (its steps, given these cases): a new workbook, one sheet per case, each with the cells
of ``capture/whole_lines.py``; then a built-in cell style given to whole columns or rows through
the object model. The styles are those whose borders mark rows other than ``Heading 1``'s thick
bottom: ``Heading 3`` (a medium bottom edge), ``Total`` (a thin top and a double bottom) and
``Check Cell`` (double on every side). Recorded: the sheet's default row (``sheetFormatPr``),
each row's marks and height, the columns and cells.

``mac-heights`` is a probe, not a recording: the whole-row cases made again in Excel for Mac,
rows 2 to 5's heights read as Excel shows them, the workbook saved, reopened and read again
(``capture/build/border_lines_heights.json``).
"""

from __future__ import annotations

import argparse
import datetime as dt
import itertools
import json
from pathlib import Path
from typing import Any

from capture import style_lines
from capture.whole_lines import SETUP_CELLS, YELLOW, _mac_format

SUITE = "border_lines"
CASES: dict[str, dict[str, Any]] = {
    "col_heading3": {"style": ("B:B", "Heading 3")},
    "row_heading3": {"style": ("3:3", "Heading 3")},
    "rows_heading3": {"style": ("3:4", "Heading 3")},
    "row_heading3_over": {
        "before": [{"range": "3:3", "interior": {"color": YELLOW}}],
        "style": ("3:3", "Heading 3"),
    },
    "col_total": {"style": ("B:B", "Total")},
    "row_total": {"style": ("3:3", "Total")},
    "rows_total": {"style": ("3:4", "Total")},
    "col_check": {"style": ("B:B", "Check Cell")},
    "row_check": {"style": ("3:3", "Check Cell")},
}
PURPOSE = (
    "xlcraft whole-line borders: what Excel writes giving whole columns and rows a cell style "
    "with medium or double borders"
)


def mac_heights() -> None:
    """The probe: whole-row cases' row heights as Excel for Mac shows them, saved and reopened."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "border_lines_heights.xlsx"
    path.unlink(missing_ok=True)
    out: dict[str, Any] = {"excel": excel_version(), "errors": []}

    def tell(*lines: str) -> str:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        if r.returncode:
            out["errors"].append(f"{lines[0][:80]!r}: {r.stderr.strip()[:160]}")
        return r.stdout.strip()

    def ws(name: str) -> str:
        return f'worksheet "{name}" of active workbook'

    def heights(name: str) -> list[str]:
        return [tell(f'get row height of range "A{r}" of {ws(name)}') for r in range(2, 6)]

    names = [n for n, case in CASES.items() if not case["style"][0][0].isalpha()]
    tell("activate", "make new workbook", "delay 1")
    tell(f'set name of worksheet 1 of active workbook to "{names[0]}"')
    for before, name in itertools.pairwise(names):
        tell(f'make new worksheet at after {ws(before)} with properties {{name:"{name}"}}')
    for name in names:
        for ref, text in SETUP_CELLS.items():
            value = text if text.replace(".", "").isdigit() else f'"{text}"'
            tell(f'set value of range "{ref}" of {ws(name)} to {value}')
        for fmt in CASES[name].get("before", []):
            for line in _mac_format(f'range "{fmt["range"]}" of {ws(name)}', fmt):
                tell(line)
        lines, style = CASES[name]["style"]
        tell(f'set style object of range "{lines}" of {ws(name)} to style "{style}" of '
             "active workbook")  # fmt: skip
        out[name] = {"in_session": heights(name)}
    tell("set display alerts to false",
         f'save workbook as active workbook filename "{path}" file format workbook normal '
         "file format", "set display alerts to true")  # fmt: skip
    tell("close active workbook saving no")
    tell(f'open workbook workbook file name "{path}"', "delay 1")
    for name in names:
        out[name]["reopened"] = heights(name)
    tell("close active workbook saving no")
    (BUILD / "border_lines_heights.json").write_text(json.dumps(out, indent=1) + "\n")
    print(json.dumps(out))


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record", "mac", "mac-record", "mac-heights"])
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.path), style_lines.job(stamp, CASES, SUITE, PURPOSE), []))
    elif args.action == "mac":
        style_lines.mac(CASES, SUITE)
    elif args.action == "mac-heights":
        mac_heights()
    elif args.action == "mac-record":
        print(style_lines.mac_record(Path(args.path), SUITE))
    else:
        print(style_lines.record(Path(args.path), SUITE))


if __name__ == "__main__":
    main()
