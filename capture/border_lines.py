"""What Excel writes giving whole lines a style with medium or double borders: ``border_lines``.

    uv run python -m capture.border_lines job OUT_DIR       # the Windows job's folder
    uv run python -m capture.border_lines record RESULTS    # windows/border_lines.tsv
    uv run python -m capture.border_lines mac               # Excel for Mac (AppleScript): drives it
    uv run python -m capture.border_lines mac-record BUILD  # border_lines_mac.tsv

Excel is driven only by the job and the ``mac`` action. ``capture/style_lines.py``'s method and
records (its steps, given these cases): a new workbook, one sheet per case, each with the cells
of ``capture/whole_lines.py``; then a built-in cell style given to whole columns or rows through
the object model. The styles are those whose borders mark rows other than ``Heading 1``'s thick
bottom: ``Heading 3`` (a medium bottom edge), ``Total`` (a thin top and a double bottom) and
``Check Cell`` (double on every side). Recorded: the sheet's default row (``sheetFormatPr``),
each row's marks and height, the columns and cells.
"""

from __future__ import annotations

import argparse
import datetime as dt
from pathlib import Path
from typing import Any

from capture import style_lines

SUITE = "border_lines"
CASES: dict[str, dict[str, Any]] = {
    "col_heading3": {"style": ("B:B", "Heading 3")},
    "row_heading3": {"style": ("3:3", "Heading 3")},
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


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record", "mac", "mac-record"])
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.path), style_lines.job(stamp, CASES, SUITE, PURPOSE), []))
    elif args.action == "mac":
        style_lines.mac(CASES, SUITE)
    elif args.action == "mac-record":
        print(style_lines.mac_record(Path(args.path), SUITE))
    else:
        print(style_lines.record(Path(args.path), SUITE))


if __name__ == "__main__":
    main()
