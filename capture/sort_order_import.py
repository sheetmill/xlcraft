"""xlrecalc's ``sort_order`` capture, imported for the end-to-end test of ``Sheet.sort_range``
(``tests/test_sort_order.py``).

    git -C ../xlrecalc archive main | tar -x -C XLRECALC
    uv run --locked python -m capture.sort_order_import build XLRECALC

Nothing is driven here. xlrecalc's capture ``sort_order`` (Excel for Windows by a job, Excel for
Mac by AppleScript) sorts a sheet per case through the object model (every type of value,
descending, case-sensitive, a custom list, two keys, a header row, left to right) and a sheet of
formulas, and records each cell's formula and value after the sort. ``build`` runs xlrecalc's
own ``build`` (``capture/sort_probe.py``, with openpyxl) from XLRECALC (an xlrecalc source tree)
to write the workbook before the sort as ``tests/captures/xlrecalc/files/sort_order.xlsx``, its
file times fixed and names scrubbed as every committed workbook's, and copies both platforms'
recordings and the Windows job byte for byte into ``tests/captures/xlrecalc/``. :data:`SORTS`
is each sheet's sort as xlrecalc's ``CASES`` and ``job_steps`` give it.
"""

from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path

from capture.copies_import import steady
from capture.enter_accept import scrubbed

TARGET = Path(__file__).resolve().parents[1] / "tests" / "captures" / "xlrecalc"
FILES = TARGET / "files"
MONTHS = "Jan,Feb,Mar,Apr,May,Jun,Jul,Aug,Sep,Oct,Nov,Dec"
# sheet -> (range, keys: (key cell, descending), header, case sensitive, custom list, by columns)
SORTS: dict[str, tuple[str, list[tuple[str, bool]], bool, bool, bool, bool]] = {
    "types": ("A1:B33", [("A1", False)], False, False, False, False),
    "types_desc": ("A1:B33", [("A1", True)], False, False, False, False),
    "case": ("A1:B15", [("A1", False)], False, True, False, False),
    "case_desc": ("A1:B15", [("A1", True)], False, True, False, False),
    "custom": ("A1:B12", [("A1", False)], False, False, True, False),
    "keys": ("A1:C6", [("A1", False), ("B1", True)], False, False, False, False),
    "header": ("A1:B4", [("A1", False)], True, False, False, False),
    "across": ("A1:F2", [("A1", False)], False, False, False, True),
    "f": ("A1:H5", [("A1", False)], False, False, False, False),
}
_BUILD = """
import sys
from pathlib import Path
from capture.sort_probe import build
build(Path(sys.argv[1]))
"""


def build(xlrecalc: Path) -> list[Path]:
    """Build the workbook with xlrecalc's capture module and copy the recordings and job."""
    FILES.mkdir(parents=True, exist_ok=True)
    scratch = FILES / "_built"
    scratch.mkdir(exist_ok=True)
    made = []
    try:
        built = scratch / "sort_order.xlsx"
        # xlrecalc's capture package, imported from its own tree (``-c`` puts the cwd first)
        subprocess.run([sys.executable, "-c", _BUILD, str(built.resolve())], cwd=xlrecalc,
                       check=True)  # fmt: skip
        steadied = scratch / "steady.xlsx"
        steadied.write_bytes(steady(built.read_bytes()))
        path = FILES / "sort_order.xlsx"
        scrubbed(steadied, path)
        made.append(path)
    finally:
        shutil.rmtree(scratch)
    (TARGET / "windows").mkdir(parents=True, exist_ok=True)
    for name in ("sort_order.tsv", "windows/sort_order.tsv", "windows/sort_order.job.json"):
        made.append(Path(shutil.copyfile(xlrecalc / "tests" / "captures" / name, TARGET / name)))
    return made


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["build"])
    parser.add_argument("xlrecalc", help="an xlrecalc source tree (an archive of its main)")
    args = parser.parse_args()
    for path in build(Path(args.xlrecalc).resolve()):
        print(path)


if __name__ == "__main__":
    main()
