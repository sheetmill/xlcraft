"""Column AutoFit over wrapped cells, on both platforms.

    uv run python -m capture.wrap_fit job DIR       # write the Windows job into DIR
    uv run python -m capture.wrap_fit mac           # drive Excel for Mac; saves a copy
                                                    # into capture/build/
    uv run python -m capture.wrap_fit read FILE     # the saved columns, as the TSV records them
    uv run python -m capture.wrap_fit held-job DIR  # the cases HELD (widths changed after
    uv run python -m capture.wrap_fit held-mac      # wrapping is turned on, and before), as
    uv run python -m capture.wrap_fit held-read FILE  # above: columns and the cases' rows
    uv run python -m capture.wrap_fit record windows RESULTS       # the TSVs, header included:
    uv run python -m capture.wrap_fit record mac BUILD             # from a job's results folder
    uv run python -m capture.wrap_fit held-record windows RESULTS  # (result.json, artifacts/),
    uv run python -m capture.wrap_fit held-record mac BUILD        # or capture/build/ (Mac)

Each case (``CASES``) is a wrapped text in row 1 of its column, set to 18.5 Column Width units
first, and the column is then fitted (a double-click on its border). Nothing here drives Excel
unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

CASES = [
    ("B", "a long text that wraps over several lines in this column"),
    ("C", "short"),
    ("D", "first line\na second line that is longer than the column"),
    ("E", "averyveryverylongwordwithoutanyspacesthatcannotbreak"),
]
WIDTH = 18.5


def job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    for column, text in CASES:
        steps += [
            {"op": "set_text", "range": f"{column}1", "text": [[text]]},
            {"op": "format", "range": f"{column}1", "align": {"wrap": True}},
            {"op": "set_size", "columns": f"{column}:{column}", "width": WIDTH},
        ]
    for column, _ in CASES:
        steps.append({"op": "autofit", "id": f"fit_{column.lower()}",
                      "columns": f"{column}:{column}"})  # fmt: skip
    steps.append({"op": "save_as", "name": "wrap_fit.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-wrap-fit",
        "package": "xlcraft",
        "purpose": "xlcraft autofit: column AutoFit over wrapped cells",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


# Each case in its own row and column: the steps in order. "wrap": wrapping turned on (Excel
# refits the row then); "width": the column set to the width; "fit_column"/"fit_row": AutoFit.
TEXT = CASES[0][1]
NARROW = 6.0
HELD = [
    ("B", 2, [("wrap",), ("width", NARROW), ("fit_column",)]),
    ("C", 3, [("width", NARROW), ("wrap",), ("fit_column",)]),
    ("D", 4, [("wrap",), ("width", WIDTH)]),
    ("E", 5, [("wrap",), ("width", NARROW)]),
    ("F", 6, [("wrap",), ("width", WIDTH), ("fit_row",)]),
]


def held_job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    for column, row, actions in HELD:
        steps.append({"op": "set_text", "range": f"{column}{row}", "text": [[TEXT]]})
        for action in actions:
            if action[0] == "wrap":
                steps.append({"op": "format", "range": f"{column}{row}", "align": {"wrap": True}})
            elif action[0] == "width":
                steps.append(
                    {"op": "set_size", "columns": f"{column}:{column}", "width": action[1]}
                )
            elif action[0] == "fit_column":
                steps.append({"op": "autofit", "columns": f"{column}:{column}"})
            else:
                steps.append({"op": "autofit", "rows": f"{row}:{row}"})
    steps.append({"op": "save_as", "name": "wrap_held.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-wrap-held",
        "package": "xlcraft",
        "purpose": "xlcraft autofit: wrapped cells after their column's width changes",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def held_mac() -> None:
    import shutil

    from capture.excel import BUILD, CONTAINER
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "wrap_held_mac.xlsx"
    path.unlink(missing_ok=True)
    sheet = "active sheet"
    lines = ['tell application "Microsoft Excel"', "activate", "make new workbook", "delay 1"]
    for column, row, actions in HELD:
        lines.append(f'set value of range "{column}{row}" of {sheet} to "{TEXT}"')
        for action in actions:
            if action[0] == "wrap":
                lines.append(f'set wrap text of range "{column}{row}" of {sheet} to true')
            elif action[0] == "width":
                lines.append(
                    f'set column width of range "{column}:{column}" of {sheet} to {action[1]}'
                )
            elif action[0] == "fit_column":
                lines.append(f'autofit columns of range "{column}:{column}" of {sheet}')
            else:
                lines.append(f'autofit rows of range "{row}:{row}" of {sheet}')
    lines += ["set display alerts to false",
              f'save workbook as active workbook filename "{path}" file format workbook normal '
              "file format", "close active workbook saving no", "end tell"]  # fmt: skip
    r = osascript("\n".join(lines))
    print(r.returncode, r.stderr.strip()[:300])
    shutil.copy(path, BUILD / path.name)


def held_with_xlcraft(platform: str, out: Path) -> None:
    """The cases ``HELD`` made by xlcraft, in the same order."""
    import xlcraft

    with xlcraft.new(platform=platform) as book:  # type: ignore[arg-type]
        sheet = book["Sheet1"]
        for column, row, actions in HELD:
            sheet.set(f"{column}{row}", TEXT)
            for action in actions:
                if action[0] == "wrap":
                    sheet.format(f"{column}{row}", alignment=xlcraft.Alignment(wrap_text=True))
                elif action[0] == "width":
                    sheet.set_column_width(column, action[1])
                elif action[0] == "fit_column":
                    sheet.autofit_columns(f"{column}:{column}")
                else:
                    sheet.autofit_rows(f"{row}:{row}")
        book.save(out)


def held_records(path: Path) -> list[str]:
    """The saved columns, and each case's row with its height attributes."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    out = read(path)
    for _, row, _ in HELD:
        m = re.search(rf'<row r="{row}"[^>]*>', xml)
        attributes = re.findall(r'\b(ht|customHeight)="([^"]*)"', m[0]) if m else []
        out.append(f"row {row}: " + " ".join(f"{k}={v}" for k, v in attributes))
    return out


def mac() -> None:
    import shutil

    from capture.excel import BUILD, CONTAINER
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / "wrap_fit_mac.xlsx"
    path.unlink(missing_ok=True)
    lines = ['tell application "Microsoft Excel"', "activate", "make new workbook", "delay 1"]
    for column, text in CASES:
        value = '"' + text.replace("\n", '" & (character id 10) & "') + '"'
        lines += [
            f'set value of range "{column}1" of active sheet to {value}',
            f'set wrap text of range "{column}1" of active sheet to true',
            f'set column width of range "{column}:{column}" of active sheet to {WIDTH}',
        ]
    lines += [f'autofit columns of range "{c}:{c}" of active sheet' for c, _ in CASES]
    lines += ["set display alerts to false",
              f'save workbook as active workbook filename "{path}" file format workbook normal '
              "file format", "close active workbook saving no", "end tell"]  # fmt: skip
    r = osascript("\n".join(lines))
    print(r.returncode, r.stderr.strip()[:300])
    shutil.copy(path, BUILD / path.name)


def read(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    cols = re.search(r"<cols>.*?</cols>", xml)
    return [cols[0] if cols else "no cols"]


MAC_EXCEL = "Excel for Mac 16.115"  # the build the Mac captures were made with
MAC_BUILD = "16.115.26110837"


def record(platform: str, results: Path, *, held: bool = False) -> Path:
    """``wrap_fit`` (or with ``held``, ``wrap_held``) as a TSV, header included, from a Windows
    job's results folder or the Mac's ``capture/build/``."""
    from capture.excel import ROOT

    name = "wrap_held" if held else "wrap_fit"
    what = "the cases HELD" if held else f"columns at {WIDTH:g}, then AutoFit"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        environment = result["environment"]
        job_id = (f"held-job {result['job_id']} (manifest_sha256 {result['manifest_sha256']})"
                  if held else f"job {result['job_id']}")  # fmt: skip
        comment = (f"# capture/wrap_fit.py {job_id}; Excel {environment['excel']['build']}, "
                   f"{environment['locale']['name']}: {what}")  # fmt: skip
        saved = results / "artifacts" / f"{name}.xlsx"
        target = ROOT / "tests" / "captures" / "windows" / f"{name}.tsv"
    else:
        excel = MAC_EXCEL if held else f"{MAC_EXCEL} ({MAC_BUILD})"
        comment = f"# capture/wrap_fit.py {'held-mac' if held else 'mac'}; {excel}, en-US: {what}"
        saved = results / f"{name}_mac.xlsx"
        target = ROOT / "tests" / "captures" / f"{name}_mac.tsv"
    lines = [comment, *(held_records(saved) if held else read(saved))]
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "action",
        choices=[
            "job",
            "mac",
            "read",
            "held-job",
            "held-mac",
            "held-read",
            "record",
            "held-record",
        ],
    )
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    args.path = Path(args.paths[-1]) if args.paths else None
    if args.action == "job":
        from capture.accept import write_job

        print(write_job(args.path, job(dt.datetime.now().strftime("%Y%m%d-%H%M%S")), []))
    elif args.action == "mac":
        mac()
    elif args.action == "held-job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(args.path, held_job(stamp), []))
    elif args.action == "held-mac":
        held_mac()
    elif args.action in ("record", "held-record"):
        print(record(args.paths[0], Path(args.paths[1]), held=args.action == "held-record"))
    elif args.action == "held-read":
        print("\n".join(held_records(args.path)))
    else:
        print("\n".join(read(args.path)))


if __name__ == "__main__":
    main()
