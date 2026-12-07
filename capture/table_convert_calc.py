"""Convert to Range on a table whose column a typed formula filled, as Excel converts it.

    uv run python -m capture.table_convert_calc base PLATFORM    # the bases, into tests/captures/
    uv run python -m capture.table_convert_calc job DIR          # Windows job: every case
    uv run python -m capture.table_convert_calc mac              # drive Excel for Mac
    uv run python -m capture.table_convert_calc record PLATFORM RESULTS

Each base (made by xlcraft for the platform), sheet ``Data``: a table ``Sales`` at A1:D5
(``Item``, ``Qty``, ``Price``, ``Total``) whose ``Total`` column a formula typed into D2
(``=[@Qty]*[@Price]``) filled, so its table column records a calculated formula and a data
format (``dataDxfId``), and F1 ``=SUM(Sales[Total])`` outside it. The cases: D2 formatted
``0.00`` before the formula is typed (``number``); D2 unformatted (``general``); as ``number``,
with D4 given the General format after the fill (``own``). Excel converts each table: Windows'
Table Design tab by its key tips (Alt, J, T, G) and its confirmation; the Mac's AppleScript
``convert to range``. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

CASES = ("number", "general", "own")


def base(platform: str, case: str, path: Path) -> None:
    import xlcraft

    with xlcraft.new(platform=platform) as book:  # type: ignore[arg-type]
        book.rename_sheet("Sheet1", "Data")
        data = book["Data"]
        data.set_values("A1", [["Item", "Qty", "Price", "Total"], ["a", 1, 2.5, None],
                               ["b", 2, 3.5, None], ["c", 3, 4.5, None],
                               ["d", 4, 5.5, None]])  # fmt: skip
        data.add_table("A1:D5", name="Sales")
        if case != "general":
            data.format("D2", number_format="0.00")
        data.enter("D2", "=[@Qty]*[@Price]")
        if case == "own":
            data.format("D4", number_format="General")
        data.enter("F1", "=SUM(Sales[Total])")
        book.save(path)


def _name(case: str, platform: str) -> str:
    return f"table_calc_{case}{'_mac' if platform == 'mac' else ''}.xlsx"


def job(stamp: str) -> dict[str, Any]:
    keys: list[Any] = [{"chord": ["ctrl", "g"]}, {"wait": 1}, "Data!B3", {"key": "enter"},
                       {"wait": 1}, {"key": "alt"}, {"wait": 1}, "j", {"wait": 0.5}, "t",
                       {"wait": 0.7}, "g", {"wait": 1.5}, {"key": "enter"}, {"wait": 1.5},
                       *[{"key": "escape"}, {"wait": 0.5}] * 3]  # fmt: skip
    books = [
        {
            "file": _name(case, "windows"),
            "steps": [
                {"op": "open"},
                {"op": "press_keys", "id": f"convert_{case}", "keys": keys},
                {"op": "save_as", "name": f"{case}.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ],
        }
        for case in CASES
    ]
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-table-convert-calc",
        "package": "xlcraft",
        "purpose": "xlcraft Convert to Range on a table with a calculated column and its format",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def mac() -> None:
    import shutil

    from capture.excel import BUILD, CONTAINER, ROOT
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    ws = 'worksheet "Data" of active workbook'
    log: dict[str, list[str]] = {}
    for case in CASES:
        path = CONTAINER / f"convert_{case}_mac.xlsx"
        shutil.copy(ROOT / "tests" / "captures" / _name(case, "mac"), path)
        osascript('tell application "Microsoft Excel"\nactivate\n'
                  f'open workbook workbook file name "{path}" update links do not update links\n'
                  "delay 1\nend tell")  # fmt: skip
        r = osascript(
            f'tell application "Microsoft Excel" to convert to range list object 1 of {ws}'
        )
        log[case] = [f"{r.returncode} {r.stderr.strip()[:160]}"]
        osascript("delay 0.5")
        osascript('tell application "Microsoft Excel"\nsave active workbook\n'
                  "close active workbook saving no\nend tell")  # fmt: skip
        shutil.copy(path, BUILD / path.name)
    (BUILD / "convert_calc_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1))


def state(path: Path) -> list[str]:
    """The table parts left, A1:F5's formulas and number formats, and the styles' ``dxfs``."""
    import xlcraft

    out = []
    with zipfile.ZipFile(path) as z:
        tables = sorted(n for n in z.namelist() if re.fullmatch(r"xl/tables/table\d+\.xml", n))
        out.append(f"tables {len(tables)}")
        styles = z.read("xl/styles.xml").decode("utf-8")
        dxfs = re.search(r"<dxfs\b.*?(?:</dxfs>|/>)", styles, re.S)
        out.append(f"dxfs {dxfs.group(0) if dxfs else '-'}")
    with xlcraft.open(path) as book:
        sheet = book["Data"]
        for r, row in enumerate(sheet.cells("A1:F5"), 1):
            for c, cell in enumerate(row):
                if cell.value is None and cell.formula is None:
                    continue
                ref = f"{'ABCDEF'[c]}{r}"
                out.append(f"cell {ref}\t{cell.formula or ''}\t{cell.value!r}\t"
                           f"{sheet.cell_format(ref).number_format}")  # fmt: skip
    return out


def record(platform: str, results: Path) -> Path:
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {c: results / "artifacts" / f"{c}.xlsx" for c in CASES}
        build = result["environment"]["excel"]["build"]
        status = {s["id"]: s["status"] for w in result["workbooks"] for s in w["steps"]
                  if s.get("id")}  # fmt: skip
        lines = [f"# capture/table_convert_calc.py job {result['job_id']} (manifest_sha256 "
                 f"{result['manifest_sha256']}); Excel {build}; steps not ok: "
                 + ", ".join(f"{k} {v}" for k, v in status.items() if v != "ok")]  # fmt: skip
        target = folder / "windows" / "table_convert_calc.tsv"
    else:
        files = {c: results / f"convert_{c}_mac.xlsx" for c in CASES}
        log = json.loads((results / "convert_calc_mac_log.json").read_text())
        failed = [n for n, rs in log.items() if any(not r.startswith("0 ") for r in rs)]
        lines = [f"# capture/table_convert_calc.py mac; Excel for Mac 16.115; script errors: "
                 f"{failed}"]  # fmt: skip
        target = folder / "table_convert_calc_mac.tsv"
    for case, path in files.items():
        if not path.exists():
            lines.append(f"{case}\tnot saved")
            continue
        lines += [f"{case}\t{line}" for line in state(path)]
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    parser.add_argument("action", choices=["base", "job", "mac", "record"])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    if args.action == "base":
        platform = args.paths[0]
        folder = ROOT / "tests" / "captures" / ("windows" if platform == "windows" else "")
        for case in CASES:
            base(platform, case, folder / _name(case, platform))
            print(folder / _name(case, platform))
    elif args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        inputs = [ROOT / "tests" / "captures" / "windows" / _name(c, "windows") for c in CASES]
        print(write_job(Path(args.paths[0]), job(stamp), inputs))
    elif args.action == "mac":
        mac()
    else:
        print(record(args.paths[0], Path(args.paths[1])))


if __name__ == "__main__":
    main()
