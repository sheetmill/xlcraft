"""AutoFilter's Clear, white and partial color formats, and date groups' order: ``autofilter_more``.

    uv run python -m capture.autofilter_more job OUT_DIR          # the Windows job's folder
    uv run python -m capture.autofilter_more record RESULTS       # windows/autofilter_more.tsv
    uv run python -m capture.autofilter_more mac                  # Excel for Mac: drives it
    uv run python -m capture.autofilter_more mac-record BUILD     # autofilter_more_mac.tsv

Excel is driven only by the job and the ``mac`` action. Built as ``autofilter_match`` builds its
workbooks (its cases' form, its record step). Group ``more`` (records reapplied): a cell-color
filter whose format holds white in both fill slots, one holding red as the foreground alone, and
a values list of five date groups in mixed order. Group ``om`` (the object model, Windows): cell
color white, No Fill, Automatic font color. Group ``clear``: a list filtered to ``a`` with the
other rows hidden as the filter hides them, a kept row and a row below the list hidden by hand;
Data > Clear (Windows: Alt, A, C; Mac: ``show all data``). Recorded per sheet as
``autofilter_match`` records it.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
from pathlib import Path
from typing import Any

from capture import autofilter_match as am

C = am.C
CELLS_W = [
    C("red", fill="FFFF0000"),
    C("none"),
    C("white", fill="FFFFFFFF"),
    C("blue", fill="FF0000FF"),
    C("redfont", font="FFFF0000"),
]
GROUPS_MIXED = [
    ("day", 2025, 4, 1),
    ("year", 2024, None, None),
    ("month", 2025, 3, None),
    ("year", 2026, None, None),
    ("month", 2024, 3, None),
]
CASES: list[dict[str, Any]] = [
    {
        "name": "k_white_both",
        "group": "more",
        "cells": CELLS_W,
        "fc": {"color": {"rgb": "FFFFFFFF", "cell": True, "dxf": "both"}},
    },
    {
        "name": "k_red_fg_only",
        "group": "more",
        "cells": CELLS_W,
        "fc": {"color": {"rgb": "FFFF0000", "cell": True, "dxf": "fg"}},
    },
    {
        "name": "v_dates_mixed",
        "group": "more",
        "cells": am.DATES,
        "fc": {"values": [], "dates": GROUPS_MIXED},
    },
]
OM_CASES: list[tuple[str, Any, dict[str, Any]]] = [
    ("o_white", CELLS_W, {"operator": "cell_color", "color": 16777215}),
    ("o_nofill", CELLS_W, {"operator": "no_fill"}),
    ("o_autofont", am.FONTS_T, {"operator": "automatic_font_color"}),
]
CLEAR = ["a", "b", "a", "b", "a", "b", "a", "b"]  # rows 2-9; row 6 hidden by hand, row 12 too


def _filter_column(col_id: int, fc: dict[str, Any], wb: Any) -> Any:
    color = fc.get("color", {})
    if color.get("dxf") != "fg":
        return am.filter_column(col_id, fc, wb)
    from openpyxl.styles import PatternFill
    from openpyxl.styles.differential import DifferentialStyle
    from openpyxl.worksheet.filters import ColorFilter, FilterColumn

    wb._differential_styles.append(
        DifferentialStyle(fill=PatternFill("solid", fgColor=color["rgb"]))
    )
    dxf_id = len(wb._differential_styles.dxf) - 1
    return FilterColumn(colId=col_id, colorFilter=ColorFilter(dxfId=dxf_id, cellColor=True))


def build_more(path: Path, today: dt.date) -> list[str]:
    from openpyxl import Workbook

    wb = Workbook()
    wb.remove(wb.active)
    for c in CASES:
        ws = wb.create_sheet(c["name"])
        last = am.fill_sheet(ws, am.cells_of(c["cells"], today))
        ws.auto_filter.ref = f"A1:B{last}"
        ws.auto_filter.filterColumn.append(_filter_column(1, c["fc"], wb))
    wb.save(path)
    return [c["name"] for c in CASES]


def build_om(path: Path, today: dt.date) -> list[str]:
    from openpyxl import Workbook

    wb = Workbook()
    wb.remove(wb.active)
    for name, cells, _ in OM_CASES:
        am.fill_sheet(wb.create_sheet(name), am.cells_of(cells, today))
    wb.save(path)
    return [n for n, _, _ in OM_CASES]


def build_clear(path: Path) -> None:
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "clear"
    am.fill_sheet(ws, [C(v) for v in CLEAR])
    ws["B12"] = "below"
    ws.auto_filter.ref = "A1:B9"
    ws.auto_filter.filterColumn.append(am.filter_column(1, {"values": ["a"]}, wb))
    for row in (3, 5, 6, 7, 9, 12):  # b rows as the filter hides them; 6 (an a) and 12 by hand
        ws.row_dimensions[row].hidden = True
    wb.save(path)


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-autofilter-more"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    today = dt.date.today()
    names = build_more(out / "files" / "af_more.xlsx", today)
    build_om(out / "files" / "af_om.xlsx", today)
    build_clear(out / "files" / "af_clear.xlsx")
    om_steps: list[dict[str, Any]] = [{"op": "open"}]
    for name, cells, fields in OM_CASES:
        last = len(am.cells_of(cells, today)) + 1
        om_steps.append(
            {"op": "autofilter", "id": name, "range": f"'{name}'!A1:B{last}", "field": 2, **fields}
        )
    keys: list[Any] = [{"key": "alt"}, {"wait": 1}, "A", {"wait": 1}, "C", {"wait": 1}]
    workbooks = [
        {
            "file": "af_more.xlsx",
            "steps": [
                {"op": "open"},
                {
                    "op": "press_keys",
                    "id": "reapply_more",
                    "sheet": names[0],
                    "select": "A1",
                    "keys": am._reapply_keys(names),
                },
                {"op": "save_as", "name": "af_more.win.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ],
        },
        {
            "file": "af_om.xlsx",
            "steps": [
                *om_steps,
                {"op": "save_as", "name": "af_om.win.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ],
        },
        {
            "file": "af_clear.xlsx",
            "steps": [
                {"op": "open"},
                {"op": "press_keys", "id": "clear", "sheet": "clear", "select": "A1", "keys": keys},
                {"op": "save_as", "name": "af_clear.win.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ],
        },
    ]
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft autofilter: Data > Clear, white and partial color formats, date "
        f"groups' order (built {today})",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def _statuses(steps: dict[str, str]) -> dict[str, str]:
    out = dict(steps)
    if "reapply_more" in steps:
        out |= {c["name"]: steps["reapply_more"] for c in CASES}
    return out


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/autofilter_more.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    steps = {
        s["id"]: str(s.get("status"))
        for w in result["workbooks"]
        for s in w["steps"]
        if s.get("id")
    }
    for group in ("more", "om", "clear"):
        saved = results / "artifacts" / f"af_{group}.win.xlsx"
        lines += (
            am._lines(saved, _statuses(steps))
            if saved.exists()
            else [f"{group}\tstatus\tno workbook"]
        )
    target = ROOT / "tests" / "captures" / "windows" / "autofilter_more.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Reapply ``more`` and clear ``clear`` in Excel for Mac; copies into ``capture/build``."""
    import shutil
    import subprocess

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def tell(label: str, *lines: str) -> None:
        script = 'tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell"
        try:
            r = osascript(script)
            log["steps"][label] = f"{r.returncode} {r.stderr.strip()[:160]}".strip()
        except subprocess.TimeoutExpired:
            log["steps"][label] = "timeout"

    def run(label: str, src: Path, names: list[str], step: str) -> None:
        dst = CONTAINER / f"af_{label}.mac.xlsx"
        dst.unlink(missing_ok=True)
        tell(
            f"open_{label}",
            "activate",
            "set display alerts to false",
            f'open workbook workbook file name "{src}" update links do not update links',
        )
        book = f'workbook "{src.name}"'
        for name in names:
            tell(name, step.format(ws=f'worksheet "{name}" of {book}'))
        tell(
            f"save_{label}",
            "set display alerts to false",
            f'save workbook as {book} filename "{dst}" file format workbook normal file format',
            f'close workbook "{dst.name}" saving no',
        )
        if dst.exists():
            shutil.copy(dst, BUILD / dst.name)

    today = dt.date.today()
    src = CONTAINER / "af_more.xlsx"
    src.unlink(missing_ok=True)
    run("more", src, build_more(src, today), "apply filter (autofilter object of {ws})")
    src = CONTAINER / "af_clear.xlsx"
    src.unlink(missing_ok=True)
    build_clear(src)
    run("clear", src, ["clear"], "show all data {ws}")
    tell("display_alerts", "set display alerts to true")
    (BUILD / "autofilter_more_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    failed = {k: v for k, v in log["steps"].items() if not v.startswith("0")}
    print(json.dumps(failed, indent=1) if failed else "every step ok")


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "autofilter_more_mac.json").read_text(encoding="utf-8"))
    failed = [k for k, v in log["steps"].items() if not v.startswith("0")]
    lines = [
        f"# capture/autofilter_more.py mac; Excel for Mac {log['excel']}, AppleScript's "
        f"apply filter and show all data; {len(failed)} steps failed"
    ]
    statuses = {k: ("ok" if v.startswith("0") else "error " + v) for k, v in log["steps"].items()}
    for group in ("more", "clear"):
        saved = build / f"af_{group}.mac.xlsx"
        lines += am._lines(saved, statuses) if saved.exists() else [f"{group}\tstatus\tno workbook"]
    target = ROOT / "tests" / "captures" / "autofilter_more_mac.tsv"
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
