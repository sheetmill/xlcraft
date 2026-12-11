"""What Excel writes grouping the items of a pivot table it just built: ``pivot_group_build``.

    uv run python -m capture.pivot_group_build job OUT_DIR           # the Windows job's folder
    uv run python -m capture.pivot_group_build record RESULTS        # windows/<suite>.tsv and the
                                                                     # tables before the grouping
    uv run python -m capture.pivot_group_build mac                   # Excel for Mac: drives it
    uv run python -m capture.pivot_group_build mac-record BUILD      # <suite>_mac.tsv

Excel is driven only by the job and the ``mac`` action. The source (:func:`base`, ``Data!A1:E13``)
holds Item (seven texts and a blank), Date, Num, Region and Amount. On Windows each case of
:data:`CASES` builds ``PT`` at ``Pivot!A3`` (the job format's ``pivot_table``: the sum of Amount
by the fields of :data:`BUILDS`), then selects cells of the field's items (cells apart through Go
To) and presses Alt+Shift+Right (Group Selection; the ``_menu`` cases, Data > Group): several
cells are grouped by hand at once, one date or number through the Grouping dialog, its choices
made by keys; a group's cell typed over renames it (``write``); operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
The tables before any grouping are kept, without names and paths, as
``tests/captures/windows/pivot_group_build/<build>.xlsx``; on the Mac each is opened and grouped
through AppleScript's ``group``. Recorded per case: the saved copy's cache definition and table
part, its records and sheet ``Pivot``'s cells (``capture.pivot_import.records``), and the
sheet's columns' widths (fitted to the table by Excel).
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
from pathlib import Path
from typing import Any

from capture import archives

ROOT = Path(__file__).resolve().parents[1]
SUITE = "pivot_group_build"
SOURCE = "Data!A1:E13"
BUILT = ROOT / "tests/captures/windows" / SUITE
EMPTY = archives.workbook(ROOT / "tests/captures/xlio/files/pivot_build_options/style.base.xlsx")
D = dt.datetime
HEADER = ("Item", "Date", "Num", "Region", "Amount")
RECORDS: list[tuple[Any, ...]] = [
    ("cherry", D(2023, 11, 20), 2.5, "East", 1),
    ("apple", D(2024, 1, 5), 7, "West", 2),
    ("Banana", D(2024, 2, 29), 13.25, "East", 4),
    ("date", D(2024, 5, 1), 40, "West", 8),
    ("Elder", D(2024, 8, 20), 58.75, "East", 16),
    ("fig", D(2024, 3, 31), 12.5, "West", 32),
    (None, D(2024, 12, 31), 22.5, "East", 64),
    ("grape", D(2025, 2, 14), 30, "West", 128),
    ("apple", D(2024, 6, 15), 52.5, "East", 256),
    ("cherry", D(2024, 7, 4), 3, "West", 512),
    ("fig", D(2024, 1, 5), 7, "East", 1024),
    ("date", D(2023, 12, 1), 40, "East", 2048),
]
# build -> the rows and the columns of the table
BUILDS: dict[str, tuple[list[str], list[str]]] = {
    "item": (["Item"], []),
    "date": (["Date"], []),
    "num": (["Num"], []),
    "item_columns": (["Region"], ["Item"]),
    "date_columns": (["Region"], ["Date"]),
    "region_date": (["Region", "Date"], []),
}


def base(path: Path) -> None:
    """The workbook of every case: the records on ``Data``, an empty sheet ``Pivot``."""
    import xlcraft

    with xlcraft.open(EMPTY) as book:
        sheet = book["Data"]
        sheet.clear("A1:E13")
        sheet.set_values("A1", [list(HEADER), *[list(r) for r in RECORDS]])
        sheet.format("B2:B13", number_format="yyyy-mm-dd")
        book.save(path, recalculate="off")


def _key(name: str) -> dict[str, str]:
    return {"key": name}


_GROUP = {"chord": ["alt", "shift", "right"]}
# the ribbon's Data > Group > Group, by its key tips
_MENU = [{"key": "alt"}, {"wait": 1}, "A", {"wait": 1}, "G", {"wait": 1}, "G"]
_BY = {"chord": ["alt", "b"]}  # the dialog's By list (dates: Months chosen) or its step
_DOWN, _SPACE, _TAB, _ENTER = _key("down"), _key("space"), _key("tab"), _key("enter")
_PERIODS = ("seconds", "minutes", "hours", "days", "months", "quarters", "years")


def _go_to(cells: str) -> list[Any]:
    """Keys selecting cells apart through Go To (a step's own ``select`` takes one range)."""
    return [{"chord": ["ctrl", "g"]}, {"wait": 1}, cells, _ENTER] if "," in cells else []


def _periods(*chosen: str) -> str:
    """AppleScript's ``periods`` list of :data:`_PERIODS`."""
    return "{" + ", ".join(str(p in chosen).lower() for p in _PERIODS) + "}"


# case -> (its build; each Group Selection: the cells selected, the dialog's keys, AppleScript's
# parameters; the groups' cells typed over)
Act = tuple[str, list[Any], str]
CASES: dict[str, tuple[str, list[Act], dict[str, str]]] = {
    # by hand: two groups in turn, the second of cells apart; the later items first; items apart
    "t_two": ("item", [("A5:A6", [], ""), ("A12,A14", [], "")], {}),
    "t_late_first": ("item", [("A8:A9", [], ""), ("A7,A9", [], "")], {}),
    "t_apart": ("item", [("A4,A7", [], "")], {}),
    "t_named": ("item", [("A5:A6", [], ""), ("A12,A14", [], "")], {"A6": "Zest", "A11": "Fruit"}),
    "t_columns": ("item_columns", [("C4:D4", [], "")], {}),
    "t_blank": ("item", [("A10:A11", [], "")], {}),
    # one item alone (no group made), and after a group; every item; the ribbon's Data > Group
    # (the ``_menu`` cases) on two items and on one
    "t_one": ("item", [("A5", [], "")], {}),
    "t_one_more": ("item", [("A5:A6", [], ""), ("A10", [], "")], {}),
    "t_two_menu": ("item", [("A5:A6", [], "")], {}),
    "t_one_menu": ("item", [("A5", [], "")], {}),
    "t_all": ("item", [("A4:A11", [], "")], {}),
    "n_hand": ("num", [("A4:A6", [], "")], {}),
    "d_hand": ("date", [("A4:A5", [], "")], {}),
    # through the dialog: its choices as it opens, periods, a step of days, bounds typed
    "d_months": ("date", [("A4", [_ENTER], f"periods {_periods('months')}")], {}),
    "d_ymq": ("date", [("A4", [_BY, _DOWN, _SPACE, _DOWN, _SPACE, _ENTER],
                        f"periods {_periods('months', 'quarters', 'years')}")], {}),
    "d_days": ("date", [("A4", [_BY, _SPACE, _key("up"), _SPACE, _TAB, "7", _ENTER],
                         f"by 7 periods {_periods('days')}")], {}),
    "d_fixed": ("date", [("A4", ["1/1/2024", _TAB, _TAB, "12/31/2024", _BY, _SPACE, _DOWN, _SPACE,
                                 _ENTER], f"start 45292 end 45657 periods {_periods('quarters')}")],
                {}),
    "d_columns": ("date_columns", [("B4", [_BY, _DOWN, _DOWN, _SPACE, _ENTER],
                                    f"periods {_periods('months', 'years')}")], {}),
    "d_nested": ("region_date", [("A5", [_BY, _DOWN, _DOWN, _SPACE, _ENTER],
                                  f"periods {_periods('months', 'years')}")], {}),
    "n_step": ("num", [("A4", [_ENTER], "by 10")], {}),
    "n_fixed": ("num", [("A4", ["0", _TAB, _TAB, "60", _BY, "25", _ENTER], "start 0 end 60 by 25")],
                {}),
}  # fmt: skip


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-group-build"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    base(out / "base.xlsx")
    workbooks = []
    kept: set[str] = set()
    for case, (build, acts, names) in CASES.items():
        shutil.copyfile(out / "base.xlsx", out / "files" / f"{case}.xlsx")
        rows, columns = BUILDS[build]
        table: dict[str, Any] = {
            "op": "pivot_table", "source": SOURCE, "destination": "Pivot!A3", "name": "PT",
            "rows": rows, "values": [{"field": "Amount", "function": "sum"}],
        }  # fmt: skip
        if columns:
            table["columns"] = columns
        steps: list[dict[str, Any]] = [{"op": "open"}, table]
        if build not in kept:
            kept.add(build)
            steps.append({"op": "save_as", "name": f"{build}.built.xlsx", "format": "xlsx"})
        steps += [
            {"op": "press_keys", "id": f"{case}__{k + 1}", "sheet": "Pivot",
             "select": cells.split(",")[0], "keys": [
                 *_go_to(cells), *(_MENU if case.endswith("_menu") else [_GROUP]), {"wait": 1},
                 *keys,
             ]}
            for k, (cells, keys, _) in enumerate(acts)
        ]  # fmt: skip
        steps += [
            {"op": "write", "range": f"Pivot!{cell}", "values": [[text]]}
            for cell, text in names.items()
        ]
        steps += [
            {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": f"{case}.xlsx", "steps": steps})
    (out / "base.xlsx").unlink()
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: items grouped as a table is built, by hand and by ranges",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def _case_lines(case: str, saved: Path) -> list[str]:
    """The saved copy's pivot parts, and ``Pivot``'s cells and columns' widths."""
    import xlio

    from capture.pivot_import import records

    if not saved.exists():
        return [f"{case}\tabsent"]
    lines = [f"{case}\t" + "\t".join(row) for row in records(saved.read_bytes())]
    with xlio.open(saved) as book:
        for span in book["Pivot"].columns:
            lines.append(f"{case}\tcol\t{span.min}\t{span.max}\t{span.raw_width}")
    return lines


def record(results: Path) -> Path:
    from capture.enter_accept import scrubbed

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for case, (_, acts, _) in CASES.items():
        for k in range(len(acts)):
            step = steps.get(f"{case}__{k + 1}", {})
            error = step.get("error") or {}
            why = " ".join(str(error.get("message") or "").split())[:160]
            lines.append(f"{case}\tstep\t{k + 1}\t{step.get('status', 'absent')}\t{why}")
        lines += _case_lines(case, results / "artifacts" / f"{case}.win.xlsx")
    BUILT.mkdir(parents=True, exist_ok=True)
    for name in BUILDS:
        scrubbed(results / "artifacts" / f"{name}.built.xlsx", BUILT / f"{name}.xlsx")
    archives.pack(BUILT)
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Each case's table grouped by AppleScript; the copies and the log in ``capture/build``."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def tell(*lines: str) -> str:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        return "ok" if r.returncode == 0 else f"error {' '.join(r.stderr.split())[:160]}"

    tell("activate", "set display alerts to false")
    for case, (build, acts, names) in CASES.items():
        src, saved = CONTAINER / f"{SUITE}_{case}.xlsx", CONTAINER / f"{SUITE}_{case}.mac.xlsx"
        for p in (src, saved):
            p.unlink(missing_ok=True)
        shutil.copyfile(archives.workbook(BUILT / f"{build}.xlsx"), src)
        steps = log["steps"][case] = {}
        steps["open"] = tell(
            f'open workbook workbook file name "{src}" update links do not update links'
        )
        ws = f'worksheet "Pivot" of workbook "{src.name}"'
        for k, (cells, _, given) in enumerate(acts):
            steps[str(k + 1)] = tell(f'group (range "{cells}" of {ws}) {given}'.rstrip())
        for cell, text in names.items():
            steps[cell] = tell(f'set value of range "{cell}" of {ws} to "{text}"')
        steps["save"] = tell(
            f'save workbook as workbook "{src.name}" filename "{saved}" '
            "file format workbook normal file format"
        )
        steps["close"] = tell(f'close workbook "{saved.name}" saving no')
        if saved.exists():
            shutil.copyfile(saved, BUILD / saved.name)
    tell("set display alerts to true")
    (BUILD / f"{SUITE}_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_record(build: Path) -> Path:
    log = json.loads((build / f"{SUITE}_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}, AppleScript's group of the "
        f"cells of the tables of windows/{SUITE}/, then save workbook as"
    ]
    for case, (_, acts, _) in CASES.items():
        steps = log["steps"].get(case, {})
        for k in range(len(acts)):
            lines.append(f"{case}\tstep\t{k + 1}\t{steps.get(str(k + 1), 'absent')}")
        lines += _case_lines(case, build / f"{SUITE}_{case}.mac.xlsx")
    target = ROOT / "tests" / "captures" / f"{SUITE}_mac.tsv"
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
