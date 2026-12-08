"""Which cells Find finds when it looks in formulas, values or notes: ``find_look_in``.

    uv run python -m capture.find_look_in job OUT_DIR          # the Windows job's folder
    uv run python -m capture.find_look_in record RESULTS       # windows/find_look_in.tsv
    uv run python -m capture.find_look_in mac                  # Excel for Mac: drives it
    uv run python -m capture.find_look_in mac-record BUILD     # find_look_in_mac.tsv

Excel is driven only by the job and the ``mac`` action. A workbook built with openpyxl: in A2:A9
1234 under ``#,##0``, ``=A2*2``, ``abc``, a date under ``yyyy-mm-dd``, ``x`` with the note
``find me``, ``="1,"&"234"``, 1234 and ``ABC 1,234``. Each search starts with A1 selected and
goes on Find Next by Find Next, one more time than it is expected to find, so the order and the
wrap show. Windows: the Find dialog by keys (Ctrl+F; Options once; Alt+L and the first letter of
Formulas, Values or Notes; Alt+N and the text; Alt+F; Escape), the selection read after each
step; a search that finds nothing ends on Excel's message (the step fails), so each search is a
workbook of its own, each a copy of the file. Mac: AppleScript's ``find`` and ``find next``
with ``look in``. Recorded per search: the cell after each Find Next, or how the step ended.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
from pathlib import Path
from typing import Any

CELLS: list[tuple[str, Any, str | None]] = [
    ("A2", 1234, "#,##0"),
    ("A3", "=A2*2", None),
    ("A4", "abc", None),
    ("A5", dt.date(2025, 3, 5), "yyyy-mm-dd"),
    ("A6", "x", "note"),
    ("A7", '="1,"&"234"', None),
    ("A8", 1234, None),
    ("A9", "ABC 1,234", None),
]
# search -> (what, look in, Find Next presses)
SEARCHES: dict[str, tuple[str, str, int]] = {
    "comma_values": (",", "values", 4),
    "comma_formulas": (",", "formulas", 3),
    "2468_values": ("2468", "values", 2),
    "2468_formulas": ("2468", "formulas", 1),
    "a2_formulas": ("A2", "formulas", 2),
    "a2_values": ("A2", "values", 1),
    "date_values": ("2025-03", "values", 2),
    "date_formulas": ("2025-03", "formulas", 1),
    "find_notes": ("find", "notes", 2),
    "find_values": ("find", "values", 1),
    "1234_values": ("1234", "values", 2),
    "1234_formulas": ("1234", "formulas", 3),
    "abc_values": ("abc", "values", 3),
    "abc_notes": ("abc", "notes", 1),
}
LETTER = {"formulas": "f", "values": "v", "notes": "n"}


def base(path: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.comments import Comment

    wb = Workbook()
    ws = wb.active
    ws.title = "Find"
    for ref, value, form in CELLS:
        cell = ws[ref]
        cell.value = value
        if isinstance(value, str) and not value.startswith("="):
            cell.data_type = "s"
        if form == "note":
            cell.comment = Comment("find me", "Author")
        elif form:
            cell.number_format = form
    wb.save(path)


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-find-look-in"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for n, (name, (what, look_in, presses)) in enumerate(SEARCHES.items()):
        file = f"find_{n + 1:02d}.xlsx"  # one copy a search: a workbook left open never collides
        base(out / "files" / file)
        steps: list[dict[str, Any]] = [{"op": "open"}]
        for k in range(presses):
            keys: list[Any] = [{"chord": ["ctrl", "f"]}, {"wait": 1.5}]
            if k == 0 and n == 0:
                keys += [{"chord": ["alt", "t"]}, {"wait": 1}]  # Options >>, kept open after
            keys += [
                {"chord": ["alt", "l"]},
                LETTER[look_in],
                {"wait": 0.5},
                {"chord": ["alt", "n"]},
                what,
                {"wait": 0.5},
                {"chord": ["alt", "f"]},
                {"wait": 1.5},
                {"key": "escape"},
                {"wait": 1},
            ]
            step: dict[str, Any] = {"op": "press_keys", "id": f"{name}__{k + 1}", "keys": keys}
            if k == 0:
                step |= {"sheet": "Find", "select": "A1"}
            steps.append(step)
        steps.append({"op": "close", "save": False})
        workbooks.append({"file": file, "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft find: the cells Find Next reaches looking in formulas, values, notes",
        "requires": {"edition": "Microsoft 365"},
        "limits": {"job_seconds": 1800, "step_seconds": 120},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/find_look_in.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}",
        "search\tpress\tfound",
    ]
    for workbook in result["workbooks"]:
        for step in workbook["steps"]:
            sid = step.get("id") or ""
            if "__" not in sid:
                continue
            name, press = sid.split("__")
            got = step.get("result") or {}
            found = got.get("selection") if step.get("status") == "ok" else None
            open_left = got.get("press_keys_left_open") or {}
            title = open_left.get("title") if isinstance(open_left, dict) else None
            text = found or f"{step.get('status')} {title or ''}".strip()
            lines.append(f"{name}\t{press}\t{str(text).replace('$', '')}")
    target = ROOT / "tests" / "captures" / "windows" / "find_look_in.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Each search by AppleScript's ``find``/``find next``; the log into ``capture/build``."""
    import subprocess

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    src = CONTAINER / "find.xlsx"
    src.unlink(missing_ok=True)
    base(src)
    log: dict[str, Any] = {"excel": excel_version(), "found": {}, "steps": {}}

    def tell(*lines: str) -> subprocess.CompletedProcess[str]:
        return osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")

    r = tell(
        "activate",
        "set display alerts to false",
        f'open workbook workbook file name "{src}" update links do not update links',
    )
    log["steps"]["open"] = f"{r.returncode} {r.stderr.strip()[:160]}"
    ws = f'worksheet "Find" of workbook "{src.name}"'
    for name, (what, look_in, presses) in SEARCHES.items():
        look = {"formulas": "formulas", "values": "values", "notes": "comments"}[look_in]
        script = [
            f'set r to find (range "A1:A9" of {ws}) what "{what}" after (range "A1" of {ws}) '
            f"look in {look} look at part search order by rows match case false",
            'set out to ""',
            f"repeat {presses} times",
            "if r is missing value then exit repeat",
            'set out to out & (get address r without row absolute and column absolute) & " "',
            f'set r to find next (range "A1:A9" of {ws}) after r',
            "end repeat",
            "return out",
        ]
        r = tell(*script)
        log["found"][name] = r.stdout.strip() if r.returncode == 0 else f"error {r.stderr[:120]}"
    tell(f'close workbook "{src.name}" saving no', "set display alerts to true")
    (BUILD / "find_look_in_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["found"], indent=1))


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "find_look_in_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/find_look_in.py mac; Excel for Mac {log['excel']}, AppleScript's find "
        "and find next",
        "search\tpress\tfound",
    ]
    for name, found in log["found"].items():
        cells = found.split() if not found.startswith("error") else [" ".join(found.split())]
        for k, cell in enumerate(cells or ["none"], start=1):
            lines.append(f"{name}\t{k}\t{cell}")
    target = ROOT / "tests" / "captures" / "find_look_in_mac.tsv"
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
