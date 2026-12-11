"""The widths Excel fits a pivot table's columns to under its display options:
``pivot_display_widths``.

    uv run python -m capture.pivot_display_widths job OUT_DIR         # the Windows job's folder
    uv run python -m capture.pivot_display_widths record RESULTS      # windows/<suite>.tsv
    uv run python -m capture.pivot_display_widths mac                 # Excel for Mac: drives it
    uv run python -m capture.pivot_display_widths mac-record BUILD    # <suite>_mac.tsv

Excel is driven only by the job and the ``mac`` action. Each workbook is one of capture
``pivot_label_widths``'s (``windows/pivot_label_widths/<font>.xlsx``, a table a case, saved by
Excel), every table given one option in its part (:data:`OPTIONS`): "When in compact form indent row
labels" at 0, 2 or 5 characters, "Show expand/collapse buttons" off, "Display field captions and
filter drop downs" off. As there, every column is then set :data:`WIDE` wide, a value of each source
changed and each table refreshed (``set_size``, ``write``, ``refresh_pivot``; AppleScript on the
Mac), and a copy saved. Operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
Recorded per option, font and case: each step's refusal, and the width of each column from the
table's first, as stored (``default``: no width of its own).
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import zipfile
from pathlib import Path
from typing import Any

from capture import archives
from capture.pivot_label_widths import CASES as ALL
from capture.pivot_label_widths import KEPT, WIDE, changed, column, first, spread, widths

ROOT = Path(__file__).resolve().parents[1]
SUITE = "pivot_display_widths"
FONTS = ("calibri11", "arial10")
OPTIONS: dict[str, tuple[str, str]] = {
    "indent_0": ("indent", "127"),  # the file's is one less, and 127 for none
    "indent_2": ("indent", "1"),
    "indent_5": ("indent", "4"),
    "no_buttons": ("showDrill", "0"),
    "no_headers": ("showHeaders", "0"),
}
CASES = [c for c in ALL if not c.startswith("g_")]
BOOKS = [(option, font) for option in OPTIONS for font in FONTS]


def base(path: Path, option: str, font: str) -> None:
    """The kept workbook of ``font`` with ``option`` in every table's part."""
    name, value = OPTIONS[option]
    source = archives.workbook(KEPT / f"{font}.xlsx")
    with zipfile.ZipFile(source) as src, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            data = src.read(info)
            if info.filename.startswith("xl/pivotTables/pivotTable"):
                text = data.decode("utf-8")
                head = re.search(r"<pivotTableDefinition\b[^>]*>", text)
                assert head is not None
                made = re.sub(rf'\s{name}="[^"]*"', "", head[0])
                made = made.replace(' name="', f' {name}="{value}" name="', 1)
                data = text.replace(head[0], made, 1).encode("utf-8")
            dst.writestr(info, data)


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-display-widths"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for option, font in BOOKS:
        name = f"{option}_{font}"
        base(out / "files" / f"{name}.xlsx", option, font)
        steps: list[dict[str, Any]] = [{"op": "open"}]
        steps += [
            {"op": "set_size", "columns": f"Pivot!{spread(case)}", "width": WIDE} for case in CASES
        ]
        steps += [
            {"op": "write", "range": f"Data!{changed(case)}", "values": [[2]]} for case in CASES
        ]
        steps += [{"op": "refresh_pivot", "id": f"{name}__{case}", "pivot": case} for case in CASES]
        steps.append({"op": "save_as", "name": f"{name}.win.xlsx", "format": "xlsx"})
        steps.append({"op": "close", "save": False})
        workbooks.append({"file": f"{name}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: the widths Excel fits under the display options",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def _lines(option: str, font: str, saved: Path) -> list[str]:
    if not saved.exists():
        return [f"{option}\t{font}\tabsent"]
    found = widths(saved)
    return [f"{option}\t{font}\t{case}\t{line}" for case in CASES for line in found[case]]


def record(results: Path) -> Path:
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}",
        "# option, font, case, the table's column, width as stored",
    ]
    for (option, font), workbook in zip(BOOKS, result["workbooks"], strict=True):
        for step in workbook["steps"]:
            if step["status"] != "ok":
                why = " ".join(str((step.get("error") or {}).get("message")).split())[:160]
                lines.append(f"{option}\t{font}\tstep\t{step.get('id')}\t{step['status']}\t{why}")
        lines += _lines(option, font, results / "artifacts" / f"{option}_{font}.win.xlsx")
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Each workbook's tables refreshed; the copies and the log in ``capture/build``."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def tell(*lines: str) -> str:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        return "ok" if r.returncode == 0 else f"error {' '.join(r.stderr.split())[:160]}"

    tell("activate", "set display alerts to false")
    for option, font in BOOKS:
        name = f"{option}_{font}"
        src, saved = CONTAINER / f"{SUITE}_{name}.xlsx", CONTAINER / f"{SUITE}_{name}.mac.xlsx"
        for p in (src, saved):
            p.unlink(missing_ok=True)
        base(src, option, font)
        steps = log["steps"][name] = {}
        steps["open"] = tell(
            f'open workbook workbook file name "{src}" update links do not update links'
        )
        book = f'workbook "{src.name}"'
        for case in CASES:
            across = f"{column(first(case))}1:{column(first(case) + 6)}1"
            wide = (f'column width of (entire column of range "{across}" of worksheet "Pivot" of '
                    f"{book})")  # fmt: skip
            steps[f"{case} wide"] = tell(
                f"set {wide} to {WIDE}", f'if ({wide}) is not {WIDE} then error "not set"'
            )
            cell = f'value of range "{changed(case)}" of worksheet "Data" of {book}'
            steps[f"{case} value"] = tell(
                f"set {cell} to 3", f'if ({cell}) is not 3 then error "not set"'
            )
            steps[case] = tell(
                f'refresh table (pivot table "{case}" of worksheet "Pivot" of {book})'
            )
        steps["save"] = tell(
            f'save workbook as {book} filename "{saved}" file format workbook normal file format'
        )
        steps["close"] = tell(f'close workbook "{saved.name}" saving no')
        if saved.exists():
            shutil.copyfile(saved, BUILD / saved.name)
    tell("set display alerts to true")
    (BUILD / f"{SUITE}_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps({f: {k: v for k, v in s.items() if v != "ok"}
                      for f, s in log["steps"].items()}))  # fmt: skip


def mac_record(build: Path) -> Path:
    log = json.loads((build / f"{SUITE}_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}, each table's columns set wide, "
        "a value changed and the table refreshed, AppleScript",
        "# option, font, case, the table's column, width as stored",
    ]
    for option, font in BOOKS:
        steps = log["steps"].get(f"{option}_{font}", {})
        lines += [f"{option}\t{font}\tstep\t{k}\t{v}" for k, v in steps.items() if v != "ok"]
        lines += _lines(option, font, build / f"{SUITE}_{option}_{font}.mac.xlsx")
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
