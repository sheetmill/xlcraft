"""The number format a value field takes with each Show Values As form: ``pivot_show_as_formats``.

    uv run python -m capture.pivot_show_as_formats job OUT_DIR        # the Windows job's folder
    uv run python -m capture.pivot_show_as_formats record RESULTS     # windows/<suite>.tsv and the
                                                                      # workbook Excel saved
    uv run python -m capture.pivot_show_as_formats mac                # Excel for Mac: drives it
    uv run python -m capture.pivot_show_as_formats mac-record BUILD   # <suite>_mac.tsv

Excel is driven only by the job and the ``mac`` action. The workbook is xlio's
``pivot_build_options`` ``source_format`` base (``Data!A1:D9``: Region, Product, Amount shown as
``#,##0``, Units shown as General). The job builds a pivot table per case of :data:`CASES` on
sheet ``Pivot`` (the job format's ``pivot_table``: Region on the rows, Product on the columns, a
sum), each :data:`STEP` rows under the one before, and applies the case's settings through the
object model in the order given (``pivot_settings``: ``PivotField.Calculation``, ``.BaseField``,
``.BaseItem``, ``.NumberFormat``), operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
The saved copy is kept, without names and paths, as ``windows/pivot_show_as_formats.xlsx``; on the
Mac that copy is opened, every table refreshed through AppleScript (``refresh table``) and a copy
saved. Recorded per case: the setting's status and result, the table's ``dataField`` element and
the number format of each of its value cells.
"""

from __future__ import annotations

import argparse
import datetime as dt
import io
import json
import re
import shutil
import zipfile
from pathlib import Path
from typing import Any

from capture import archives

ROOT = Path(__file__).resolve().parents[1]
SUITE = "pivot_show_as_formats"
BASE = archives.workbook(
    ROOT / "tests/captures/xlio/files/pivot_build_options/source_format.base.xlsx"
)
SAVED = ROOT / "tests/captures/windows" / f"{SUITE}.xlsx"
STEP = 12
PREVIOUS = {"base_field": "Region", "base_item": "(previous)"}
REGION = {"base_field": "Region"}
# a form -> the base field and item it is given
FORMS: dict[str, dict[str, str]] = {
    "percent_of_total": {},
    "percent_of_row": {},
    "percent_of_column": {},
    "percent_of": PREVIOUS,
    "percent_difference_from": PREVIOUS,
    "percent_of_parent_row": {},
    "percent_of_parent_column": {},
    "percent_of_parent": REGION,
    "percent_running_total": REGION,
    "difference_from": PREVIOUS,
    "running_total": REGION,
    "rank_ascending": REGION,
    "rank_descending": REGION,
    "index": {},
}
# case -> (the field summed, its settings one by one)
CASES: dict[str, tuple[str, list[dict[str, str]]]] = {
    "plain_general": ("Units", []),
    "plain_source": ("Amount", []),
    **{form: ("Units", [{"calculation": form, **more}]) for form, more in FORMS.items()},
    # the source column's own format beside a percentage, and beside a form that is none
    "source_percent_of_row": ("Amount", [{"calculation": "percent_of_row"}]),
    "source_difference_from": ("Amount", [{"calculation": "difference_from", **PREVIOUS}]),
    # a format given before the form, and after it
    "format_first": ("Units", [{"number_format": "0.000"}, {"calculation": "percent_of_row"}]),
    "format_after": ("Units", [{"calculation": "percent_of_row"}, {"number_format": "0.000"}]),
}


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-show-as-formats"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    shutil.copyfile(BASE, out / "files" / f"{SUITE}.xlsx")
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for k, (case, (field, settings)) in enumerate(CASES.items()):
        steps.append({
            "op": "pivot_table", "source": "Data!A1:D9", "destination": f"Pivot!A{3 + k * STEP}",
            "name": case, "rows": ["Region"], "columns": ["Product"],
            "values": [{"field": field, "function": "sum"}],
        })  # fmt: skip
        if settings:
            steps.append({
                "op": "pivot_settings", "id": case, "pivot": case,
                "settings": [{"data_field": f"Sum of {field}", **s} for s in settings],
            })  # fmt: skip
    steps += [
        {"op": "save_as", "name": f"{SUITE}.win.xlsx", "format": "xlsx"},
        {"op": "close", "save": False},
    ]
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: the number format each Show Values As form gives",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"file": f"{SUITE}.xlsx", "steps": steps}],
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def tables(data: bytes) -> dict[str, list[str]]:
    """Each pivot table's ``dataField`` elements and its value cells' number formats, by name."""
    import xlio

    out = {}
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for name in sorted(z.namelist()):
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", name):
                text = z.read(name).decode()
                head = re.search(r'<pivotTableDefinition\b[^>]*\sname="([^"]*)"', text)
                assert head is not None
                out[head[1]] = [f"dataField\t{m}" for m in re.findall(r"<dataField\b[^>]*>", text)]
    with xlio.open(io.BytesIO(data)) as book:
        formats = book.styles.cell_formats
        cells = list(book["Pivot"].cells())
        for k, case in enumerate(CASES):
            top = 3 + k * STEP
            for c in cells:
                if top + 2 <= c.row < top + STEP and c.column > 1:
                    xf = formats[c.style]
                    out.setdefault(case, []).append(
                        f"cell\t{c.column},{c.row - top}\t{c.value!r}\t"
                        f"{xf.number_format_id}:{xf.number_format or ''}"
                    )
    return out


def record(results: Path) -> Path:
    from capture.enter_accept import scrubbed

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    saved = results / "artifacts" / f"{SUITE}.win.xlsx"
    found = tables(saved.read_bytes())
    for case, (_, settings) in CASES.items():
        if settings:
            step = steps.get(case, {})
            error = step.get("error") or {}
            why = str(error.get("description") or error.get("message") or "")[:160]
            got = json.dumps(step.get("result"), sort_keys=True)
            lines.append(f"{case}\tstep\t{step.get('status', 'absent')}\t{why}\t{got}")
        lines += [f"{case}\t{line}" for line in found.get(case, ["absent"])]
    scrubbed(saved, SAVED)
    target = SAVED.with_suffix(".tsv")
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Every table of the committed workbook refreshed; the copy and log in ``capture/build``."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def tell(*lines: str) -> str:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        return "ok" if r.returncode == 0 else f"error {' '.join(r.stderr.split())[:160]}"

    src, saved = CONTAINER / f"{SUITE}.xlsx", CONTAINER / f"{SUITE}.mac.xlsx"
    for p in (src, saved):
        p.unlink(missing_ok=True)
    shutil.copyfile(SAVED, src)
    tell("activate", "set display alerts to false")
    steps = log["steps"]
    steps["open"] = tell(
        f'open workbook workbook file name "{src}" update links do not update links'
    )
    ws = f'worksheet "Pivot" of workbook "{src.name}"'
    for case in CASES:
        steps[case] = tell(f'refresh table (pivot table "{case}" of {ws})')
    steps["save"] = tell(
        f'save workbook as workbook "{src.name}" filename "{saved}" '
        "file format workbook normal file format"
    )
    steps["close"] = tell(f'close workbook "{saved.name}" saving no')
    tell("set display alerts to true")
    if saved.exists():
        shutil.copyfile(saved, BUILD / saved.name)
    (BUILD / f"{SUITE}_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(steps, indent=1))


def mac_record(build: Path) -> Path:
    log = json.loads((build / f"{SUITE}_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}, AppleScript's refresh table of "
        f"each pivot table of windows/{SUITE}.xlsx, then save workbook as"
    ]
    found = tables((build / f"{SUITE}.mac.xlsx").read_bytes())
    for case in CASES:
        lines.append(f"{case}\tstep\t{log['steps'].get(case, 'absent')}")
        lines += [f"{case}\t{line}" for line in found.get(case, ["absent"])]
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
