"""The records a pivot table keeps of a source that ends below its data: ``pivot_whole_columns``.

    uv run python -m capture.pivot_whole_columns job OUT_DIR         # the Windows job's folder
    uv run python -m capture.pivot_whole_columns record RESULTS      # windows/<suite>.tsv
    uv run python -m capture.pivot_whole_columns mac                 # Excel for Mac: drives it
    uv run python -m capture.pivot_whole_columns mac-record BUILD    # <suite>_mac.tsv

Excel is driven only by the job and the ``mac`` action. Every workbook is :func:`base`'s: ``Data``,
Region and Amount in A1:B21 (20 records), with what :data:`CASES` adds, and an empty sheet
``Pivot``. Each case is a list of acts, a copy saved after each: a pivot table built over a range
(Windows: the object model, ``pivot_table``, the sum of Amount by Region), or over the cells
selected as a person builds one, Insert > PivotTable taken as it opens (``dialog``: an empty table;
with a name typed in its place, ``named``), cells written, cleared, formatted, a row's height set,
and a refresh. On the Mac every table is built by the Data menu's command, through System Events,
and refreshed by AppleScript. Operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
Recorded per act: its status; the source sheet's ``dimension``; the cache's source, its
``recordCount`` and the records there are, the last two of them, each field's ``sharedItems`` and
items; and the table's range and cells.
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

ROOT = Path(__file__).resolve().parents[1]
SUITE = "pivot_whole_columns"
WHOLE = "A1:B1048576"
NAME = "Both"
_WAIT = {"wait": 1}
_ENTER = {"key": "enter"}
_OPEN = [{"key": "alt"}, _WAIT, "n", _WAIT, "v", _WAIT, "t", {"wait": 3}]
Act = tuple[Any, ...]
_ROWS = ("write", "A22:B23", [["East", 100], ["South", 200]])
_BUILT: list[Act] = [("model", WHOLE), ("refresh",)]
# case -> (what the workbook has beside the records, the acts)
CASES: dict[str, tuple[str, list[Act]]] = {
    "plain": ("", [*_BUILT, _ROWS, ("refresh",)]),
    "shrunk": ("", [("model", WHOLE), ("clear", "A20:B21", "contents"), ("refresh",)]),
    "dialog": ("", [("dialog", "A:B"), ("refresh",), _ROWS, ("refresh",)]),
    "named": ("", [("named", "D5")]),
    "below": ("", [("model", "A1:B30"), ("refresh",), _ROWS, ("refresh",)]),
    "below_elsewhere": ("elsewhere", [("model", "A1:B30")]),
    "to_65536": ("", [("model", "A1:B65536")]),
    "from_row_3": ("lower", [("model", "A3:B1048576"), ("refresh",)]),
    "uneven": ("uneven", _BUILT),
    "elsewhere": ("elsewhere", _BUILT),
    "elsewhere_filled": ("elsewhere_filled", _BUILT),
    "filled": ("filled", _BUILT),
    "column_filled": ("column_filled", _BUILT),
    "height": ("height", _BUILT),
    "row_filled": ("row_filled", _BUILT),
    "table": ("table", [("dialog", "A1:B30"), ("refresh",)]),  # its last nine rows empty
    "empty_text": ("empty_text", _BUILT),
    "cleared": ("", [("write", "A35:A35", [[5]]), ("clear", "A35", "contents"), *_BUILT]),
    "filled_after": ("", [("model", WHOLE), ("fill", "A30"), ("refresh",)]),
}
MAC = [c for c in CASES if c != "named"]


def base(extra: str, path: Path) -> None:
    """The workbook of a case, by what it has beside the records."""
    import xlcraft

    regions = ("East", "West", "North")
    rows = [[regions[k % 3], k + 1] for k in range(20)]
    if extra == "uneven":
        rows = [[r, n if n < 15 else None] for r, n in rows]
    with xlcraft.new(platform="windows") as book:
        book.rename_sheet("Sheet1", "Data")
        sheet = book["Data"]
        top = 3 if extra == "lower" else 1
        sheet.set_values(f"A{top}", [["Region", "Amount"], *rows])
        if extra == "elsewhere":
            sheet.set("D40", 1)
        elif extra == "elsewhere_filled":
            sheet.format("D40", fill="#FFFF00")
        elif extra == "filled":
            sheet.format("A30", fill="#FFFF00")
        elif extra == "column_filled":
            sheet.format("A:A", fill="#FFFF00")
        elif extra == "table":
            sheet.add_table("A1:B30", name="Sales")
        elif extra == "row_filled":
            sheet.format("40:40", fill="#FFFF00")
        elif extra == "height":
            sheet.set_row_height(50, 30)
        elif extra == "empty_text":
            sheet.set_formula("A30", '=""')
        book.create_sheet("Pivot")
        book.define_name(NAME, "=Data!$A:$B")
        book.save(path)


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-whole-columns"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for case, (extra, acts) in CASES.items():
        base(extra, out / "files" / f"{case}.xlsx")
        steps: list[dict[str, Any]] = [{"op": "open"}]
        for k, act in enumerate(acts, start=1):
            step: dict[str, Any] = {"id": f"{case}__{k}"}
            if act[0] == "model":
                step |= {"op": "pivot_table", "source": f"Data!{act[1]}",
                         "destination": "Pivot!A3", "name": "PT", "rows": ["Region"],
                         "values": [{"field": "Amount", "function": "sum"}]}  # fmt: skip
            elif act[0] == "dialog":
                step |= {"op": "press_keys", "sheet": "Data", "select": act[1],
                         "keys": [*_OPEN, _ENTER, {"wait": 4}]}  # fmt: skip
            elif act[0] == "named":
                step |= {"op": "press_keys", "sheet": "Data", "select": act[1],
                         "keys": [*_OPEN, NAME, _WAIT, _ENTER, {"wait": 4}]}  # fmt: skip
            elif act[0] == "write":
                step |= {"op": "write", "range": f"Data!{act[1]}", "values": act[2]}
            elif act[0] == "clear":
                step |= {"op": "clear", "range": f"Data!{act[1]}", "what": act[2]}
            elif act[0] == "fill":
                step |= {"op": "format", "range": f"Data!{act[1]}",
                         "interior": {"pattern": 18}}  # fmt: skip
            else:
                dialog = any(a[0] == "dialog" for a in acts)
                step |= {"op": "refresh_pivot", "pivot": "PivotTable1" if dialog else "PT"}
            steps.append(step)
            steps.append({"op": "save_as", "name": f"{case}__{k}.win.xlsx", "format": "xlsx"})
        steps.append({"op": "close", "save": False})
        workbooks.append({"file": f"{case}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: the records kept of a source that ends below its data",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def _attributes(text: str) -> dict[str, str]:
    return dict(re.findall(r'([\w:]+)="([^"]*)"', text))


def _part(parts: dict[str, str], folder: str) -> str:
    """The one part of a folder; ``""`` for none."""
    found = [t for n, t in parts.items() if re.fullmatch(rf"xl/{folder}\d+\.xml", n)]
    assert len(found) <= 1
    return found[0] if found else ""


def saved(path: Path) -> list[str]:
    """What a saved copy holds, as the module says."""
    import xlio

    if not path.exists():
        return ["absent"]
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n).decode("utf-8") for n in z.namelist() if n.endswith(".xml")}
    with xlio.open(path) as book:
        cells = {s.name: [c for c in s.cells() if c.value is not None] for s in book}
        data = parts[book.sheet("Data").part.lstrip("/")]
    found = re.search(r"<dimension[^>]*>", data)
    lines = [f"dimension\t{_attributes(found[0])['ref'] if found else ''}"]
    cache = _part(parts, "pivotCache/pivotCacheDefinition")
    if not cache:
        return lines
    found = re.search(r"<worksheetSource\b[^>]*>", cache)
    source = _attributes(found[0]) if found else {}
    records = re.findall(
        r"<r>(.*?)</r>|<r/>", _part(parts, "pivotCache/pivotCacheRecords"), flags=re.S
    )
    head = _attributes(cache[: cache.index("<cacheSource")])
    lines.append(
        f"cache\t{json.dumps(source, sort_keys=True)}\t{head.get('recordCount')}\t{len(records)}\t"
        + " ".join(f"[{r}]" for r in records[-2:])
    )
    for tag, body in re.findall(r"<cacheField\b([^>]*)>(.*?)</cacheField>", cache, flags=re.S):
        lines.append(f"field\t{_attributes(tag)['name']}\t{body}")
    table = re.search(r"<location\b[^>]*>", _part(parts, "pivotTables/pivotTable"))
    box = _attributes(table[0])["ref"] if table else ""
    rows: dict[int, list[str]] = {}
    for name, held in cells.items():
        for cell in held if name != "Data" else ():
            rows.setdefault(cell.row, []).append(str(cell.value))
    lines.append(f"table\t{box}\t{'; '.join(' '.join(rows[r]) for r in sorted(rows))}")
    return lines


def _said(act: Act) -> str:
    return " ".join(str(a) for a in act)


def record(results: Path) -> Path:
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for case, (_, acts) in CASES.items():
        for k, act in enumerate(acts, start=1):
            step = steps.get(f"{case}__{k}", {})
            why = " ".join(str((step.get("error") or {}).get("message") or "").split())[:160]
            at = f"{case}\t{k}\t{_said(act)}"
            lines.append(f"{at}\tstep\t{step.get('status', 'absent')}\t{why}")
            lines += [
                f"{at}\t{x}" for x in saved(results / "artifacts" / f"{case}__{k}.win.xlsx")
            ]  # fmt: skip
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Run every case of :data:`MAC` in Excel for Mac; the copies and the log in
    ``capture/build``."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript
    from xlcraft._refs import address, cell_position

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def tell(*lines: str) -> str:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        out = " ".join(r.stdout.split())
        return f"ok {out}" if r.returncode == 0 else f"error {' '.join(r.stderr.split())[:160]}"

    def person(*lines: str) -> str:
        r = osascript(
            'tell application "System Events" to tell process "Microsoft Excel"\n'
            + "\n".join(lines) + "\nend tell"
        )  # fmt: skip
        out = " ".join(r.stdout.split())[:400]
        return f"ok {out}".strip() if r.returncode == 0 else f"error {r.stderr.strip()[:160]}"

    tell("activate", "set display alerts to false")
    for case in MAC:
        extra, acts = CASES[case]
        src = CONTAINER / f"{SUITE}_{case}.xlsx"
        src.unlink(missing_ok=True)
        base(extra, src)
        steps = log["steps"][case] = []
        steps.append({"act": "open", "said": tell(
            f'open workbook workbook file name "{src}" update links do not update links'
        )})  # fmt: skip
        name, home = src.name, ""
        for k, act in enumerate(acts, start=1):
            data = f'worksheet "Data" of workbook "{name}"'
            if act[0] in ("model", "dialog"):
                said = tell("activate", f"activate object {data}",
                            f'select range "{act[1]}" of {data}', "delay 0.5")  # fmt: skip
                said += "; menu " + person(
                    'set found to (first menu item of menu "Data" of menu bar 1 '
                    'whose name contains "PivotTable")',
                    "click found", "delay 3", "set seen to name of windows",
                    "key code 36", "delay 4", "return seen",
                )  # fmt: skip
                home = tell("return name of active sheet").removeprefix("ok ")
            elif act[0] == "write":
                row, column = cell_position(act[1].partition(":")[0])
                said = "; ".join(
                    tell(
                        f'set value of range "{address(row + r, column + c)}" of {data} to '
                        f"{json.dumps(v)}"
                    )
                    for r, values in enumerate(act[2])
                    for c, v in enumerate(values)
                )
            elif act[0] == "clear":
                said = tell(f'clear contents (range "{act[1]}" of {data})')
            elif act[0] == "fill":
                said = tell(f'set color of interior object of range "{act[1]}" of {data} to '
                            "{255, 255, 0}")  # fmt: skip
            else:
                said = tell(f'refresh table (pivot table 1 of worksheet "{home}" of '
                            f'workbook "{name}")', "delay 1")  # fmt: skip
            saved_to = CONTAINER / f"{SUITE}_{case}__{k}.mac.xlsx"
            saved_to.unlink(missing_ok=True)
            kept = tell(
                f'save workbook as workbook "{name}" filename "{saved_to}" '
                "file format workbook normal file format")  # fmt: skip
            if saved_to.exists():
                name = saved_to.name
                shutil.copyfile(saved_to, BUILD / name)
            steps.append({"act": _said(act), "said": said, "save": kept})
        steps.append({"act": "close", "said": tell(f'close workbook "{name}" saving no')})
    tell("set display alerts to true")
    (BUILD / f"{SUITE}_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1)[:4000])


def mac_record(build: Path) -> Path:
    log = json.loads((build / f"{SUITE}_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}, the Data menu's PivotTable "
        "command through System Events and AppleScript, then save workbook as"
    ]
    for case in MAC:
        for k, step in enumerate(log["steps"][case][1:-1], start=1):
            at = f"{case}\t{k}\t{step['act']}"
            lines.append(f"{at}\tstep\t{'error' if 'error' in step['said'] else 'ok'}\t")
            lines += [f"{at}\t{x}" for x in saved(build / f"{SUITE}_{case}__{k}.mac.xlsx")]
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
