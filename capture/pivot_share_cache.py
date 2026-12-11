"""Whether a second pivot table over a source shares the first's cache: ``pivot_share_cache``.

    uv run python -m capture.pivot_share_cache job OUT_DIR         # the Windows job's folder
    uv run python -m capture.pivot_share_cache record RESULTS      # windows/<suite>.tsv
    uv run python -m capture.pivot_share_cache mac                 # Excel for Mac: drives it
    uv run python -m capture.pivot_share_cache mac-record BUILD    # <suite>_mac.tsv

Excel is driven only by the job and the ``mac`` action. Each case opens a workbook of its own
(``pivot_group_build``'s source, or the same as a table ``Sales``) and makes pivot tables one after
the other as a person does: the source selected, Insert > PivotTable, the dialog taken as it opens
(Enter: an empty pivot table on a new sheet). Windows: the job format's ``press_keys`` (Alt, N, V,
T); the Mac: the Data menu's command, through System Events. Between the two, a case may change a
value of the source, or group the first table's dates (that table built by the object model,
``tests/captures/windows/pivot_group_build/date.xlsx`` on the Mac). ``model_*`` (Windows) makes both
by the object model (``pivot_table``). Operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
Recorded per case: each step's status; each cache of the saved copy: its number in the workbook,
its source, its fields with what groups them, and its records' count and first Amount; and each
pivot table with the number of its cache.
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
from capture.pivot_group_build import SOURCE, base

ROOT = Path(__file__).resolve().parents[1]
SUITE = "pivot_share_cache"
GROUPED = archives.workbook(ROOT / "tests/captures/windows/pivot_group_build/date.xlsx")
_WAIT = {"wait": 1}
_ENTER = {"key": "enter"}
_INSERT = [{"key": "alt"}, _WAIT, "n", _WAIT, "v", _WAIT, "t", {"wait": 3}, _ENTER, {"wait": 4}]
_GROUP = [{"chord": ["alt", "shift", "right"]}, _WAIT, _ENTER, _WAIT]
# acts: ("dialog", the cells selected), ("write", a cell, a number), ("model", the table's cell),
# ("group",): the first table's dates by months, through the Grouping dialog as it opens
Act = tuple[Any, ...]
WHOLE = "A1:E13"
CASES: dict[str, tuple[str, list[Act]]] = {
    "range": ("range", [("dialog", WHOLE), ("dialog", WHOLE)]),
    "range_one_cell": ("range", [("dialog", "B3"), ("dialog", "D7")]),  # Excel takes the region
    "other_range": ("range", [("dialog", WHOLE), ("dialog", "A1:E9")]),
    "changed": ("range", [("dialog", WHOLE), ("write", "E2", 7777), ("dialog", WHOLE)]),
    "table": ("table", [("dialog", "B3"), ("dialog", "D7")]),
    "table_changed": ("table", [("dialog", "B3"), ("write", "E2", 7777), ("dialog", "D7")]),
    "grouped": ("range", [("model", "Pivot!A3"), ("group",), ("dialog", WHOLE)]),
    "model_twice": ("range", [("model", "Pivot!A3"), ("model", "Pivot!H3")]),
}
MAC = [c for c in CASES if c != "model_twice"]


def _base(kind: str, path: Path) -> None:
    import xlcraft

    base(path)
    if kind == "table":
        with xlcraft.open(path) as book:
            book["Data"].add_table("A1:E13", name="Sales")
            book.save(path, recalculate="off")


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-share-cache"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for case, (kind, acts) in CASES.items():
        _base(kind, out / "files" / f"{case}.xlsx")
        steps: list[dict[str, Any]] = [{"op": "open"}]
        for k, act in enumerate(acts, start=1):
            step: dict[str, Any] = {"id": f"{case}__{k}"}
            if act[0] == "dialog":
                step |= {"op": "press_keys", "sheet": "Data", "select": act[1], "keys": _INSERT}
            elif act[0] == "write":
                step |= {"op": "write", "range": f"Data!{act[1]}", "values": [[act[2]]]}
            elif act[0] == "model":
                step |= {"op": "pivot_table", "source": SOURCE, "destination": act[1],
                         "name": f"PT{k}", "rows": ["Date"],
                         "values": [{"field": "Amount", "function": "sum"}]}  # fmt: skip
            else:
                step |= {"op": "press_keys", "sheet": "Pivot", "select": "A4", "keys": _GROUP}
            steps.append(step)
        steps += [
            {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": f"{case}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: whether a second one over a source shares the cache",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def caches(path: Path) -> list[str]:
    """The saved copy's pivot caches and tables, as the module says."""
    if not path.exists():
        return ["absent"]
    with zipfile.ZipFile(path) as z:
        parts = {
            n: z.read(n).decode("utf-8") for n in z.namelist() if n.endswith((".xml", ".rels"))
        }

    def attributes(text: str) -> dict[str, str]:
        return dict(re.findall(r'([\w:]+)="([^"]*)"', text))

    rels = {
        a["Id"]: a["Target"].rpartition("/")[2]
        for m in re.findall(r"<Relationship\b[^>]*>", parts["xl/_rels/workbook.xml.rels"])
        for a in [attributes(m)]
    }
    lines = []
    for m in re.findall(r"<pivotCache\b[^>]*>", parts["xl/workbook.xml"]):
        a = attributes(m)
        name = rels[a["r:id"]]
        text = parts[f"xl/pivotCache/{name}"]
        found = re.search(r"<worksheetSource\b[^>]*>", text)
        source = attributes(found[0]) if found else {}
        fields = []
        for tag, body in re.findall(
            r"<cacheField\b([^>]*?)(?:/>|>(.*?)</cacheField>)", text, flags=re.S
        ):
            group = re.search(r'<fieldGroup\b[^>]*?(?:par|base)="\d+"', body)
            fields.append(attributes(tag)["name"] + (" (grouped)" if group else ""))
        records = parts.get(f"xl/pivotCache/{name.replace('Definition', 'Records')}", "")
        first = re.search(r"<r>(.*?)</r>", records, re.S)
        amount = re.findall(r'<n v="([^"]*)"/>', first[1])[-1:] if first else []
        where = source.get("name") or f"{source.get('sheet')}!{source.get('ref')}"
        count = attributes(text[: text.index("<cacheSource")]).get("recordCount")
        lines.append(f"cache\t{a['cacheId']}\t{where}\t{'; '.join(fields)}\t{count}\t"
                     f"{amount[0] if amount else ''}")  # fmt: skip
    for name in sorted(n for n in parts if re.fullmatch(r"xl/pivotTables/\w+\.xml", n)):
        a = attributes(re.search(r"<pivotTableDefinition\b[^>]*>", parts[name])[0])  # type: ignore[index]
        lines.append(f"table\t{a['name']}\t{a['cacheId']}")
    return lines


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
            lines.append(f"{case}\tstep\t{act[0]}\t{step.get('status', 'absent')}\t{why}")
        found = caches(results / "artifacts" / f"{case}.win.xlsx")
        lines += [f"{case}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Run every case of :data:`MAC` in Excel for Mac; the copies and the log in
    ``capture/build``."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def tell(*lines: str) -> str:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        return "ok" if r.returncode == 0 else f"error {' '.join(r.stderr.split())[:160]}"

    def person(*lines: str) -> str:
        r = osascript(
            'tell application "System Events" to tell process "Microsoft Excel"\n'
            + "\n".join(lines) + "\nend tell"
        )  # fmt: skip
        out = " ".join(r.stdout.split())[:400]
        return f"ok {out}".strip() if r.returncode == 0 else f"error {r.stderr.strip()[:160]}"

    tell("activate", "set display alerts to false")
    for case in MAC:
        kind, acts = CASES[case]
        src, saved = CONTAINER / f"{SUITE}_{case}.xlsx", CONTAINER / f"{SUITE}_{case}.mac.xlsx"
        for p in (src, saved):
            p.unlink(missing_ok=True)
        if acts[0][0] == "model":
            shutil.copyfile(GROUPED, src)
        else:
            _base(kind, src)
        steps = log["steps"][case] = []
        steps.append("open " + tell(
            f'open workbook workbook file name "{src}" update links do not update links'
        ))  # fmt: skip
        data = f'worksheet "Data" of workbook "{src.name}"'
        for act in acts:
            if act[0] == "dialog":
                said = tell("activate", f"activate object {data}",
                            f'select range "{act[1]}" of {data}', "delay 0.5")  # fmt: skip
                said += "; menu " + person(
                    'set found to (first menu item of menu "Data" of menu bar 1 '
                    'whose name contains "PivotTable")',
                    "click found", "delay 3", "set seen to name of windows",
                    "key code 36", "delay 4", "return seen",
                )  # fmt: skip
                steps.append(f"dialog {said}")
            elif act[0] == "write":
                steps.append("write " + tell(
                    f'set value of range "{act[1]}" of {data} to {act[2]}'))  # fmt: skip
            elif act[0] == "model":
                steps.append("model ok (built by Excel for Windows)")
            else:
                steps.append("group " + tell(
                    f'group (range "A4" of worksheet "Pivot" of workbook "{src.name}") periods '
                    "{false, false, false, false, true, false, false}"))  # fmt: skip
        steps.append("save " + tell(
            f'save workbook as workbook "{src.name}" filename "{saved}" '
            "file format workbook normal file format"))  # fmt: skip
        steps.append("close " + tell(f'close workbook "{saved.name}" saving no'))
        if saved.exists():
            shutil.copyfile(saved, BUILD / saved.name)
    tell("set display alerts to true")
    (BUILD / f"{SUITE}_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_record(build: Path) -> Path:
    log = json.loads((build / f"{SUITE}_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}, the Data menu's PivotTable "
        "command through System Events, then save workbook as"
    ]
    for case in MAC:
        for said in log["steps"].get(case, []):
            what, _, rest = said.partition(" ")
            if what in ("dialog", "write", "model", "group"):
                lines.append(f"{case}\tstep\t{what}\t{'error' if 'error' in rest else 'ok'}\t")
        lines += [f"{case}\t{line}" for line in caches(build / f"{SUITE}_{case}.mac.xlsx")]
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
