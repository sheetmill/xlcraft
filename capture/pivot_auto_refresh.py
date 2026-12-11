"""When Excel refreshes a pivot table by itself after its source changed: ``pivot_auto_refresh``.

    uv run python -m capture.pivot_auto_refresh job OUT_DIR         # the Windows job's folder
    uv run python -m capture.pivot_auto_refresh record RESULTS      # windows/<suite>.tsv
    uv run python -m capture.pivot_auto_refresh mac                 # Excel for Mac: drives it
    uv run python -m capture.pivot_auto_refresh mac-record BUILD    # <suite>_mac.tsv

Excel is driven only by the job and the ``mac`` action. Every workbook is ``pivot_group_build``'s
``item_columns.xlsx`` (the sum of Amount by Region and Item, made by Excel over ``Data!A1:E13``) or
its source alone, changed before Excel opens it (:func:`prepare`): the cache's Auto Refresh
("Automatically refresh when the source data changes", ``xlpar:autoRefresh``) on or off; and for
the ``outside`` cases the source's first Amount changed from 1 to 7777 by xlcraft, the pivot table
left as it was. Each case is a list of acts (:data:`CASES`): a cell typed into or assigned, Insert >
PivotTable taken as it opens, Auto Refresh turned over on the ribbon, a refresh asked for. After
each the table's cells are read and a copy saved. Operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
Recorded per case, after each act: the table's body (rows split by ``;``), and for each cache of
the saved copy its source, its first two Amounts, whether Auto Refresh is on, the marks
``dataSourceClean`` and ``lastRefreshFeature``, and the pivot tables on it.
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
from capture.pivot_group_build import base

ROOT = Path(__file__).resolve().parents[1]
SUITE = "pivot_auto_refresh"
BUILT = archives.workbook(ROOT / "tests/captures/windows/pivot_group_build/item_columns.xlsx")
CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
AUTO = (
    '<ext uri="{DA1E1B2C-A1EE-400B-A0BD-712935E3C959}" '
    'xmlns:xlpar="http://schemas.microsoft.com/office/spreadsheetml/2024/pivotAutoRefresh">'
    "<xlpar:autoRefresh>1</xlpar:autoRefresh></ext>"
)
CLEAN = re.compile(r'<ext uri="\{F4336242[^>]*>.*?</ext>')
BODY = "Pivot!A5:J7"
WHOLE = "A1:E13"
FIRST, SECOND, ELSEWHERE = "E2", "E3", "H1"  # the first two Amounts; a cell off the source
_WAIT = {"wait": 1}
_ENTER = {"key": "enter"}
_INSERT = [{"key": "alt"}, _WAIT, "n", _WAIT, "v", _WAIT, "t", {"wait": 3}, _ENTER, {"wait": 4}]
_TURN = [{"key": "alt"}, _WAIT, "j", _WAIT, "t", _WAIT, "c1", {"wait": 3}]
_REFRESH = [{"key": "alt"}, _WAIT, "j", _WAIT, "t", _WAIT, "f", _WAIT, "r", {"wait": 4}]
Act = tuple[Any, ...]
_TWO: list[Act] = [("type", FIRST, 7777), ("dialog",)]
_OUTSIDE: list[Act] = [
    ("look",), ("type", ELSEWHERE, 5), ("type", SECOND, 2222), ("refresh",)
]  # fmt: skip
# case -> (the workbook: "source" alone or the table, Auto Refresh on, changed outside Excel, what
# becomes of the mark dataSourceClean), the acts
CASES: dict[str, tuple[tuple[str, bool, bool, str], list[Act]]] = {
    "typed_off": (("table", False, False, "1"), _TWO),
    "typed_on": (("table", True, False, "1"), _TWO),
    "assigned_off": (("table", False, False, "1"), [("write", FIRST, 7777), ("dialog",)]),
    "assigned_on": (("table", True, False, "1"), [("write", FIRST, 7777), ("dialog",)]),
    "dialog_on": (("source", True, False, "1"), [("dialog",), *_TWO]),
    "dialog_off": (("source", True, False, "1"), [("dialog",), ("turn",), *_TWO]),
    "outside_off": (("table", False, True, "1"), _OUTSIDE),
    "outside_on": (("table", True, True, "1"), _OUTSIDE),
    "outside_on_unclean": (("table", True, True, "0"), _OUTSIDE),
    "outside_on_unmarked": (("table", True, True, ""), _OUTSIDE),
    "outside_off_unclean": (("table", False, True, "0"), _OUTSIDE),
}
MAC = [c for c in CASES if c != "dialog_off"]  # no ribbon keys on the Mac


def prepare(case: str, path: Path) -> None:
    """The workbook of a case, as :data:`CASES` says it."""
    import xlcraft

    (kind, auto, outside, clean), _ = CASES[case]
    if kind == "source":
        base(path)
        return
    held = path.with_suffix(".held")
    if outside:
        with xlcraft.open(BUILT) as book:
            book["Data"].set(FIRST, 7777)
            book.save(held)
    else:
        shutil.copyfile(BUILT, held)
    with zipfile.ZipFile(held) as old, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as new:
        for info in old.infolist():
            data = old.read(info)
            if info.filename == CACHE:
                text = data.decode("utf-8")
                assert len(CLEAN.findall(text)) == 1
                if clean == "0":
                    text = text.replace("dataSourceClean>1<", "dataSourceClean>0<")
                elif not clean:
                    text = CLEAN.sub("", text)
                if auto:
                    text = text.replace("</extLst>", AUTO + "</extLst>")
                data = text.encode("utf-8")
            new.writestr(zipfile.ZipInfo(info.filename, (1980, 1, 1, 0, 0, 0)), data)
    held.unlink()


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-auto-refresh"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for case, (what, acts) in CASES.items():
        prepare(case, out / "files" / f"{case}.xlsx")
        steps: list[dict[str, Any]] = [{"op": "open"}]
        for k, act in enumerate(acts, start=1):
            at = f"{case}__{k}"
            step: dict[str, Any] = {"id": at}
            keys = {"op": "press_keys", "sheet": "Data", "select": "J20"}
            if act[0] == "dialog":
                step |= keys | {"select": WHOLE, "keys": _INSERT}
            elif act[0] == "type":
                step |= keys | {"select": act[1], "keys": [str(act[2]), _ENTER, {"wait": 5}]}
            elif act[0] == "write":
                step |= {"op": "write", "range": f"Data!{act[1]}", "values": [[act[2]]]}
            elif act[0] == "turn":  # the new table's sheet is the active one, its cell selected
                step |= {"op": "press_keys", "keys": _TURN}
            elif act[0] == "refresh":
                step |= keys | {"sheet": "Pivot", "select": "A5", "keys": _REFRESH}
            else:
                step |= keys | {"keys": [{"wait": 5}]}
            steps.append(step)
            if act[0] == "write":
                steps.append(keys | {"keys": [{"wait": 5}]})
            if what[0] == "table":
                steps.append({"op": "read", "id": f"{at}_read", "range": BODY,
                              "props": ["value2"]})  # fmt: skip
            steps.append({"op": "save_as", "name": f"{at}.win.xlsx", "format": "xlsx"})
        steps.append({"op": "close", "save": False})
        workbooks.append({"file": f"{case}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: when Excel refreshes one by itself after its source "
        "changed",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def _attributes(text: str) -> dict[str, str]:
    return dict(re.findall(r'([\w:]+)="([^"]*)"', text))


def caches(path: Path) -> list[str]:
    """The saved copy's pivot caches, as the module says."""
    if not path.exists():
        return ["absent"]
    with zipfile.ZipFile(path) as z:
        parts = {
            n: z.read(n).decode("utf-8") for n in z.namelist() if n.endswith((".xml", ".rels"))
        }
    rels = {}
    for m in re.findall(r"<Relationship\b[^>]*>", parts["xl/_rels/workbook.xml.rels"]):
        a = _attributes(m)
        rels[a["Id"]] = a["Target"].rpartition("/")[2]
    tables: dict[str, list[str]] = {}
    for name in sorted(n for n in parts if re.fullmatch(r"xl/pivotTables/\w+\.xml", n)):
        head = re.search(r"<pivotTableDefinition\b[^>]*>", parts[name])
        a = _attributes(head[0] if head else "")
        tables.setdefault(a["cacheId"], []).append(a["name"])
    lines = []
    for m in re.findall(r"<pivotCache\b[^>]*>", parts["xl/workbook.xml"]):
        a = _attributes(m)
        name = rels[a["r:id"]]
        text = parts[f"xl/pivotCache/{name}"]
        found = re.search(r"<worksheetSource\b[^>]*>", text)
        source = _attributes(found[0]) if found else {}
        amounts = re.search(r'<cacheField name="Amount".*?</cacheField>', text, re.S)
        shared = re.findall(r'<n v="([^"]*)"/>', amounts[0]) if amounts else []
        records = parts.get(f"xl/pivotCache/{name.replace('Definition', 'Records')}", "")
        held = []
        for record in re.findall(r"<r>(.*?)</r>", records, re.S)[:2]:
            tag, value = re.findall(r'<(\w) v="([^"]*)"/>', record)[-1]
            held.append(shared[int(value)] if tag == "x" else value)
        marks = {
            k: (re.search(rf"<\w+:{k}>([^<]*)<", text) or ["", "absent"])[1]
            for k in ("autoRefresh", "dataSourceClean", "lastRefreshFeature")
        }
        said = "; ".join(f"{k}={v}" for k, v in marks.items())
        where = f"{source.get('sheet')}!{source.get('ref')}"
        lines.append(f"cache\t{where}\t{'; '.join(held)}\t{said}\t"
                     f"{'; '.join(tables.get(a['cacheId'], []))}")  # fmt: skip
    return lines


def _body(grid: list[list[Any]]) -> str:
    return "; ".join(
        " ".join("-" if v is None else f"{v:g}" if isinstance(v, int | float) else str(v)
                 for v in row)
        for row in grid
    )  # fmt: skip


def record(results: Path) -> Path:
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for case, (what, acts) in CASES.items():
        for k, act in enumerate(acts, start=1):
            at = f"{case}__{k}"
            said = " ".join(str(a) for a in act)
            lines.append(f"{case}\t{k}\t{said}\tstep\t{steps.get(at, {}).get('status', 'absent')}")
            if what[0] == "table":
                grid = steps[f"{at}_read"]["result"]["value2"]
                lines.append(f"{case}\t{k}\t{said}\tbody\t{_body(_plain(grid))}")
            for line in caches(results / "artifacts" / f"{at}.win.xlsx"):
                lines.append(f"{case}\t{k}\t{said}\t{line}")
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def _plain(grid: Any) -> list[list[Any]]:
    """A grid of the job format's typed values as plain ones."""
    return [[float(v["repr"]) if v["t"] == "number" else v.get("v") for v in row] for row in grid]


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
        out = r.stdout.strip("\n")  # the separators of a table's cells are white space to strip()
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
        what, acts = CASES[case]
        src = CONTAINER / f"{SUITE}_{case}.xlsx"
        src.unlink(missing_ok=True)
        prepare(case, src)
        steps = log["steps"][case] = []
        opened = tell(
            f'open workbook workbook file name "{src}" update links do not update links', "return 1"
        )
        steps.append({"act": "open", "said": opened})
        name = src.name
        for k, act in enumerate(acts, start=1):
            data = f'worksheet "Data" of workbook "{name}"'
            pivot = f'worksheet "Pivot" of workbook "{name}"'
            said = ""
            if act[0] in ("dialog", "type"):
                box = WHOLE if act[0] == "dialog" else act[1]
                said = tell("activate", f"activate object {data}",
                            f'select range "{box}" of {data}', "delay 0.5")  # fmt: skip
            if act[0] == "dialog":
                said += "; " + person(
                    'set found to (first menu item of menu "Data" of menu bar 1 '
                    'whose name contains "PivotTable")',
                    "click found", "delay 3", "set seen to name of windows",
                    "key code 36", "delay 4", "return seen",
                )  # fmt: skip
            elif act[0] == "type":
                said += "; " + person(f'keystroke "{act[2]}"', "key code 36", "delay 5")
            elif act[0] == "write":
                said = tell(f'set value of range "{act[1]}" of {data} to {act[2]}', "delay 5")
            elif act[0] == "refresh":
                said = tell(f"refresh table (pivot table 1 of {pivot})", "delay 3")
            else:
                said = tell("delay 5")
            step: dict[str, Any] = {"act": " ".join(str(a) for a in act), "said": said}
            if what[0] == "table":
                read = tell(
                    f'set found to value of range "{BODY.partition("!")[2]}" of {pivot}',
                    'set out to ""',
                    "repeat with r in found",
                    "repeat with v in r",
                    "set out to out & (v as text) & (ASCII character 31)",
                    "end repeat",
                    "set out to out & (ASCII character 30)",
                    "end repeat",
                    "return out",
                )
                step["body"] = [
                    [v if v else None for v in row.split(chr(31))[:-1]]
                    for row in read.removeprefix("ok ").strip("\n").split(chr(30))[:-1]
                ]
            saved = CONTAINER / f"{SUITE}_{case}_{k}.mac.xlsx"
            saved.unlink(missing_ok=True)
            step["save"] = tell(
                f'save workbook as workbook "{name}" filename "{saved}" '
                "file format workbook normal file format")  # fmt: skip
            if saved.exists():
                name = saved.name
                shutil.copyfile(saved, BUILD / saved.name)
            steps.append(step)
        steps.append({"act": "close", "said": tell(f'close workbook "{name}" saving no')})
    tell("set display alerts to true")
    (BUILD / f"{SUITE}_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1)[:4000])


def mac_record(build: Path) -> Path:
    log = json.loads((build / f"{SUITE}_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}, typed keys and the Data menu's "
        "PivotTable command through System Events, then save workbook as"
    ]
    for case in MAC:
        for k, step in enumerate(log["steps"][case][1:-1], start=1):
            status = "error" if "error" in step["said"] else "ok"
            lines.append(f"{case}\t{k}\t{step['act']}\tstep\t{status}")
            if "body" in step:
                grid = [[_number(v) for v in row] for row in step["body"]]
                lines.append(f"{case}\t{k}\t{step['act']}\tbody\t{_body(grid)}")
            for line in caches(build / f"{SUITE}_{case}_{k}.mac.xlsx"):
                lines.append(f"{case}\t{k}\t{step['act']}\t{line}")
    target = ROOT / "tests" / "captures" / f"{SUITE}_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def _number(text: str | None) -> Any:
    try:
        return None if text is None else float(text)
    except ValueError:
        return text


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
