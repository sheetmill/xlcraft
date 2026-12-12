"""Whether Excel opens and refreshes a pivot cache written without ``refreshedBy``.

    uv run python -m capture.pivot_no_author job OUT_DIR          # the Windows job's folder
    uv run python -m capture.pivot_no_author record RESULTS       # windows/pivot_no_author.tsv
    uv run python -m capture.pivot_no_author mac                  # Excel for Mac: drives it
    uv run python -m capture.pivot_no_author mac-record BUILD     # pivot_no_author_mac.tsv

Excel is driven only by the job and the ``mac`` action. The base is xlio's ``pivot_refresh`` case
``basic`` before its refresh (``tests/captures/xlio/files``) with the ``refreshedBy`` attribute
taken out of its cache definition, as ``Sheet.refresh_pivot`` writes one in a workbook opened
without ``author=`` (``tests/test_pivot.py``). Case
``open``: Excel opens it and saves a copy; case ``refresh``: Excel opens it, refreshes ``PT``
(the job format's ``refresh_pivot``; AppleScript's ``refresh table``) and saves a copy. Recorded
per case: how each step ended, and whether the saved cache has ``refreshedBy`` and
``refreshedDate`` (present or absent: the name Excel writes is its account's, not recorded).
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import archives

BASE = archives.workbook(
    Path(__file__).resolve().parents[1]
    / "tests"
    / "captures"
    / "xlio"
    / "files"
    / "pivot_refresh"
    / "basic.before.xlsx"
)
CASES = ("open", "refresh")


def base(path: Path) -> None:
    """xlio's ``basic`` before its refresh, its cache without ``refreshedBy``."""
    with zipfile.ZipFile(BASE) as src, zipfile.ZipFile(path, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename.startswith("xl/pivotCache/pivotCacheDefinition"):
                body = re.sub(rb'\s+refreshedBy="[^"]*"', b"", body)
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-no-author"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for case in CASES:
        name = f"{case}.xlsx"
        base(out / "files" / name)
        steps: list[dict[str, Any]] = [{"op": "open", "id": f"{case}__open"}]
        if case == "refresh":
            steps.append({"op": "refresh_pivot", "id": f"{case}__refresh", "pivot": "PT"})
        steps += [
            {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": name, "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot refresh: a cache without refreshedBy opened and refreshed",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def stamps(path: Path) -> str:
    """Whether the saved cache has ``refreshedBy`` and ``refreshedDate``."""
    with zipfile.ZipFile(path) as z:
        cache = next(
            z.read(n).decode()
            for n in z.namelist()
            if n.startswith("xl/pivotCache/pivotCacheDefinition") and n.endswith(".xml")
        )
    head = re.search(r"<pivotCacheDefinition\b[^>]*>", cache)
    text = head[0] if head else ""
    return "\t".join(
        f"{attr} {'present' if f' {attr}=' in text else 'absent'}"
        for attr in ("refreshedBy", "refreshedDate")
    )


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/pivot_no_author.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    steps = {
        s["id"]: str(s.get("status"))
        for w in result["workbooks"]
        for s in w["steps"]
        if s.get("id")
    }
    for case in CASES:
        ended = ",".join(f"{k.split('__')[1]} {v}" for k, v in steps.items() if k.startswith(case))
        saved = results / "artifacts" / f"{case}.win.xlsx"
        lines.append(f"{case}\t{ended}\t{stamps(saved) if saved.exists() else 'no copy'}")
    target = ROOT / "tests" / "captures" / "windows" / "pivot_no_author.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Open (and refresh) the base in Excel for Mac; copies and a log into ``capture/build``."""
    import shutil

    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}
    for case in CASES:
        src, dst = CONTAINER / f"{case}.xlsx", CONTAINER / f"{case}.mac.xlsx"
        src.unlink(missing_ok=True)
        dst.unlink(missing_ok=True)
        base(src)
        book = f'workbook "{src.name}"'
        steps = {
            "open": [
                "activate",
                "set display alerts to false",
                f'open workbook workbook file name "{src}" update links do not update links',
            ],
            "refresh": [f'refresh table (pivot table "PT" of worksheet "Pivot" of {book})'],
            "save": [
                "set display alerts to false",
                f'save workbook as {book} filename "{dst}" file format workbook normal file format',
                f'close workbook "{dst.name}" saving no',
            ],
        }
        for step, lines in steps.items():
            if step == "refresh" and case != "refresh":
                continue
            r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
            log["steps"][f"{case}__{step}"] = f"{r.returncode} {r.stderr.strip()[:160]}".strip()
        if dst.exists():
            shutil.copy(dst, BUILD / dst.name)
    osascript('tell application "Microsoft Excel" to set display alerts to true')
    (BUILD / "pivot_no_author_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log["steps"], indent=1))


def mac_record(build: Path) -> Path:
    from capture.excel import ROOT

    log = json.loads((build / "pivot_no_author_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/pivot_no_author.py mac; Excel for Mac {log['excel']}, AppleScript's "
        "open workbook, refresh table and save workbook as"
    ]
    for case in CASES:
        ended = ",".join(
            f"{k.split('__')[1]} {'ok' if v.startswith('0') else 'error'}"
            for k, v in log["steps"].items()
            if k.startswith(case + "__")
        )
        saved = build / f"{case}.mac.xlsx"
        lines.append(f"{case}\t{ended}\t{stamps(saved) if saved.exists() else 'no copy'}")
    target = ROOT / "tests" / "captures" / "pivot_no_author_mac.tsv"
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
