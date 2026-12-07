"""The workbook Excel's File > New makes, saved untouched, on each platform: two of each.

    uv run python -m capture.new_workbook job DIR        # write the Windows job into DIR
    uv run python -m capture.new_workbook mac            # drive Excel for Mac; saves
                                                         # two copies into capture/build/
    uv run python -m capture.new_workbook parts A B      # each part of A against B's

Two workbooks are made and saved a little apart, so that what changes from one to the next (times,
ids) shows against what every new workbook holds. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import zipfile
from pathlib import Path
from typing import Any


def job(stamp: str) -> dict[str, Any]:
    books = [
        {
            "steps": [
                {"op": "new_workbook"},
                {"op": "save_as", "name": f"new_{n}.xlsx", "format": "xlsx"},
            ]
        }
        for n in (1, 2)
    ]
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-new-workbook",
        "package": "xlcraft",
        "purpose": "xlcraft new: the workbook File > New makes, saved untouched, twice",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def mac() -> None:
    import shutil
    import time

    from capture.excel import BUILD, CONTAINER
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    for n in (1, 2):
        path = CONTAINER / f"new_mac_{n}.xlsx"
        path.unlink(missing_ok=True)
        r = osascript(
            'tell application "Microsoft Excel"\nactivate\nmake new workbook\ndelay 1\n'
            "set display alerts to false\n"
            f'save workbook as active workbook filename "{path}" file format workbook normal '
            "file format\nclose active workbook saving no\nset display alerts to true\nend tell"
        )
        print(n, r.returncode, r.stderr.strip()[:200])
        shutil.copy(path, BUILD / path.name)
        time.sleep(2)


def parts(a: Path, b: Path) -> list[str]:
    out = []
    with zipfile.ZipFile(a) as za, zipfile.ZipFile(b) as zb:
        na, nb = za.namelist(), zb.namelist()
        out.append(f"order A: {na}")
        if na != nb:
            out.append(f"order B: {nb}")
        for name in sorted(set(na) | set(nb)):
            if name not in na or name not in nb:
                out.append(f"only in {'B' if name not in na else 'A'}: {name}")
            elif za.read(name) != zb.read(name):
                out.append(f"differs: {name}")
            else:
                out.append(f"same: {name} ({len(za.read(name))} bytes)")
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "mac", "parts"])
    parser.add_argument("paths", nargs="*", type=Path)
    args = parser.parse_args()
    if args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(args.paths[0], job(stamp), []))
    elif args.action == "mac":
        mac()
    else:
        print("\n".join(parts(args.paths[0], args.paths[1])))


if __name__ == "__main__":
    main()
