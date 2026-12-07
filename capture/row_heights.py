"""Row heights as Excel keeps them: set by a script, and read from a file, on both platforms.

    uv run python -m capture.row_heights job DIR              # write the Windows job into DIR
    uv run python -m capture.row_heights mac-input            # the Mac's file workbook, into
                                                              # tests/captures/ (commit it first)
    uv run python -m capture.row_heights mac                  # drive Excel for Mac;
                                                              # results into capture/build/
    uv run python -m capture.row_heights record-windows RESULT_DIR JOB_DIR
    uv run python -m capture.row_heights record-mac BUILD_DIR # the TSVs in tests/captures/
    uv run python -m capture.row_heights record-set-size RESULT_DIR
                                # windows/row_heights.tsv from the job in
                                # windows/row_heights.job.json: heights asked, read back, saved

Two workbooks per platform. **Set:** a new workbook whose row i is given ``HEIGHTS[i]`` (the
object model's ``RowHeight``, one row at a time), read back, then saved. **File:** a workbook
whose rows 1 to 932 store ``HEIGHTS`` as their ``ht`` (with ``customHeight``), and whose rows
1001 to 1932 store the ``ht`` the platform's rule (``xlcraft._layout.stored_height``) says Excel
saves for them; Excel opens it, reads every row's height and saves it again. So a stored value
is always paired with Excel's reading of that same value. Nothing here drives Excel unless told
to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import io
import json
import random
import re
import tempfile
import zipfile
from pathlib import Path
from typing import Any

OWN = 1000  # rows OWN + i store the height the rule says Excel saves for HEIGHTS[i]


def heights() -> list[float]:
    """Every 0.01 point in 10-13 and 20-23, 300 seeded in 0.25-409, 30 with 3 or 4 decimals."""
    out = [round(10 + i / 100, 2) for i in range(301)] + [
        round(20 + i / 100, 2) for i in range(301)
    ]
    rng = random.Random(20261204)
    out += [round(rng.uniform(0.25, 409), 2) for _ in range(300)]
    out += [round(rng.uniform(5, 60), rng.choice((3, 4))) for _ in range(30)]
    return out


HEIGHTS = heights()


def stored_file(platform: str) -> bytes:
    """The file workbook: File > New's workbook for the platform, its rows' ``ht`` as text."""
    import xlcraft
    from xlcraft._layout import stored_height

    with tempfile.TemporaryDirectory() as folder:
        blank = Path(folder) / "blank.xlsx"
        with xlcraft.new(platform=platform) as book:  # type: ignore[arg-type]
            book.save(blank)
        buffer = io.BytesIO(blank.read_bytes())
    rows = [(r, repr(h)) for r, h in enumerate(HEIGHTS, 1)]
    rows += [(OWN + r, repr(stored_height(h, platform))) for r, h in enumerate(HEIGHTS, 1)]  # type: ignore[arg-type]
    xml = "".join(
        f'<row r="{r}" ht="{ht}" customHeight="1"><c r="A{r}"><v>{r}</v></c></row>'
        for r, ht in rows
    )
    source, target = zipfile.ZipFile(buffer), io.BytesIO()
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        for info in source.infolist():
            data = source.read(info)
            if info.filename == "xl/worksheets/sheet1.xml":
                last = OWN + len(HEIGHTS)
                data = data.replace(
                    b'<dimension ref="A1"/>', f'<dimension ref="A1:A{last}"/>'.encode()
                )
                data = data.replace(b"<sheetData/>", f"<sheetData>{xml}</sheetData>".encode())
            z.writestr(info, data)
    return target.getvalue()


def job(stamp: str) -> dict[str, Any]:
    last = OWN + len(HEIGHTS)
    set_steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    set_steps += [
        {"op": "set_size", "id": f"h{r}", "rows": f"{r}:{r}", "height": h}
        for r, h in enumerate(HEIGHTS, 1)
    ]
    set_steps += [
        {"op": "read", "id": "all", "range": f"A1:A{len(HEIGHTS)}", "props": ["row_height"]},
        {"op": "save_as", "name": "set.xlsx", "format": "xlsx"},
    ]
    file_steps: list[dict[str, Any]] = [
        {"op": "open"},
        {"op": "read", "id": "all", "range": f"A1:A{last}", "props": ["row_height"]},
        {"op": "save_as", "name": "stored_resaved.xlsx", "format": "xlsx"},
        {"op": "close", "save": False},
    ]
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-row-heights",
        "package": "xlcraft",
        "purpose": "xlcraft row heights: a height set and a height read from a file, as kept and saved",  # noqa: E501
        "requires": {"edition": "Microsoft 365"},
        "limits": {"job_seconds": 1800, "step_seconds": 300},
        "workbooks": [
            {"steps": set_steps},
            {"file": "row_heights_stored.xlsx", "steps": file_steps},
        ],
    }


def write_windows_job(root: Path) -> Path:
    from capture.accept import write_job

    stored = root / "row_heights_stored.xlsx"
    root.mkdir(parents=True, exist_ok=True)
    stored.write_bytes(stored_file("windows"))
    return write_job(root, job(dt.datetime.now().strftime("%Y%m%d-%H%M%S")), [stored])


_SET = """on run argv
  set hs to paragraphs of (read POSIX file (item 2 of argv))
  tell application "Microsoft Excel"
    set display alerts to false
    make new workbook
    delay 1
    set ws to worksheet 1 of active workbook
    set out to ""
    repeat with i from 1 to count of hs
      set h to item i of hs
      if h is not "" then
        set row height of row i of ws to (h as real)
        set out to out & i & " " & ((row height of row i of ws) as text) & linefeed
      end if
    end repeat
    set target to item 1 of argv
    save workbook as active workbook filename target file format workbook normal file format
    close active workbook saving no
    set display alerts to true
  end tell
  return out
end run"""

_READ = """on run argv
  set rowsWanted to paragraphs of (read POSIX file (item 2 of argv))
  tell application "Microsoft Excel"
    set display alerts to false
    open workbook workbook file name (item 1 of argv)
    set ws to worksheet 1 of active workbook
    set out to ""
    repeat with r in rowsWanted
      if r as text is not "" then
        set out to out & r & " " & ((row height of row (r as integer) of ws) as text) & linefeed
      end if
    end repeat
    save active workbook
    close active workbook saving no
    set display alerts to true
  end tell
  return out
end run"""


MAC_INPUT = (
    Path(__file__).resolve().parents[1] / "tests" / "captures" / "row_heights_stored_mac.xlsx"
)


def write_mac_input() -> Path:
    """The Mac's file workbook, committed before the Mac run (which imports no xlcraft)."""
    MAC_INPUT.write_bytes(stored_file("mac"))
    return MAC_INPUT


def mac() -> None:
    import shutil
    import subprocess

    from capture.excel import BUILD, CONTAINER

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    blank, stored = (
        CONTAINER / "row_heights_set_mac.xlsx",
        CONTAINER / "row_heights_stored_mac.xlsx",
    )
    blank.unlink(missing_ok=True)
    shutil.copy(MAC_INPUT, stored)
    heights_file, rows_file = CONTAINER / "heights.txt", CONTAINER / "rows.txt"
    heights_file.write_text("\n".join(repr(h) for h in HEIGHTS) + "\n", encoding="utf-8")
    wanted = [*range(1, len(HEIGHTS) + 1), *range(OWN + 1, OWN + len(HEIGHTS) + 1)]
    rows_file.write_text("\n".join(map(str, wanted)) + "\n", encoding="utf-8")
    version = subprocess.run(
        ["osascript", "-e", 'tell application "Microsoft Excel" to get version'],
        capture_output=True, text=True, timeout=60, check=False,
    ).stdout.strip()  # fmt: skip
    (BUILD / "row_heights_mac_version.txt").write_text(version + "\n", encoding="utf-8")
    for script, path, arg, name in (
        (_SET, blank, heights_file, "row_heights_set_mac.txt"),
        (_READ, stored, rows_file, "row_heights_read_mac.txt"),
    ):
        r = subprocess.run(
            ["osascript", "-e", script, str(path), str(arg)],
            capture_output=True, text=True, timeout=1800, check=False,
        )  # fmt: skip
        (BUILD / name).write_text(r.stdout if r.returncode == 0 else f"# FAILED {r.stderr}")
        if path.exists():
            shutil.copy(path, BUILD / path.name)
        print(name, r.returncode, r.stderr.strip()[:200], flush=True)


def saved_heights(path: Path) -> dict[int, str]:
    """Each row's ``ht`` text, as the saved file writes it."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    out = {}
    for attributes in re.findall(r"<row ([^>]*)>", xml):
        r, ht = re.search(r'\br="(\d+)"', attributes), re.search(r'\bht="([^"]*)"', attributes)
        if r and ht:
            out[int(r[1])] = ht[1]
    return out


Heights = dict[int, str]  # row -> height text


def _write(name: str, comment: str, set_side: tuple[Heights, Heights],
           file_side: tuple[Heights, Heights, Heights]) -> None:  # fmt: skip
    """``set_side``: read back, saved; ``file_side``: stored, read back, saved again."""
    from capture.excel import ROOT

    set_reads, set_saved = set_side
    stored, file_reads, file_saved = file_side

    folder = ROOT / "tests" / "captures"
    lines = [comment, "row\tasked\tread_back\tsaved_ht"]
    lines += [f"{r}\t{h!r}\t{set_reads[r]}\t{set_saved[r]}" for r, h in enumerate(HEIGHTS, 1)]
    (folder / f"{name}_set.tsv").write_text("\n".join(lines) + "\n", encoding="utf-8")
    lines = [comment, "row\tstored_ht\tread_back\tresaved_ht"]
    lines += [f"{r}\t{stored[r]}\t{file_reads[r]}\t{file_saved[r]}" for r in sorted(stored)]
    (folder / f"{name}_file.tsv").write_text("\n".join(lines) + "\n", encoding="utf-8")


def record_windows(result_dir: Path, job_dir: Path) -> None:
    result = json.loads((result_dir / "result.json").read_text(encoding="utf-8"))
    reads = []
    for workbook in result["workbooks"]:
        step = next(s for s in workbook["steps"] if s.get("id") == "all")
        grid = step["result"]["row_height"]
        reads.append({i: repr(float(row[0])) for i, row in enumerate(grid, 1)})
    excel = result["environment"]["excel"]
    comment = (
        f"# capture/row_heights.py job; Excel for Windows {excel['build']}, "
        f"{result['environment']['display']['system_dpi']} dpi, Normal font "
        f"{excel['standard_font']} {excel['standard_font_size']:g}; job {result['job_id']}, "
        f"manifest_sha256 {result['manifest_sha256']}"
    )
    stored = saved_heights(job_dir / "files" / "row_heights_stored.xlsx")
    saved = result_dir / "artifacts"
    _write("windows/row_heights", comment,
           (reads[0], saved_heights(saved / "set.xlsx")),
           (stored, reads[1], saved_heights(saved / "stored_resaved.xlsx")))  # fmt: skip


def record_mac(build: Path) -> None:
    def lines(name: str) -> dict[int, str]:
        text = (build / name).read_text(encoding="utf-8")
        return {
            int(r): repr(float(h)) for r, h in (line.split() for line in text.splitlines() if line)
        }

    version = (build / "row_heights_mac_version.txt").read_text(encoding="utf-8").strip()
    comment = f"# capture/row_heights.py mac; Excel for Mac {version}, Normal font Aptos Narrow 12"
    _write("row_heights_mac", comment,
           (lines("row_heights_set_mac.txt"), saved_heights(build / "row_heights_set_mac.xlsx")),
           (saved_heights(MAC_INPUT),
            lines("row_heights_read_mac.txt"),
            saved_heights(build / "row_heights_stored_mac.xlsx")))  # fmt: skip


def record_set_size(result_dir: Path) -> Path:
    """``windows/row_heights.tsv``: each height the committed job asks ``set_size`` for, the
    height Excel reports back for it, and the ``ht`` its saved ``heights.xlsx`` writes."""
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures" / "windows"
    manifest = json.loads((folder / "row_heights.job.json").read_text(encoding="utf-8"))
    asked = [s for w in manifest["workbooks"] for s in w["steps"] if s["op"] == "set_size"]
    result = json.loads((result_dir / "result.json").read_text(encoding="utf-8"))
    read = {s["id"]: s["result"]["heights"][0] for w in result["workbooks"] for s in w["steps"]
            if s["op"] == "set_size"}  # fmt: skip
    saved = saved_heights(result_dir / "artifacts" / "heights.xlsx")
    environment = result["environment"]
    lines = [
        f"# set_size heights (job {result['job_id']}; Excel {environment['excel']['build']}, "
        f"{environment['locale']['name']}, {environment['display']['system_dpi']} dpi): asked, "
        "read back, saved ht",
        "asked\tread_back\tsaved",
    ]
    lines += [
        f"{step['height']!r}\t{read[step['id']]:g}\t{saved[int(step['rows'].partition(':')[0])]}"
        for step in asked
    ]
    target = folder / "row_heights.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "action",
        choices=["job", "mac-input", "mac", "record-windows", "record-mac", "record-set-size"],
    )
    parser.add_argument("paths", nargs="*", type=Path)
    args = parser.parse_args()
    if args.action == "job":
        print(write_windows_job(args.paths[0]))
    elif args.action == "mac-input":
        print(write_mac_input())
    elif args.action == "mac":
        mac()
    elif args.action == "record-windows":
        record_windows(args.paths[0], args.paths[1])
    elif args.action == "record-set-size":
        print(record_set_size(args.paths[0]))
    else:
        record_mac(args.paths[0])


if __name__ == "__main__":
    main()
