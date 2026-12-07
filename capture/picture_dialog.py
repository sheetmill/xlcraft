"""The size Excel for Mac's Insert > Pictures gives each kind of picture: ``picture_dialog``.

    uv run python -m capture.picture_dialog mac              # Excel for Mac: insert, save
    uv run python -m capture.picture_dialog record RESULTS   # tests/captures/picture_dialog_mac.tsv
    uv run python -m capture.picture_dialog windows-job OUT_DIR  # the Windows job's folder
    uv run python -m capture.picture_dialog windows-record JOB_RESULTS
                                                    # tests/captures/windows/picture_dialog.tsv

Non-interactive; Excel is driven only by the ``mac`` action. The inputs, in ``capture/pictures/``,
are one picture 40 by 20 pixels in each form: PNG with no resolution, at 72, 96, 100, 144, 150
and 300 dpi; GIF; JPEG at 72, 150, 220 and 300 dpi; TIFF at 72 and 300 dpi; an EMF whose bounds
are 40 by 20 device units, its frame 10.58 by 5.29 mm, the same with its frame doubled, and one
whose frame is exactly 512 by 384 of its device's pixels; and JPEGs that each give a resolution
one way only (a JFIF density in dots an inch, one with no units, an EXIF resolution or a Photoshop
resolution block, the others at 72 dpi) or none; a placeable WMF of 40 by 20 units at 96
and at 72 units an inch. ``mac`` copies Excel's own new workbook (``new_workbook_mac.xlsx``) and
the inputs into Excel's container, then ``picture_dialog.applescript`` inserts each picture as a
person does (the cell selected, Insert > Picture > Place over Cells > Picture from File..., the
path typed into the file dialog), each at its own cell, and saves the workbook into
``capture/build``. ``record`` writes, for each picture, its anchor (kind, ``editAs``, from and to),
its extent, its name and description, and the part Excel stores (extension, size and, for a
part that is not the input's bytes, its SHA-256), with the input's size and SHA-256.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import struct
import subprocess
import zipfile
from pathlib import Path, PurePosixPath
from typing import Any

HERE = Path(__file__).resolve().parent
INPUTS = HERE / "pictures"
# case -> input file, each inserted at its own cell, in this order
CASES = {
    "png_none": "png_none.png",
    "png_72": "png_72.png",
    "png_144": "png_144.png",
    "gif": "gif.gif",
    "jpeg_72": "jpeg_72.jpg",
    "jpeg_300": "jpeg_300.jpg",
    "tiff_72": "tiff_72.tiff",
    "tiff_300": "tiff_300.tiff",
    "emf": "emf.emf",
    "emf_frame2": "emf_frame2.emf",
    "wmf_96": "wmf_96.wmf",
    "wmf_72": "wmf_72.wmf",
    "png_96": "png_96.png",
    "png_100": "png_100.png",
    "png_150": "png_150.png",
    "png_300": "png_300.png",
    "jpeg_150": "jpeg_150.jpg",
    "jpeg_220": "jpeg_220.jpg",
    "emf_512": "emf_512.emf",
    "jpeg_jfif_dpi150": "jpeg_jfif_dpi150.jpg",
    "jpeg_jfif_units0_150": "jpeg_jfif_units0_150.jpg",
    "jpeg_exif150_jfif72": "jpeg_exif150_jfif72.jpg",
    "jpeg_8bim150_jfif72": "jpeg_8bim150_jfif72.jpg",
    "jpeg_plain": "jpeg_plain.jpg",
}
# Windows alone: placeable WMFs of other units an inch and sizes, one whose window extent is
# twice its bounds, one of odd size, and one without the placeable header.
WMF_CASES = {
    "wmf_1440": "wmf_1440.wmf",
    "wmf_96_big": "wmf_96_big.wmf",
    "wmf_window2x": "wmf_window2x.wmf",
    "wmf_odd": "wmf_odd.wmf",
    "wmf_plain": "wmf_plain.wmf",
}
CELLS = {name: f"B{2 + 4 * k}" for k, name in enumerate({**CASES, **WMF_CASES})}
# Windows alone, a sweep: placeable WMFs at 96 units an inch, 20 high and 8 to 256 wide, then 40
# wide and 8 to 96 high, each at its own cell of a workbook of their own.
WMF_SWEEP = {f"wmf_w{w}": f"wmf_w{w}.wmf" for w in (8, 16, 24, 32, 48, 64, 80, 96, 128, 192, 256)}
WMF_SWEEP |= {f"wmf_h{h}": f"wmf_h{h}.wmf" for h in (8, 16, 24, 32, 48, 64, 96)}
SWEEP_CELLS = {name: f"B{2 + 8 * k}" for k, name in enumerate(WMF_SWEEP)}
SWEEP_SAVED = "wmf_sweep.xlsx"
SAVED = "picture_dialog_mac.xlsx"
_ANCHOR = re.compile(r"<xdr:(twoCellAnchor|oneCellAnchor)\b([^>]*)>(.*?)</xdr:\1>", re.S)
_MARK = re.compile(
    r"<xdr:(from|to)><xdr:col>(\d+)</xdr:col><xdr:colOff>(-?\d+)</xdr:colOff>"
    r"<xdr:row>(\d+)</xdr:row><xdr:rowOff>(-?\d+)</xdr:rowOff></xdr:\1>"
)


def mac() -> None:
    from capture.excel import BUILD, CONTAINER, ROOT

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    source = CONTAINER / "picture_dialog_base.xlsx"
    shutil.copy(ROOT / "tests" / "captures" / "new_workbook_mac.xlsx", source)
    pairs: list[str] = []
    for name, file in CASES.items():
        shutil.copy(INPUTS / file, CONTAINER / file)
        pairs += [CELLS[name], str(CONTAINER / file)]
    saved = CONTAINER / SAVED
    saved.unlink(missing_ok=True)
    script = HERE / "picture_dialog.applescript"
    run = subprocess.run(
        ["osascript", str(script), str(source), str(saved), *pairs],
        capture_output=True, text=True, timeout=600, check=False,
    )  # fmt: skip
    print(run.returncode, run.stdout.strip(), run.stderr.strip()[:400])
    if run.returncode == 0:
        shutil.copy(saved, BUILD / SAVED)


def _rels(parts: dict[str, bytes], part: str) -> dict[str, str]:
    p = PurePosixPath(part)
    data = parts.get(str(p.parent / "_rels" / (p.name + ".rels")), b"").decode()
    out = {}
    for m in re.finditer(r'<Relationship [^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"', data):
        out[m[1]] = str(PurePosixPath(p.parent, m[2])).replace("xl/drawings/../", "xl/")
    return out


def pictures(path: Path, cells: dict[str, str] | None = None) -> dict[str, list[str]]:
    """Each picture's record, by the case whose cell its anchor starts at."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    cases = {cell: name for name, cell in (CELLS if cells is None else cells).items()}
    out: dict[str, list[str]] = {}
    for drawing in sorted(n for n in parts if re.fullmatch(r"xl/drawings/drawing\d+\.xml", n)):
        rels = _rels(parts, drawing)
        for a in _ANCHOR.finditer(parts[drawing].decode()):
            marks = {
                m[1]: (int(m[2]), int(m[3]), int(m[4]), int(m[5])) for m in _MARK.finditer(a[3])
            }
            col, _, row, _ = marks["from"]
            cell = f"{chr(65 + col)}{row + 1}"
            ext = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"', a[3])
            nv = re.search(r"<xdr:cNvPr ([^>]*?)/?>", a[3])
            embed = re.search(r'r:embed="([^"]+)"', a[3])
            media = rels.get(embed[1], "?") if embed else "-"
            data = parts.get(media, b"")
            digest = hashlib.sha256(data).hexdigest()[:16]
            out[cases.get(cell, cell)] = [
                f"anchor\t{a[1]} {a[2].strip()}",
                "marks\t" + " ".join(f"{k}:{','.join(map(str, v))}" for k, v in marks.items()),
                f"ext\t{ext[1]} {ext[2]}" if ext else "ext\t-",
                f"cNvPr\t{nv[1].strip()}" if nv else "cNvPr\t-",
                f"media\t{PurePosixPath(media).suffix} {len(data)} {digest}",
                "cstate\t"
                + (m[1] if (m := re.search(r'<a:blip [^>]*cstate="(\w+)"', a[3])) else "-"),
            ]
    return out


def windows_job(stamp: str, sweep: bool = False) -> dict[str, Any]:
    """Windows: each picture at its cell by Insert > Pictures > Place over Cells > This Device."""
    steps: list[dict[str, Any]] = [{"op": "new_workbook"}]
    cases, cells = ({**CASES, **WMF_CASES}, CELLS) if not sweep else (WMF_SWEEP, SWEEP_CELLS)
    for name, file in cases.items():
        keys: list[Any] = [{"key": "alt"}, {"wait": 1}, "n", {"wait": 1}, "p", {"wait": 1}, "o",
                           {"wait": 1}, "d", {"wait": 3}, {"input_path": file}, {"wait": 1},
                           {"key": "enter"}, {"wait": 4}]  # fmt: skip
        steps.append({"op": "press_keys", "id": name, "select": cells[name], "keys": keys})
    steps.append({"op": "save_as", "name": SWEEP_SAVED if sweep else WIN_SAVED, "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-picture-{'wmf-sweep' if sweep else 'dialog'}",
        "package": "xlcraft",
        "purpose": "xlcraft: the size and place Insert > Pictures gives each kind of picture",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


WIN_SAVED = "picture_dialog.xlsx"


def record(results: Path, platform: str = "mac") -> Path:
    from capture.excel import ROOT

    if platform == "mac":
        found = pictures(results / SAVED)
        cases = CASES
        lines = [
            "# capture/picture_dialog.py mac; Excel for Mac 16.115, Insert > Picture > Place over"
            " Cells",
        ]
        target = ROOT / "tests" / "captures" / "picture_dialog_mac.tsv"
    else:
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        found = pictures(results / "artifacts" / WIN_SAVED)
        cases = {**CASES, **WMF_CASES}
        build = result["environment"]["excel"]["build"]
        lines = [f"# capture/picture_dialog.py windows-job {result['job_id']} (manifest_sha256 "
                 f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
        target = ROOT / "tests" / "captures" / "windows" / "picture_dialog.tsv"
    lines.append("# columns: case, key, value; per case its input (bytes, sha256) and cell first")
    for name, file in cases.items():
        data = (INPUTS / file).read_bytes()
        digest = hashlib.sha256(data).hexdigest()[:16]
        lines.append(f"{name}\tinput\t{file} {len(data)} {digest}")
        lines.append(f"{name}\tcell\t{CELLS[name]}")
        for line in found.get(name, ["missing\t-"]):
            if line.startswith("media\t"):  # the input's bytes kept, or another picture stored
                line = line.replace(f" {digest}", " kept") if line.endswith(digest) else line
            lines.append(f"{name}\t{line}")
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def wmf_record(results: Path) -> Path:
    """The sweep's sizes: case, the WMF's units across and down, the extent in EMUs."""
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/picture_dialog.py wmf-job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}",
             "# columns: case, units across, units down (96 an inch), cx, cy"]  # fmt: skip
    found = pictures(results / "artifacts" / SWEEP_SAVED, SWEEP_CELLS)
    for name, rows in found.items():
        ext = next(r.split("\t")[1] for r in rows if r.startswith("ext\t"))
        data = (INPUTS / WMF_SWEEP[name]).read_bytes()
        width, height = struct.unpack("<hh", data[10:14])
        lines.append(f"{name}\t{width}\t{height}\t" + ext.replace(" ", "\t"))
    target = ROOT / "tests" / "captures" / "windows" / "wmf_sweep.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    actions = ["mac", "record", "windows-job", "windows-record", "wmf-job", "wmf-record"]
    parser.add_argument("action", choices=actions)
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    if args.action == "mac":
        mac()
    elif args.action == "windows-job":
        import datetime as dt

        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        inputs = [INPUTS / f for f in {**CASES, **WMF_CASES}.values()]
        print(write_job(Path(args.paths[0]), windows_job(stamp), inputs))
    elif args.action == "wmf-job":
        import datetime as dt

        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        inputs = [INPUTS / f for f in WMF_SWEEP.values()]
        print(write_job(Path(args.paths[0]), windows_job(stamp, sweep=True), inputs))
    elif args.action == "wmf-record":
        print(wmf_record(Path(args.paths[0])))
    elif args.action == "windows-record":
        print(record(Path(args.paths[0]), "windows"))
    else:
        print(record(Path(args.paths[0])))


if __name__ == "__main__":
    main()
