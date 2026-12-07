"""Acceptance for clear: Excel's Clear menu (contents, formats, all, notes, hyperlinks) on the Mac.

    uv run python -m capture.clear_accept mac                  # drive Excel for Mac:
                                                               # base and cleared copies into
                                                               # capture/build/
    uv run python -m capture.clear_accept mac-base             # the same clears on the committed
                                                               # base, into capture/build/
    uv run python -m capture.clear_accept xlcraft BASE OUT      # xlcraft's clears
    uv run python -m capture.clear_accept compare EXCEL OURS   # the parts that differ
    uv run python -m capture.clear_accept record EXCEL BASE    # Excel's plain rows and merges as
                                                               # tests/captures/clear_mac.tsv, the
                                                               # base beside it, names removed

Each of ``BLOCKS`` is a row holding a bold number on a yellow fill (A), a formula with a number
format (B), a text with a note (C), a hyperlink (D) and a conditional format over A:D; row
``CONTROL`` holds the same and is never cleared. Excel's Clear commands (``clear contents``,
``clear range formats``, ``clear range``, ``clear Excel comments``) clear each block's A:D; for
hyperlinks, whose ``clear hyperlinks`` a range does not take on the Mac, ``delete every
hyperlink of`` (the object model's ``Hyperlinks.Delete``, not the menu's Clear Hyperlinks).
The Windows half is the job ``windows/clear.job.json`` (the job format's
``clear``) on the committed base; ``kept_records`` compares what each keeps. Nothing here
drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import re
import zipfile
from pathlib import Path

BLOCKS = {"contents": 1, "formats": 3, "all": 5, "notes": 7, "hyperlinks": 9}
CONTROL = 11
PLAIN = {"contents": 13, "formats": 15, "all": 17, "formats_merged": 19}  # no note, link or CF
COMMANDS = {
    "contents": "clear contents",
    "formats": "clear range formats",
    "all": "clear range",
    "notes": "clear Excel comments",
    "hyperlinks": "delete every hyperlink of",  # Hyperlinks.Delete: no Clear Hyperlinks verb
}
URL = "https://example.com/"


def mac() -> None:
    import shutil

    from capture.excel import BUILD, CONTAINER
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    base, cleared = CONTAINER / "clear_base_mac.xlsx", CONTAINER / "clear_cleared_mac.xlsx"
    log: list[str] = []

    def tell(*lines: str) -> bool:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        log.append(f"{lines[0][:90]!r}: {r.returncode} {r.stderr.strip()[:160]} {r.stdout.strip()}")
        return r.returncode == 0

    def save(path: Path) -> None:
        tell("set display alerts to false",
             f'save workbook as active workbook filename "{path}" file format workbook normal '
             "file format", "set display alerts to true")  # fmt: skip

    for path in (base, cleared):
        path.unlink(missing_ok=True)
    tell("activate", "make new workbook", "delay 1")
    for row in [*BLOCKS.values(), CONTROL]:
        sheet = "active sheet"
        tell(f'set value of range "A{row}" of {sheet} to 5',
             f'set bold of font object of range "A{row}" of {sheet} to true',
             f'set color of interior object of range "A{row}" of {sheet} to {{255, 255, 0}}',
             f'set formula of range "B{row}" of {sheet} to "=A{row}*2"',
             f'set number format of range "B{row}" of {sheet} to "0.00"',
             f'set value of range "C{row}" of {sheet} to "noted"',
             f'add comment range "C{row}" of {sheet} comment text "a note"',
             f'set value of range "D{row}" of {sheet} to "link"')  # fmt: skip
        tell(f'make new hyperlink at range "D{row}" of {sheet} with properties '
             f'{{address:"{URL}"}}')  # fmt: skip
        tell(f'get address of hyperlink 1 of range "D{row}" of {sheet}')
        tell(
            f'make new format condition at range "A{row}:D{row}" of {sheet} with properties '
            "{format condition type:cell value, condition operator:operator greater, "
            'formula1:"=1"}'
        )
    for row in PLAIN.values():
        tell(f'set value of range "A{row}" of active sheet to 5',
             f'set bold of font object of range "A{row}" of active sheet to true',
             f'set color of interior object of range "A{row}" of active sheet to {{255, 255, 0}}',
             f'set formula of range "B{row}" of active sheet to "=A{row}*2"',
             f'set number format of range "B{row}" of active sheet to "0.00"',
             f'set value of range "C{row}" of active sheet to "plain"')  # fmt: skip
    tell('merge range "C19:D19" of active sheet')
    tell("count hyperlinks of active sheet")
    save(base)
    for what, row in BLOCKS.items():
        tell(f'{COMMANDS[what]} range "A{row}:D{row}" of active sheet')
        tell("count hyperlinks of active sheet")
    for what, row in PLAIN.items():
        command = COMMANDS[what.removesuffix("_merged")]
        tell(f'{command} range "A{row}:D{row}" of active sheet')
    save(cleared)
    tell("close active workbook saving no")
    for path in (base, cleared):
        if path.exists():
            shutil.copy(path, BUILD / path.name)
    (BUILD / "clear_mac_log.txt").write_text("\n".join(log) + "\n", encoding="utf-8")
    print("\n".join(log))


def mac_on_base() -> None:
    """The clears on the committed base (as the Windows job), saved into capture/build/."""
    import shutil

    from capture.excel import BUILD, CONTAINER, ROOT
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    base = CONTAINER / "clear_mac_base.xlsx"
    shutil.copy(ROOT / "tests" / "captures" / "clear_mac_base.xlsx", base)
    cleared = CONTAINER / "clear_on_base_mac.xlsx"
    cleared.unlink(missing_ok=True)
    lines = ['tell application "Microsoft Excel"', "activate", "set display alerts to false",
             f'open workbook workbook file name "{base}" '
             "update links do not update links"]  # fmt: skip
    for what, row in [*BLOCKS.items(), *PLAIN.items()]:
        command = COMMANDS[what.removesuffix("_merged")]
        lines.append(f'{command} range "A{row}:D{row}" of active sheet')
    lines += [f'save workbook as active workbook filename "{cleared}" file format workbook normal '
              "file format", "close active workbook saving no", "set display alerts to true",
              "end tell"]  # fmt: skip
    r = osascript("\n".join(lines))
    print(r.returncode, r.stderr.strip()[:300])
    if cleared.exists():
        shutil.copy(cleared, BUILD / cleared.name)


def edit_with_xlcraft(base: Path, out: Path, platform: str = "mac") -> list[str]:
    """Make the clears; returns those xlcraft refused, with their code."""
    import xlcraft

    refused = []
    with xlcraft.open(base, platform=platform) as book:  # type: ignore[arg-type]
        sheet = book.sheets[0]
        for what, row in [*BLOCKS.items(), *PLAIN.items()]:
            try:
                sheet.clear(f"A{row}:D{row}", what.removesuffix("_merged"))  # type: ignore[arg-type]
            except xlcraft.EditError as exc:
                refused.append(f"{what}: {exc.code}")
        book.save(out)
    return refused


def plain_records(path: Path) -> list[tuple[str, str]]:
    """The plain rows (``PLAIN``) and the merges, as the sheet holds them, without ``spans``."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    out = [("merges", " ".join(re.findall(r'<mergeCell ref="([^"]*)"', xml)))]
    for row in PLAIN.values():
        m = re.search(rf'<row r="{row}"[^>]*?(?:/>|>.*?</row>)', xml)
        out.append((f"row {row}", re.sub(r' spans="[^"]*"', "", m[0]) if m else ""))
    return out


def kept_records(path: Path) -> dict[str, list[str]]:
    """What a clear removes or keeps beside the cells, without relationship ids or uids.

    The conditional formats (range and rules), the hyperlinks (cell and target), the notes
    (cell and text) and the rows and columns of their boxes in the VML part.
    """
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        xml = z.read("xl/worksheets/sheet1.xml").decode()
        rels = z.read("xl/worksheets/_rels/sheet1.xml.rels").decode()
        comments = next(
            (z.read(n).decode() for n in names if re.fullmatch(r"xl/comments\d+\.xml", n)), ""
        )
        vml = next((z.read(n).decode() for n in names if n.endswith(".vml")), "")
    targets = dict(re.findall(r'<Relationship Id="([^"]*)"[^>]*?Target="([^"]*)"', rels))
    links = re.findall(r'<hyperlink ref="([^"]*)" r:id="([^"]*)"', xml)
    return {
        "conditional_formats": re.findall(
            r"<conditionalFormatting\b.*?</conditionalFormatting>", xml, re.S
        ),
        "hyperlinks": [f"{ref} {targets.get(rid)}" for ref, rid in links],
        "notes": [
            f"{ref} {re.sub(r'<[^>]+>', '', text)}"
            for ref, text in re.findall(
                r'<comment ref="([^"]*)"[^>]*>(.*?)</comment>', comments, re.S
            )
        ],
        "note_boxes": [
            f"{r} {c}"
            for r, c in re.findall(r"<x:Row>(\d+)</x:Row>\s*<x:Column>(\d+)</x:Column>", vml)
        ],
    }


def record(excel: Path, base: Path) -> None:
    from capture.enter_accept import scrubbed
    from capture.excel import ROOT

    target = ROOT / "tests" / "captures" / "clear_mac.tsv"
    lines = ["# capture/clear_accept.py mac; Excel for Mac 16.115 (16.115.26110837), en-US"]
    lines += [f"{kind}\t{xml}" for kind, xml in plain_records(excel)]
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    base_copy = target.with_name("clear_mac_base.xlsx")
    scrubbed(base, base_copy)
    with zipfile.ZipFile(base_copy) as z:
        parts = [(info, z.read(info)) for info in z.infolist()]
    with zipfile.ZipFile(base_copy, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in parts:
            if re.fullmatch(r"xl/comments\d+\.xml", info.filename):
                data = re.sub(rb"<author>[^<]*</author>", b"<author>Author</author>", data)
            z.writestr(info, data)


def compare(excel: Path, ours: Path) -> list[str]:
    from capture.accept import compare as compare_files

    out = compare_files(excel, ours)
    with zipfile.ZipFile(excel) as a, zipfile.ZipFile(ours) as b:
        xa = a.read("xl/worksheets/sheet1.xml").decode()
        xb = b.read("xl/worksheets/sheet1.xml").decode()
    for tag in ("conditionalFormatting", "hyperlinks", "legacyDrawing"):
        ma = re.findall(rf"<{tag}\b[^>]*/>|<{tag}\b.*?</{tag}>", xa, re.S)
        mb = re.findall(rf"<{tag}\b[^>]*/>|<{tag}\b.*?</{tag}>", xb, re.S)
        out.append(("same " if ma == mb else "DIFF ") + f"{tag}: Excel {ma}\n  ours {mb}")
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["mac", "mac-base", "xlcraft", "compare", "record"])
    parser.add_argument("paths", nargs="*", type=Path)
    args = parser.parse_args()
    if args.action == "mac":
        mac()
    elif args.action == "mac-base":
        mac_on_base()
    elif args.action == "xlcraft":
        print("\n".join(edit_with_xlcraft(args.paths[0], args.paths[1])))
    elif args.action == "record":
        record(args.paths[0], args.paths[1])
    else:
        print("\n".join(compare(args.paths[0], args.paths[1])))


if __name__ == "__main__":
    main()
