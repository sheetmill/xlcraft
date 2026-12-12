"""Checks after the typing capture: text against the Text format, a spill's size, identities.

    uv run python -m capture.checks job DIR            # write the Windows job (needs nothing run)
    uv run python -m capture.checks mac                # drive Excel for Mac; writes checks_mac.tsv
    uv run python -m capture.checks read RESULT_DIR    # the Windows job's result, as lines

Text against the Text format, step by step (each step's saved copy read for what the cell
stores): (a) ``=A1`` typed into a cell formatted Text; (b) its format switched to General; (c)
F2 and Enter, nothing changed; (d) a General cell holding ``=A1``, switched to Text, then A1
changed; (e) F2 and Enter there; (f) ``'=A1`` typed into a General cell; (g) the same text set
through the object model. The spill: ``=A1:A3`` typed and set, read over three cells. Identity:
a new workbook saved, and an existing file whose author is someone else opened and saved, with
the document properties Excel writes. On the Mac also: whether Excel has a user name, a legacy
note's author, and retyped inputs (slower keys; ``£`` and ``¥`` by Option+3 and Option+Y).
Every name of a person but the two the file plants is recorded as ``<user name>``. What ``mac``
writes, ``tests/captures/checks_mac.tsv``, is not committed.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import time
import zipfile
from pathlib import Path
from typing import Any

import xlio

from capture.excel import CONTAINER, ROOT, escape, excel_version, header

OTHER_CORE = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties \
xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" \
xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" \
xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>Someone Else</dc:creator>\
<cp:lastModifiedBy>Another Person</cp:lastModifiedBy>\
<dcterms:created xsi:type="dcterms:W3CDTF">2020-01-01T00:00:00Z</dcterms:created>\
<dcterms:modified xsi:type="dcterms:W3CDTF">2020-01-02T00:00:00Z</dcterms:modified>\
</cp:coreProperties>"""
STEPS = "abcdefg"


def other_author_file(path: Path) -> Path:
    """A workbook whose document properties name other people (from the tests' writer)."""
    from tests.workbooks import SUM, write

    write(path, SUM)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["docProps/core.xml"] = OTHER_CORE.encode()
    types = (
        parts["[Content_Types].xml"]
        .decode()
        .replace(
            "</Types>",
            '<Override PartName="/docProps/core.xml" '
            'ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>',
        )
    )
    parts["[Content_Types].xml"] = types.encode()
    rels = (
        parts["_rels/.rels"]
        .decode()
        .replace(
            "</Relationships>",
            '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/package/2006/'
            'relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>',
        )
    )
    parts["_rels/.rels"] = rels.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def _keys(*items: Any) -> list[Any]:
    return [*items, {"key": "enter"}]


def windows_job(stamp: str) -> dict[str, Any]:
    read = {"op": "read", "props": ["text", "value2", "formula2", "number_format"]}
    text_steps: list[dict[str, Any]] = [
        {"op": "new_workbook"},
        {"op": "set_text", "range": "A1", "text": [["1"]]},
        {"op": "format", "range": "B1", "number_format": "@"},
        {"op": "type_keys", "id": "a", "range": "B1", "text": _keys("=A1")},
        {**read, "id": "read_a", "range": "B1"},
        {"op": "save_as", "name": "step_a.xlsx", "format": "xlsx"},
        {"op": "format", "range": "B1", "number_format": "General"},
        {**read, "id": "read_b", "range": "B1"},
        {"op": "save_as", "name": "step_b.xlsx", "format": "xlsx"},
        {"op": "type_keys", "id": "c", "range": "B1", "text": _keys({"key": "f2"})},
        {**read, "id": "read_c", "range": "B1"},
        {"op": "save_as", "name": "step_c.xlsx", "format": "xlsx"},
        {"op": "set_text", "range": "C1", "text": [["=A1"]]},
        {"op": "format", "range": "C1", "number_format": "@"},
        {"op": "set_text", "range": "A1", "text": [["2"]]},
        {"op": "calculate", "kind": "normal"},
        {**read, "id": "read_d", "range": "C1"},
        {"op": "save_as", "name": "step_d.xlsx", "format": "xlsx"},
        {"op": "type_keys", "id": "e", "range": "C1", "text": _keys({"key": "f2"})},
        {**read, "id": "read_e", "range": "C1"},
        {"op": "save_as", "name": "step_e.xlsx", "format": "xlsx"},
        {"op": "type_keys", "id": "f", "range": "D1", "text": _keys("'=A1")},
        {"op": "set_text", "id": "g", "range": "E1", "text": [["'=A1"]]},
        {**read, "id": "read_fg", "range": "D1:E1"},
        {"op": "save_as", "name": "step_fg.xlsx", "format": "xlsx"},
    ]
    spill_steps: list[dict[str, Any]] = [
        {"op": "new_workbook"},
        {"op": "set_text", "range": "A1", "text": [["1"], ["2"], ["3"]]},
        {"op": "type_keys", "id": "typed", "range": "C1", "text": _keys("=A1:A3")},
        {"op": "set_text", "id": "set", "range": "E1", "text": [["=A1:A3"]]},
        {"op": "calculate", "kind": "normal"},
        {**read, "id": "read_spill", "range": "C1:E3"},
    ]
    new_steps = [
        {"op": "new_workbook"},
        {"op": "set_text", "range": "A1", "text": [["x"]]},
        {"op": "save_as", "name": "identity_new.xlsx", "format": "xlsx"},
    ]
    existing_steps = [
        {"op": "open"},
        {"op": "set_text", "range": "B1", "text": [["y"]]},
        {"op": "save_as", "name": "identity_existing.xlsx", "format": "xlsx"},
    ]
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-checks",
        "package": "xlcraft",
        "purpose": "xlcraft checks: text against the Text format, a spill's size, identities",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [
            {"steps": text_steps},
            {"steps": spill_steps},
            {"steps": new_steps},
            {"file": "other_author.xlsx", "steps": existing_steps},
        ],
    }


def stored(path: Path, refs: list[str]) -> dict[str, str]:
    """What each cell stores in a saved copy: type, value, formula, xf, number format, prefix."""
    out = {}
    with xlio.open(path) as book:
        styles = book.styles
        cells = {f"{chr(64 + c.column)}{c.row}": c for c in book.sheet(0).cells()}
        for ref in refs:
            c = cells.get(ref)
            if c is None:
                out[ref] = "blank"
                continue
            f = styles.cell_formats[c.style]
            formula = None if c.formula is None else c.formula.text
            fmt = f.number_format or str(f.number_format_id)
            out[ref] = (
                f"type={c.type} value={c.value!r} formula={formula!r} xf={c.style} "
                f"numfmt={fmt} quote_prefix={int(f.quote_prefix)}"
            )
    return out


def core(path: Path) -> str:
    """The document properties' people and times."""
    with zipfile.ZipFile(path) as z:
        if "docProps/core.xml" not in z.namelist():
            return "no core.xml"
        xml = z.read("docProps/core.xml").decode()
    found = re.findall(
        r"<(dc:creator|cp:lastModifiedBy|dcterms:created|dcterms:modified)[^>]*>([^<]*)", xml
    )
    return "; ".join(
        f"{k}={_person(v) if k in ('dc:creator', 'cp:lastModifiedBy') else v}" for k, v in found
    )


def _person(name: str) -> str:
    """A name the file planted, kept; any other, the user's own, recorded as ``<user name>``."""
    return name if name in ("", "Someone Else", "Another Person") else "<user name>"


def read(result_dir: Path) -> list[str]:
    result = json.loads((result_dir / "result.json").read_text(encoding="utf-8"))
    lines = ["# " + json.dumps(result["header"], sort_keys=True)]
    for book in result["workbooks"]:
        for step in book["steps"]:
            if step.get("op") in ("read", "type_keys", "set_text") and step.get("id"):
                lines.append(f"{step['id']}\t{step['status']}\t{json.dumps(step.get('result'))}")
    art = result_dir / "artifacts"
    for step, refs in (("a", ["B1"]), ("b", ["B1"]), ("c", ["B1"]), ("d", ["C1"]),
                       ("e", ["C1"]), ("fg", ["D1", "E1"])):  # fmt: skip
        for ref, text in stored(art / f"step_{step}.xlsx", refs).items():
            lines.append(f"file_{step}\t{ref}\t{text}")
    for name in ("identity_new", "identity_existing"):
        lines.append(f"{name}\t{core(art / f'{name}.xlsx')}")
    return lines


# The Mac: our own AppleScript and System Events keystrokes ----------------------------------


def _osa(script: str) -> str:
    from capture.keys_probe import osascript

    done = osascript(script)
    return (
        done.stdout.strip() + (" ERR " + done.stderr.strip() if done.returncode else "")
    ).strip()


def _type(ref: str, lines: list[str]) -> str:
    """Type in ``ref`` with System Events lines, checks first (as keys_probe), then Return."""
    from capture.keys_probe import frontmost, screen_locked

    if screen_locked():
        return "stopped: the screen is locked"
    _osa(f'tell application "Microsoft Excel"\nactivate\nselect range "{ref}" of active sheet\n'
         "end tell\ndelay 0.4")  # fmt: skip
    if frontmost() != "Microsoft Excel":
        return "stopped: Excel is not frontmost"
    body = "\n".join([*lines, "delay 0.2", "key code 36"])
    return _osa(f'tell application "System Events"\n{body}\nend tell\ndelay 0.8')


def _slow(text: str) -> list[str]:
    return [f'keystroke "{ch}"\ndelay 0.15' for ch in text]


def _save(path: Path) -> None:
    _osa(f'tell application "Microsoft Excel"\nset display alerts to false\n'
         f'save workbook as active workbook filename "{path}" file format workbook normal file '
         "format\nset display alerts to true\nend tell")  # fmt: skip


def _fmt(ref: str, code: str) -> None:
    _osa(f'tell application "Microsoft Excel" to set number format of range "{ref}" of active '
         f'sheet to "{code}"')  # fmt: skip


def _shown(ref: str) -> str:
    return _osa(f'tell application "Microsoft Excel" to get {{string value, formula}} of range '
                f'"{ref}" of active sheet')  # fmt: skip


def mac() -> list[str]:
    CONTAINER.mkdir(parents=True, exist_ok=True)
    out = CONTAINER / "checks"
    shutil.rmtree(out, ignore_errors=True)
    out.mkdir()
    lines = header("checks_mac", excel_version(), "AppleScript and System Events keystrokes")
    user = _osa('tell application "Microsoft Excel" to get user name')
    lines.append(f"user_name_set\t{bool(user.strip())}")  # whether one is set, never the name
    started = time.monotonic()
    _osa('tell application "Microsoft Excel"\nset enable autocomplete to false\nactivate\n'
         "make new workbook\nend tell\ndelay 1")  # fmt: skip
    try:
        # Rechecks: slower keys; Option+3 and Option+Y for £ and ¥ on a US keyboard.
        _fmt("A1", "0%")
        lines.append(f"recheck_5pct\t{_type('A1', _slow('5%'))}\t{_shown('A1')}")
        lines.append(f"recheck_1234\t{_type('A2', _slow('1:2:3:4'))}\t{_shown('A2')}")
        pound = ['keystroke "3" using option down', "delay 0.15", *_slow("5")]
        yen = ['keystroke "y" using option down', "delay 0.15", *_slow("5")]
        lines.append(f"recheck_pound\t{_type('A3', pound)}\t{_shown('A3')}")
        lines.append(f"recheck_yen\t{_type('A4', yen)}\t{_shown('A4')}")
        _save(out / "rechecks.xlsx")
        lines += [f"file_rechecks\t{k}\t{v}" for k, v in
                  stored(out / "rechecks.xlsx", ["A1", "A2", "A3", "A4"]).items()]  # fmt: skip
        # Text against the Text format; Control+U edits a cell on the Mac (F2 on Windows).
        edit = ['keystroke "u" using control down', "delay 0.2"]
        _osa('tell application "Microsoft Excel" to set value of range "C1" of active sheet to 1')
        _fmt("D1", "@")
        lines.append(f"a\t{_type('D1', _slow('=C1'))}\t{_shown('D1')}")
        _save(out / "step_a.xlsx")
        _fmt("D1", "General")
        lines.append(f"b\t\t{_shown('D1')}")
        _save(out / "step_b.xlsx")
        lines.append(f"c\t{_type('D1', edit)}\t{_shown('D1')}")
        _save(out / "step_c.xlsx")
        _osa(
            'tell application "Microsoft Excel" to set formula of range "E1" of active '
            'sheet to "=C1"'
        )
        _fmt("E1", "@")
        _osa('tell application "Microsoft Excel"\nset value of range "C1" of active sheet to 2\n'
             "calculate\nend tell")  # fmt: skip
        lines.append(f"d\t\t{_shown('E1')}")
        _save(out / "step_d.xlsx")
        lines.append(f"e\t{_type('E1', edit)}\t{_shown('E1')}")
        _save(out / "step_e.xlsx")
        lines.append(f"f\t{_type('F1', _slow(chr(39) + '=C1'))}\t{_shown('F1')}")
        _osa("tell application \"Microsoft Excel\" to set formula of range \"G1\" of active sheet "
             "to \"'=C1\"")  # fmt: skip
        lines.append(f"g\t\t{_shown('G1')}")
        _save(out / "step_fg.xlsx")
        for step, refs in (("a", ["D1"]), ("b", ["D1"]), ("c", ["D1"]), ("d", ["E1"]),
                           ("e", ["E1"]), ("fg", ["F1", "G1"])):  # fmt: skip
            for ref, text in stored(out / f"step_{step}.xlsx", refs).items():
                lines.append(f"file_{step}\t{ref}\t{text}")
        # A legacy note through the object model: its author.
        lines.append("note\t" + _osa('tell application "Microsoft Excel" to add comment range '
                                     '"H1" of active sheet comment text "note text"'))  # fmt: skip
        _save(out / "identity_new.xlsx")
    finally:
        _osa('tell application "Microsoft Excel" to close active workbook saving no')
    with zipfile.ZipFile(out / "identity_new.xlsx") as z:
        comments = [n for n in z.namelist() if "comments" in n]
        for n in comments:
            xml = z.read(n).decode()
            xml = re.sub(
                r"(<author>)([^<]*)(</author>)", lambda m: m[1] + _person(m[2]) + m[3], xml
            )
            lines.append(f"note_part\t{n}\t{escape(xml[xml.find('<authors') :][:400])}")
    lines.append(f"identity_new\t{core(out / 'identity_new.xlsx')}")
    existing = other_author_file(out / "other_author.xlsx")
    _osa(f'tell application "Microsoft Excel"\nopen workbook workbook file name "{existing}"\n'
         'set value of range "B1" of active sheet to "y"\nend tell')  # fmt: skip
    _save(out / "identity_existing.xlsx")
    _osa('tell application "Microsoft Excel" to close active workbook saving no')
    lines.append(f"identity_existing\t{core(out / 'identity_existing.xlsx')}")
    lines.append(f"# seconds: {time.monotonic() - started:.0f}; date {dt.date.today()}")
    return lines


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "mac", "read"])
    parser.add_argument("dir", nargs="?", type=Path)
    args = parser.parse_args()
    if args.action == "job":
        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        manifest = windows_job(stamp)
        out = args.dir / manifest["job_id"]
        (out / "files").mkdir(parents=True)
        other_author_file(out / "files" / "other_author.xlsx")
        (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
        print(out)
    elif args.action == "read":
        print("\n".join(read(args.dir)))
    else:
        target = ROOT / "tests" / "captures" / "checks_mac.tsv"
        target.write_text("\n".join(mac()) + "\n", encoding="utf-8")
        print(target.relative_to(ROOT))


if __name__ == "__main__":
    main()
