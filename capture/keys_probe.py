"""Text typed into cells by real keystrokes in Excel for Mac, and whether typing widens a column.

    uv run python -m capture.keys_probe cases     # list the inputs, touching nothing
    uv run python -m capture.keys_probe run       # drive Excel; writes tests/captures/keys_mac.tsv

The inputs and layout are ``typing_jobs``' (without the texts that may open Excel's formula-error
message box). Each is typed into its cell through System Events, in edit mode, and ended with
Return: a line break by Control+Option+Return; a tab, and any character a US keyboard does not
type, put on the clipboard and pasted with Command+V while the cell is being edited. Before every
input the screen must be unlocked and Excel frontmost, or the run stops. Then four entries typed
into narrow columns (``REFIT``) show whether typing widens a column. The workbook is saved as a
copy in Excel's container and read for what each cell stores.
"""

from __future__ import annotations

import argparse
import json
import re
import subprocess
import time

import xlio

from capture.excel import CONTAINER, ROOT, escape, excel_version, header
from capture.typing_jobs import NOT_TYPED, TARGETS, inputs

OUT = ROOT / "tests" / "captures" / "keys_mac.tsv"
# column, number format or None, typed text
REFIT = [
    ("K", "#,##0.00", "1234567.89"),
    ("M", "mmmm d, yyyy", "12/25/2025"),
    ("O", None, "$1,234,567.89"),
    ("Q", None, "123456789012"),
]
TYPABLE = re.compile(r"[ -~]+")


def osascript(script: str, language: str = "AppleScript") -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        ["osascript", "-l", language, "-e", script],
        capture_output=True,
        text=True,
        timeout=60,
        check=False,
    )


def quoted(text: str) -> str:
    return '"' + text.replace("\\", "\\\\").replace('"', '\\"') + '"'


def screen_locked() -> bool:
    js = (
        'ObjC.import("CoreGraphics"); var d = ObjC.deepUnwrap(ObjC.castRefToObject('
        "$.CGSessionCopyCurrentDictionary())); JSON.stringify(d || {})"
    )
    r = osascript(js, "JavaScript")
    return bool(json.loads(r.stdout or "{}").get("CGSSessionScreenIsLocked"))


def frontmost() -> str:
    return osascript(
        'tell application "System Events" to get name of first process whose frontmost is true'
    ).stdout.strip()


def key_lines(text: str) -> list[str]:
    """System Events lines typing ``text`` in edit mode, then Return."""
    lines: list[str] = []
    for part in re.split(r"(\n)", text):
        if part == "\n":
            lines.append("key code 36 using {control down, option down}")
            continue
        for run in re.split(r"([ -~]+)", part):
            if not run:
                continue
            if TYPABLE.fullmatch(run):
                lines.append(f"keystroke {quoted(run)}")
            else:  # a tab or a character a US keyboard does not type: pasted while editing
                lines.append(f"set the clipboard to {quoted(run)}")
                lines.append('keystroke "v" using command down')
            lines.append("delay 0.05")
    lines.append("key code 36")
    return lines


def type_into(ref: str, text: str) -> str | None:
    """Type ``text`` into ``ref``; an error text when the run must stop."""
    if screen_locked():
        return "the screen is locked"
    osascript(
        f'tell application "Microsoft Excel"\nactivate\nselect range {quoted(ref)} of active sheet'
        "\nend tell\ndelay 0.3"
    )
    front = frontmost()
    if front != "Microsoft Excel":
        return f"the frontmost process is {front!r}"
    typed = osascript(
        'tell application "System Events"\n' + "\n".join(key_lines(text)) + "\nend tell\ndelay 0.5"
    )
    return typed.stderr.strip() or None


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["cases", "run"])
    args = parser.parse_args()
    items = [i for i in inputs() if i.text not in NOT_TYPED]
    if args.action == "cases":
        for item in items:
            print(item.key, item.ref, json.dumps(item.text), sep="\t")
        print(f"{len(items)} inputs, {len(REFIT)} refit entries")
        return
    CONTAINER.mkdir(parents=True, exist_ok=True)
    copy = CONTAINER / "keys_mac.xlsx"
    copy.unlink(missing_ok=True)
    # AutoComplete changes what typing stores (a column's earlier entries); off, as on Windows.
    auto = osascript(
        'tell application "Microsoft Excel"\nset enable autocomplete to false\n'
        "return enable autocomplete\nend tell"
    )
    autocomplete = auto.stdout.strip() or f"unknown ({auto.stderr.strip()[:80]})"
    setup = ['tell application "Microsoft Excel"', "activate", "make new workbook", "delay 1"]
    for column, code in TARGETS.values():
        if code is not None:
            setup.append(f'set number format of range "{column}:{column}" of active sheet to '
                         f"{quoted(code)}")  # fmt: skip
    for column, code, _ in REFIT:
        if code is not None:
            setup.append(
                f'set number format of range "{column}2" of active sheet to {quoted(code)}'
            )
    setup.append("end tell")
    made = osascript("\n".join(setup))
    if made.returncode:
        raise SystemExit(made.stderr.strip())
    started = time.monotonic()
    stopped = ""
    reads: dict[str, str] = {}
    try:
        for item in items:
            stopped = type_into(item.ref, item.text) or ""
            if stopped:
                stopped = f"{item.key}: {stopped}"
                break
        for column, _, text in REFIT if not stopped else []:
            stopped = type_into(f"{column}2", text) or ""
            if stopped:
                break
            got = osascript(
                f'tell application "Microsoft Excel" to get {{column width of range "{column}2" of '
                f'active sheet, string value of range "{column}2" of active sheet}}'
            )
            reads[column] = got.stdout.strip()
        osascript(
            'tell application "Microsoft Excel"\nset display alerts to false\n'
            f"save workbook as active workbook filename {quoted(str(copy))} "
            "file format workbook normal file format\nset display alerts to true\nend tell"
        )
    finally:
        osascript('tell application "Microsoft Excel" to close active workbook saving no')
    seconds = time.monotonic() - started
    lines = header("keys_mac", excel_version(), "System Events keystrokes in edit mode")
    lines.append(f"# autocomplete during typing: {autocomplete}")
    lines.append(
        f"# typing seconds: {seconds:.0f}" + (f"; stopped at {stopped}" if stopped else "")
    )
    lines.append(
        "key\ttarget\tinput\tpasted\ttype\tvalue\tformula\tnumber_format\tquote_prefix\twrap"
    )
    with xlio.open(copy) as book:
        sheet = book.sheet(0)
        styles = book.styles
        cells = {(c.row, c.column): c for c in sheet.cells()}
        for item in items:
            col = ord(item.ref[0]) - ord("A") + 1
            cell = cells.get((int(item.ref[1:]), col))
            fmt = styles.cell_formats[cell.style] if cell is not None else None
            value = "" if cell is None or cell.value is None else repr(cell.value)
            formula = "" if cell is None or cell.formula is None else cell.formula.text or ""
            pasted = str(int(bool(re.search(r"[^ -~\n]", item.text))))
            fields = [
                item.key, item.target, escape(item.text), pasted,
                "blank" if cell is None else str(cell.type), escape(value), escape(formula),
                "" if fmt is None else escape(fmt.number_format or str(fmt.number_format_id)),
                "" if fmt is None else str(int(fmt.quote_prefix)),
                "" if fmt is None or fmt.alignment is None else str(int(fmt.alignment.wrap_text)),
            ]  # fmt: skip
            lines.append("\t".join(fields))
        lines.append("# refit: column\ttyped\tlive (width, shown)\tfile width\tcustom\tbest_fit")
        for column, _, text in REFIT:
            n = ord(column) - ord("A") + 1
            found = next((c for c in sheet.columns if c.min <= n <= c.max), None)
            width = "" if found is None or found.width is None else repr(found.width)
            custom = "" if found is None else str(int(found.custom_width))
            best = "" if found is None else str(int(found.best_fit))
            live = escape(reads.get(column, ""))
            lines.append(f"# refit: {column}\t{text}\t{live}\t{width}\t{custom}\t{best}")
    copy.unlink(missing_ok=True)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(
        f"{len(items)} inputs written to {OUT.relative_to(ROOT)}"
        + (f"; {stopped}" if stopped else "")
    )


if __name__ == "__main__":
    main()
