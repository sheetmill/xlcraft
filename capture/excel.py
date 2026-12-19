"""Excel for Mac driven through AppleScript: a list of steps on a new workbook, then a saved copy.

A probe gives steps (``Step``) and reads (``Read``); :func:`run` writes them as one AppleScript
program, has Excel make a new workbook, take the steps on its first sheet, answer the reads while
the workbook is open, save a copy and close it without saving. Texts are written into the program
as AppleScript expressions, every character outside printable ASCII by its code, so a probe's
inputs reach Excel exactly.

The steps use Excel's object model: ``formula`` sets a cell as text entered into it is taken
(the object model's counterpart of typing), ``value`` as a script's assignment of a value.
"""

from __future__ import annotations

import datetime as dt
import json
import os
import platform
import plistlib
import re
import subprocess
import tempfile
from dataclasses import dataclass
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
BUILD = ROOT / "capture" / "build"
# Excel's sandbox lets it save here without asking for access to a folder.
CONTAINER = Path.home() / "Library/Containers/com.microsoft.Excel/Data/Documents/xlcraft"


@dataclass(frozen=True)
class Step:
    """One step: ``kind`` is ``formula``, ``value_text``, ``value_number``, ``number_format``,
    ``font_size``, ``wrap``, ``row_height``, ``column_width`` or ``clear``; ``ref`` a cell, row
    (``"3:3"``) or column (``"B:B"``); ``arg`` the text, number or flag."""

    kind: str
    ref: str
    arg: str | float | bool | None = None


@dataclass(frozen=True)
class Read:
    """One reading while the workbook is open: ``text`` (a cell's displayed text), ``height``
    (a row's height, ``ref`` a cell in it) or ``width`` (a column's width, ``ref`` a cell in it)."""

    key: str
    kind: str
    ref: str


def literal(text: str) -> str:
    """``text`` as an AppleScript expression: printable ASCII in quotes, the rest by code."""
    pieces: list[str] = []
    plain = ""
    for ch in text:
        if 32 <= ord(ch) < 127:
            plain += "\\\\" if ch == "\\" else '\\"' if ch == '"' else ch
            continue
        if plain:
            pieces.append(f'"{plain}"')
            plain = ""
        pieces.append(f"(character id {ord(ch)})")  # tab and line feed too: no constants
    if plain or not pieces:
        pieces.append(f'"{plain}"')
    return "(" + " & ".join(pieces) + ")"


def _number(value: float) -> str:
    return repr(float(value)) if not float(value).is_integer() else str(int(value))


def _step(step: Step) -> str:
    target = f"range {literal(step.ref)} of s"
    match step.kind:
        case "formula":
            assert isinstance(step.arg, str)
            return f"set formula of {target} to {literal(step.arg)}"
        case "value_text":
            assert isinstance(step.arg, str)
            return f"set value of {target} to {literal(step.arg)}"
        case "value_number":
            assert isinstance(step.arg, int | float)
            return f"set value of {target} to {_number(step.arg)}"
        case "number_format":
            assert isinstance(step.arg, str)
            return f"set number format of {target} to {literal(step.arg)}"
        case "font_size":
            assert isinstance(step.arg, int | float)
            return f"set font size of font object of {target} to {_number(step.arg)}"
        case "wrap":
            return f"set wrap text of {target} to {'true' if step.arg else 'false'}"
        case "row_height":
            assert isinstance(step.arg, int | float)
            return f"set row height of {target} to {_number(step.arg)}"
        case "column_width":
            assert isinstance(step.arg, int | float)
            return f"set column width of {target} to {_number(step.arg)}"
        case "clear":
            return f"clear contents {target}"
    raise ValueError(f"unknown step: {step.kind}")


def _read(read: Read) -> str:
    what = {"text": "string value", "height": "row height", "width": "column width"}[read.kind]
    return (
        f"set out to out & {literal(read.key)} & tb & "
        f"(({what} of range {literal(read.ref)} of s) as text) & lf"
    )


def program(steps: list[Step], reads: list[Read]) -> str:
    """The AppleScript program: argument 1 is the copy's path; returns the readings."""
    body = "\n".join("\t\t\t" + _step(s) for s in steps)
    readings = "\n".join("\t\t\t" + _read(r) for r in reads)
    return f"""on run argv
	set xlCopy to item 1 of argv
	set out to ""
	-- taken before the tell block: inside it, tab names Excel's own class
	set tb to tab
	set lf to linefeed
	tell application "Microsoft Excel"
		set display alerts to false
		set wb to make new workbook
		try
			set s to worksheet 1 of wb
{body}
			calculate
{readings}
			save workbook as wb filename xlCopy file format workbook normal file format
			close active workbook saving no
			set display alerts to true
		on error errMsg number errNum
			try
				close wb saving no
			end try
			set display alerts to true
			error errMsg number errNum
		end try
	end tell
	return out
end run
"""


def run(suite: str, steps: list[Step], reads: list[Read]) -> tuple[dict[str, str], Path]:
    """Run the steps in Excel; returns the readings by key and the saved copy's path.

    The copy is saved in Excel's sandbox container, where saving needs no access prompt.
    """
    BUILD.mkdir(parents=True, exist_ok=True)
    source = BUILD / f"{suite}.applescript"
    source.write_text(program(steps, reads), encoding="utf-8")
    CONTAINER.mkdir(parents=True, exist_ok=True)
    copy = Path(tempfile.mkdtemp(prefix=f"{suite}-", dir=CONTAINER)) / f"{suite}.xlsx"
    done = subprocess.run(
        ["osascript", str(source), str(copy)], capture_output=True, text=True, check=False
    )
    if done.returncode != 0:
        raise SystemExit(f"osascript failed ({done.returncode}): {done.stderr.strip()}")
    (BUILD / f"{suite}.out").write_text(done.stdout, encoding="utf-8")
    readings = {"excel_version": excel_version()}
    for line in done.stdout.replace("\r", "\n").splitlines():
        if line:
            key, _, value = line.partition("\t")
            readings[key] = value
    return readings, copy


def excel_version() -> str:
    """Excel's version and build, from its application bundle."""
    info = Path("/Applications/Microsoft Excel.app/Contents/Info.plist")
    if not info.exists():
        return "unknown"
    with info.open("rb") as f:
        plist = plistlib.load(f)
    return f"{plist.get('CFBundleShortVersionString', '?')} ({plist.get('CFBundleVersion', '?')})"


def note_run(prefix: str) -> None:
    """Note a Mac run's Excel and date, as the run starts, for :func:`mac_head`.

    No file on the Mac states the license plainly, so the edition is given by the person
    capturing, in ``XLCRAFT_EXCEL_EDITION``; the run stops without it. The update channel is
    Microsoft AutoUpdate's setting.
    """
    edition = os.environ.get("XLCRAFT_EXCEL_EDITION", "").strip()
    if not edition:
        raise SystemExit(
            "state the Excel edition (Excel > About Excel): XLCRAFT_EXCEL_EDITION='Microsoft 365'"
        )

    def setting(domain: str, name: str) -> str:
        done = subprocess.run(
            ["defaults", "read", domain, name], capture_output=True, text=True, check=False
        )
        return done.stdout.strip() or "unknown"

    run = {
        "excel": excel_version(),
        "edition": edition,
        "channel": setting("com.microsoft.autoupdate2", "ChannelName"),
        "locale": setting("-g", "AppleLocale"),
        "date": dt.date.today().isoformat(),
    }
    BUILD.mkdir(parents=True, exist_ok=True)
    (BUILD / f"{prefix}_mac_run.json").write_text(json.dumps(run, indent=1) + "\n")


def mac_head(command: str, results: Path, prefix: str, note: str = "") -> str:
    """A Mac recording's header line, from what :func:`note_run` left in ``results``.

    ``command``: the script and its action; ``note``: what else the header says. Results from
    before :func:`note_run` hold no note: their header says "Excel for Mac" alone, and
    CAPTURING.md which one it was ("The Mac runs of the chart captures").
    """
    noted = results / f"{prefix}_mac_run.json"
    if not noted.exists():
        return f"# capture/{command}; Excel for Mac{note}"
    run = json.loads(noted.read_text(encoding="utf-8"))
    return (
        f"# capture/{command}; Excel for Mac {run['excel']}, {run['edition']}, update channel "
        f"{run['channel']}, {run['locale']}{note}; {run['date']}"
    )


def headed(columns: str, lines: list[str]) -> str:
    """A recording's text: its header line, ``lines[0]``, the column names, the rest.

    Where the header is a Windows job's, or a Mac run's from before :func:`note_run`, the column
    names come first, as in the recordings committed so.
    """
    above = re.match(r"# .*; Excel for Mac \d", lines[0]) is not None
    top = [lines[0], columns] if above else [columns, lines[0]]
    return "\n".join(top + lines[1:]) + "\n"


def escape(text: str) -> str:
    """A text for one TSV field: backslash, tab, line feed and return written as escapes."""
    return text.replace("\\", "\\\\").replace("\t", "\\t").replace("\n", "\\n").replace("\r", "\\r")


def header(suite: str, version: str, method: str) -> list[str]:
    """The capture's header lines."""
    return [
        f"# suite: {suite}",
        f"# excel: Excel for Mac {version}",
        f"# macos: {platform.mac_ver()[0] or 'unknown'}",
        "# regional settings: en-US",
        f"# date: {dt.date.today().isoformat()}",
        f"# method: {method}",
    ]
