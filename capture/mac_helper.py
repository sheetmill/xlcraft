"""The Mac VM's capture helper: VBA macros for what Excel for Mac's AppleScript cannot set.

A helper for the Mac captures, not a capture: nothing here runs on its own. ``CaptureHelper.xlsm``
holds one module, whose source is ``capture/CaptureHelper.bas``: ``SetPaperSize(sheet, size)``,
``FitAutomatic(sheet)``, ``SortByColor`` and ``SortByIcon``. To make it, import that file into a
new workbook in Excel for Mac's Visual Basic Editor (File > Import File) and save it as a
macro-enabled workbook; it goes in a folder of its own directly under Excel's container,
``~/Library/Containers/com.microsoft.Excel/Data/<folder>/CaptureHelper.xlsm``, where Excel may
open it. :data:`HELPER_SHA256` pins the workbook the committed captures used: one made anew has
a SHA-256 of its own, to be set there. :func:`open_helper` finds it
by its SHA-256, opens it without waiting and clicks "Enable Macros" in the prompt that open
raises (the prompt names no file: it is accepted only while this open is pending, and the
workbooks a capture makes hold no macros); :func:`run_macro` calls one of its macros on the
active workbook's sheet; :func:`close_helper` closes it unsaved. The workbook under test stays
``.xlsx``.
"""

from __future__ import annotations

import hashlib
import subprocess
import time
from pathlib import Path

CONTAINER = Path.home() / "Library/Containers/com.microsoft.Excel/Data"
NAME = "CaptureHelper.xlsm"  # in a folder of the container, checked by its SHA-256
HELPER_SHA256 = "c0f1d7b031cf6a931e5d8f12d4c617c2213e36a6ce2d48d1734f86bb8a9c5817"
_TELL = 'tell application "Microsoft Excel"\n'
# every window's static texts, text areas and buttons (a prompt's text holds line breaks)
_WINDOWS = """
tell application "System Events" to tell process "Microsoft Excel"
  set out to {}
  repeat with w in windows
    set t to ""
    repeat with e in (static texts of w)
      try
        set t to t & (value of e as text) & " | "
      end try
    end repeat
    repeat with e in (text areas of w)
      try
        set t to t & "text area: " & (value of e as text) & " | "
      end try
    end repeat
    set b to {}
    repeat with e in (buttons of w)
      try
        set end of b to (name of e as text)
      end try
    end repeat
    set AppleScript's text item delimiters to ","
    set end of out to (name of w as text) & " || " & t & " || " & (b as text)
  end repeat
  set AppleScript's text item delimiters to linefeed
  return out as text
end tell
"""
# the prompt's window has no name: click the button in whichever window holds it
_CLICK = """
tell application "System Events" to tell process "Microsoft Excel"
  repeat with w in windows
    if exists (button "Enable Macros" of w) then
      click button "Enable Macros" of w
      return "clicked"
    end if
  end repeat
  return "no prompt"
end tell
"""


def _run(script: str) -> str:
    r = subprocess.run(["osascript", "-e", script], capture_output=True, text=True, timeout=60,
                       check=False)  # fmt: skip
    return (r.stdout + r.stderr).strip()


def open_helper(log: dict[str, object]) -> bool:
    """Open the checked helper with its macros enabled; ``False`` (and why, in ``log``) if not."""
    found = [
        path
        for path in sorted(CONTAINER.glob(f"*/{NAME}"))
        # inside the container itself (its Desktop is a link out of it, which Excel cannot open)
        if path.resolve().is_relative_to(CONTAINER.resolve())
        and hashlib.sha256(path.read_bytes()).hexdigest() == HELPER_SHA256
    ]
    if not found:
        log["helper"] = f"no {NAME} with the recorded SHA-256 in Excel's container"
        return False
    helper = found[0]  # copies with that checksum are the same file
    opener = subprocess.Popen(  # returns once the prompt is answered
        ["osascript", "-e", f'{_TELL}open workbook workbook file name "{helper}"\nend tell'],
        stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
    )  # fmt: skip
    text = ""
    for _ in range(40):
        time.sleep(0.5)
        text = _run(_WINDOWS)
        if "Enable Macros" not in text:
            continue
        if "This workbook contains macros" in text:
            log["helper"] = _run(_CLICK)
            try:
                opener.communicate(timeout=60)
            except subprocess.TimeoutExpired:
                opener.kill()
                log["helper"] = "the helper's open did not return within 60 s"
                return False
            return True
        _run('tell application "System Events" to key code 53')  # not the macro prompt
        log["helper"] = "declined a window that was not the macro prompt"
        break
    else:
        log["helper"] = "no macro prompt"
    opener.kill()
    out, err = opener.communicate()
    log["helper_detail"] = {"path": helper.parent.name, "open": (out + err).strip()[:400],
                            "windows": text[:600]}  # fmt: skip
    return False


def run_macro(macro: str, *args: object) -> str:
    """``run VB macro`` of the helper's ``macro`` with ``args`` (texts quoted), its output."""
    given = " ".join(
        f'arg{i} "{a}"' if isinstance(a, str) else f"arg{i} {a}" for i, a in enumerate(args, 1)
    )
    return _run(f'{_TELL}run VB macro "{NAME}!{macro}" {given}\nend tell')


def close_helper() -> str:
    return _run(f'{_TELL}close workbook "{NAME}" saving no\nend tell')
