"""Values typed into cells that data validation rules check: ``enter_validation``.

    uv run python -m capture.enter_validation base               # files/enter_validation_base.xlsx
    uv run python -m capture.enter_validation job OUT_DIR        # job: one value typed a copy
    uv run python -m capture.enter_validation record RESULTS     # windows/enter_validation.tsv
    uv run python -m capture.enter_validation mac                # Excel for Mac: drives it
    uv run python -m capture.enter_validation mac-record BUILD   # enter_validation_mac.tsv
    uv run python -m capture.enter_validation base-probe         # the lists probe's base
    uv run python -m capture.enter_validation job-probe OUT_DIR  # job: the lists probe
    uv run python -m capture.enter_validation mac-probe          # the lists probe on the Mac
    uv run python -m capture.enter_validation base-more          # named lists, two areas' base
    uv run python -m capture.enter_validation job-more OUT_DIR   # job: named lists, two areas
    uv run python -m capture.enter_validation mac-more           # the same on the Mac
    uv run python -m capture.enter_validation base-areas         # rules over two areas' base
    uv run python -m capture.enter_validation job-areas OUT_DIR  # job: rules over two areas
    uv run python -m capture.enter_validation mac-areas          # the same on the Mac

The lists probe (``_probe`` after each name, :data:`PROBE_RULES`, :data:`PROBE_CASES`) types into
lists over ranges with and without a blank cell, a blank first or last, all empty, Ignore blank off,
and inline: part of an item, a digit some items hold, texts with spaces around them.

Excel is driven only by the job and the ``mac`` action. The base (:func:`base`, made by xlcraft)
has on sheet ``V`` one rule per row in column B (:data:`RULES`: whole numbers by each operator,
decimals, lists inline and from ranges, another sheet and a name, dates, times, text lengths,
custom formulas, bounds read from an empty cell, each alert style), the cells they read beside
them, a rule over two areas whose corners differ, and a cell formatted as Text. Each case
(:data:`CASES`) types one text into one copy, with Excel's alerts on (Windows: the runner's
``type_keys``; the Mac: System Events' keys), or gives it by the object model (``value``) or a
paste (``paste``). A box is answered as a person backs out of it (Cancel, No, or the Mac's OK),
then Escape. Recorded: the box Excel showed, or none, and the cell's value and formula then.
Operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
"""

from __future__ import annotations

import argparse
import datetime as dt
import io
import json
import shutil
import subprocess
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
CAPTURES = ROOT / "tests" / "captures"
SUITE = "enter_validation"
BASE = CAPTURES / "files" / f"{SUITE}_base.xlsx"
Act = tuple[str, str, str]

# the rules, by name: the row of column B they check, or the range, and the rule's arguments
RULES: dict[str, tuple[str, str, dict[str, Any]]] = {
    "whole_between": ("B2", "WholeNumber", {"operator": "between", "value": 1, "value2": 10}),
    "whole_not_between": (
        "B3", "WholeNumber", {"operator": "not_between", "value": 3, "value2": 7},
    ),
    "whole_equal": ("B4", "WholeNumber", {"operator": "equal", "value": 5}),
    "whole_not_equal": ("B5", "WholeNumber", {"operator": "not_equal", "value": 5}),
    "whole_greater": ("B6", "WholeNumber", {"operator": "greater_than", "value": 5}),
    "whole_less": ("B7", "WholeNumber", {"operator": "less_than", "value": 5}),
    "whole_ge": ("B8", "WholeNumber", {"operator": "greater_than_or_equal", "value": 5}),
    "whole_le": ("B9", "WholeNumber", {"operator": "less_than_or_equal", "value": 5}),
    "decimal": ("B10", "Decimal", {"operator": "between", "value": 1, "value2": 10}),
    "list_inline": ("B11", "List", {"values": ["a", "b", "c"]}),
    "list_spaces": ("B12", "List", {"values": ["a", " b"]}),
    "list_numbers": ("B13", "List", {"values": ["1", "2", "3"]}),
    "list_range": ("B14", "List", {"values": "=$K$1:$K$5"}),
    "list_sheet": ("B15", "List", {"values": "=W!$A$1:$A$3"}),
    "list_name": ("B16", "List", {"values": "=Items"}),
    "list_empty": ("B17", "List", {"values": "=$L$1:$L$3"}),
    "list_empty_strict": ("B18", "List", {"values": "=$L$1:$L$3", "allow_blank": False}),
    "date_between": (
        "B19", "Date",
        {"operator": "between", "value": dt.date(2026, 1, 1), "value2": dt.date(2026, 12, 31)},
    ),
    "date_today": ("B20", "Date", {"operator": "greater_than_or_equal", "value": "=TODAY()"}),
    "time_between": (
        "B21", "Time", {"operator": "between", "value": dt.time(9), "value2": dt.time(17)},
    ),
    "text_length": ("B22", "TextLength", {"operator": "less_than_or_equal", "value": 5}),
    "custom_number": ("B23", "Custom", {"formula": "=ISNUMBER(B23)"}),
    "custom_neighbor": ("B24", "Custom", {"formula": "=B24>C24"}),
    "custom_unique": ("B25:B27", "Custom", {"formula": "=COUNTIF($B$25:$B$27,B25)=1"}),
    "custom_dependent": ("B28", "Custom", {"formula": "=D28<10"}),
    "custom_value": ("B29", "Custom", {"formula": "=B29"}),
    "custom_error": ("B30", "Custom", {"formula": "=1/B30>0"}),
    "bound_blank": ("B31", "WholeNumber", {"operator": "less_than", "value": "=$M$1"}),
    "bound_blank_strict": (
        "B32", "WholeNumber", {"operator": "less_than", "value": "=$M$1", "allow_blank": False},
    ),
    "no_alert": (
        "B33", "WholeNumber",
        {"operator": "between", "value": 1, "value2": 10, "show_error": False},
    ),
    "warning": (
        "B34", "WholeNumber",
        {"operator": "between", "value": 1, "value2": 10, "error_style": "warning"},
    ),
    "information": (
        "B35", "WholeNumber",
        {"operator": "between", "value": 1, "value2": 10, "error_style": "information"},
    ),
    "stop_message": (
        "B36", "WholeNumber",
        {"operator": "between", "value": 1, "value2": 10, "error_title": "Too big",
         "error_message": "From 1 to 10"},
    ),
    "text_cell": ("B37", "WholeNumber", {"operator": "between", "value": 1, "value2": 10}),
}  # fmt: skip
TWO_AREAS = ("D40:D41", "B42:B43")
"""A rule ``=D40>0`` over two areas. Excel measures it from the corner of the area holding the cell
(captures ``enter_validation`` and ``_more``): typed in B42 it reads D40, empty, and fails; in D40
it reads D40 itself. ``_more`` adds D41 and B43, with F41 -1 and D43 7, so that the readings part:
the area's corner passes D41 and fails B43 (it reads D41, empty), the box's corner (B40) fails D41
(F41) and passes B43 (D43), the first area's corner (D40) passes both."""


def _cases() -> dict[str, list[Act]]:
    typed: dict[str, list[str]] = {
        "whole_between": ["5", "1", "10", "11", "0", "5.5", "abc", "TRUE", "#N/A", "5%",
                          "500%", "1e1", "=2+3", "=20", "1/1/1900"],
        "whole_not_between": ["5", "8"], "whole_equal": ["5", "6"],
        "whole_not_equal": ["5", "6"], "whole_greater": ["5", "6"], "whole_less": ["5", "4"],
        "whole_ge": ["5", "4"], "whole_le": ["5", "6"],
        "decimal": ["5.5", "11", "abc", "TRUE", "50%", "=5.5"],
        "list_inline": ["a", "A", "b ", "d", "a,b"],
        "list_spaces": [" b", "b"], "list_numbers": ["1", "1.0", "4"],
        "list_range": ["a", "A", "1", "2", "1/2/2026", "2-Jan-26", "46024", "B", "b"],
        "list_sheet": ["y", "q"], "list_name": ["a", "q"],
        "list_empty": ["x"], "list_empty_strict": ["x"],
        "date_between": ["1/2/2026", "2026-01-02", "46024", "1/2/2026 12:00",
                         "12/31/2026 12:00", "1/2/2027", "abc", "13:00"],
        "date_today": ["1/1/2020", "1/1/2099"],
        "time_between": ["13:30", "8:00", "0.5", "1/2/2026 13:30", "5:00 PM", "25:00", "abc"],
        "text_length": ["abcde", "abcdef", "12345", "123456", "1.234", "1.2345", "1/2/26",
                        "TRUE", "=1/3"],
        "custom_number": ["5", "x", "=1"], "custom_neighbor": ["6", "4"],
        "custom_dependent": ["4", "6"], "custom_value": ["2", "0", "TRUE", "'TRUE", "x"],
        "custom_error": ["0", "5"], "bound_blank": ["5"], "bound_blank_strict": ["5"],
        "no_alert": ["50"], "warning": ["50"], "information": ["50"],
        "stop_message": ["50"], "text_cell": ["5"],
    }  # fmt: skip
    out: dict[str, list[Act]] = {}
    for rule, texts in typed.items():
        cell = RULES[rule][0].split(":")[-1]  # a range's last cell: B27 of custom_unique
        for k, text in enumerate(texts, 1):
            out[f"{rule}_{k}"] = [("type", f"V!{cell}", text)]
    out |= {f"custom_unique_{k}": [("type", "V!B27", t)] for k, t in enumerate("caA", 1)}
    out |= {
        "two_areas_second": [("type", "V!B42", "5")],
        "two_areas_first": [("type", "V!D40", "5")],
        "route_value": [("value", "V!B2", "50")],
        "route_paste": [("paste", "V!B2", "50")],
    }
    return out


CASES = _cases()

PROBE_RULES: dict[str, tuple[str, str, dict[str, Any]]] = {
    "list_blank": ("B2", "List", {"values": "=$K$1:$K$5"}),
    "list_full": ("B3", "List", {"values": "=$N$1:$N$3"}),
    "list_words": ("B4", "List", {"values": ["apple", "banana"]}),
    "list_blank_last": ("B5", "List", {"values": "=$P$1:$P$2"}),
    "list_blank_first": ("B6", "List", {"values": "=$Q$1:$Q$2"}),
    "list_empty": ("B7", "List", {"values": "=$L$1:$L$3"}),
    "list_blank_strict": ("B8", "List", {"values": "=$P$1:$P$2", "allow_blank": False}),
    "list_inline": ("B9", "List", {"values": ["a", "b", "c"]}),
}
_PROBE_TYPED = {
    "list_blank": ["6", "7", "x", "2026", "a "],
    "list_full": ["2", "12", "a ", "A", "1"],
    "list_words": ["ana", "ban", "Banana", "banana "],
    "list_blank_last": ["q"], "list_blank_first": ["q"], "list_empty": ["x"],
    "list_blank_strict": ["q"], "list_inline": ["b ", " b", "d ", "B "],
}  # fmt: skip
PROBE_CASES: dict[str, list[Act]] = {
    f"{rule}_{k}": [("type", f"V!{PROBE_RULES[rule][0]}", text)]
    for rule, texts in _PROBE_TYPED.items()
    for k, text in enumerate(texts, 1)
}
MORE_RULES: dict[str, tuple[str, str, dict[str, Any]]] = {
    "name_blank": ("B2", "List", {"values": "=Items"}),
    "name_full": ("B3", "List", {"values": "=Full"}),
    "range_full": ("B4", "List", {"values": "=$N$1:$N$3"}),
}
_MORE_TYPED = {"name_blank": ["q", "x", "a"], "name_full": ["q", "a"], "range_full": ["q"]}
MORE_CASES: dict[str, list[Act]] = {
    **{
        f"{rule}_{k}": [("type", f"V!{MORE_RULES[rule][0]}", text)]
        for rule, texts in _MORE_TYPED.items()
        for k, text in enumerate(texts, 1)
    },
    "two_areas_first_below": [("type", "V!D41", "5")],
    "two_areas_second_below": [("type", "V!B43", "5")],
    "two_areas_second": [("type", "V!B42", "5")],
    "two_areas_first": [("type", "V!D40", "5")],
}
# rules over the two areas naming other cells, each on a sheet of its own (``_areas``): around
# them -1, but 7 where measuring from the box's corner, B40, reads; -5 typed, which fails if read
AREA_FORMULAS = {"R1": "D40", "R2": "E40", "R3": "D41", "R4": "C39"}
_TYPED_AT = ("D40", "D41", "B42", "B43")
AREAS_CASES: dict[str, list[Act]] = {
    f"{sheet.lower()}_{at.lower()}": [("type", f"{sheet}!{at}", "-5")]
    for sheet in AREA_FORMULAS
    for at in _TYPED_AT
}


def box_reads(ref: str, at: str) -> str:
    """The cell ``ref`` names, measured from the box's corner B40, for a value typed at ``at``."""
    from xlcraft._refs import address, area

    r, c, _, _ = area(ref)
    tr, tc, _, _ = area(at)
    return address(r + tr - 40, c + tc - 2)


PARTS = {
    "": (RULES, CASES), "_probe": (PROBE_RULES, PROBE_CASES), "_more": (MORE_RULES, MORE_CASES),
    "_areas": ({}, AREAS_CASES),
}  # fmt: skip
"""Each suite by its name's suffix: its rules and cases."""


def _base(part: str) -> Path:
    return CAPTURES / "files" / f"{SUITE}{part}_base.xlsx"


def base(path: Path, part: str = "") -> None:
    import xlcraft
    from xlcraft import dv
    from xlcraft._refs import area
    from xlcraft._rules import validation

    if part == "_areas":
        with xlcraft.new() as book:
            book.rename_sheet("Sheet1", "R1")
            for name, ref in AREA_FORMULAS.items():
                sheet = book["R1"] if name == "R1" else book.create_sheet(name, activate=False)
                grid = [[-1] * 8 for _ in range(21)]  # A30:H50
                for at in _TYPED_AT:
                    r, c, _, _ = area(box_reads(ref, at))
                    grid[r - 30][c - 1] = 7
                sheet.set_values("A30", grid)
                rule = validation(dv.Custom(f"={ref}>0"), date1904=False)
                sheet._xlio().add_data_validation([area(a) for a in TWO_AREAS], rule)
            book.save(path)
        return
    with xlcraft.new() as book:
        book.rename_sheet("Sheet1", "V")
        sheet = book["V"]
        for name, (cells, kind, given) in PARTS[part][0].items():
            sheet.set(f"A{cells[1:].split(':')[0]}", name)
            sheet.add_data_validation(cells, getattr(dv, kind)(**given))
        sheet.set_values("K1", [["a"], [1], [dt.date(2026, 1, 2)], [None], ["B"]])
        if part == "_more":
            sheet.set_values("N1", [["a"], [12], ["B"]])
            sheet.set("D42", -1)
            sheet.set("F41", -1)
            sheet.set("D43", 7)
            rule = validation(dv.Custom("=D40>0"), date1904=False)
            sheet._xlio().add_data_validation([area(a) for a in TWO_AREAS], rule)
            book.define_name("Items", "=V!$K$1:$K$5")
            book.define_name("Full", "=V!$N$1:$N$3")
            book.save(path)
            return
        if part:
            sheet.set_values("N1", [["a"], [12], ["B"]])
            sheet.set("P1", "z")
            sheet.set("Q2", "z")
            book.save(path)
            return
        sheet.set("C24", 5)
        sheet.set_values("B25", [["a"], ["b"]])
        sheet.set_formula("D28", "=B28*2")
        sheet.set("D42", -1)
        sheet.format("B37", number_format="@")
        rule = validation(dv.Custom("=D40>0"), date1904=False)
        sheet._xlio().add_data_validation([area(a) for a in TWO_AREAS], rule)
        other = book.create_sheet("W", activate=False)
        other.set_values("A1", [["x"], ["y"], ["z"]])
        book.define_name("Items", "=V!$K$1:$K$5")
        book.save(path)


def _manifest(books: list[dict[str, Any]], part: str) -> dict[str, Any]:
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    name = f"{SUITE}{part}".replace("_", "-")
    return {
        "schema": 1, "job_id": f"xlcraft-{stamp}-{name}", "package": "xlcraft",
        "purpose": "xlcraft data validation: values typed into validated cells",
        "requires": {"edition": "Microsoft 365"}, "workbooks": books,
    }  # fmt: skip


def _step(act: Act) -> dict[str, Any]:
    kind, ref, text = act
    if kind == "type":
        return {"op": "type_keys", "range": ref, "text": [text, {"key": "enter"}], "alerts": True}
    if kind == "value":
        return {"op": "set_text", "range": ref, "text": [[text]]}
    return {"op": "paste_text", "range": ref, "text": text}


def job(root: Path, part: str = "") -> Path:
    books, base_file = [], _base(part)
    for case, acts in PARTS[part][1].items():
        steps = [{"op": "open"}, *({"id": f"{case}__{k}", **_step(a)} for k, a in
                                   enumerate(acts, 1))]  # fmt: skip
        steps.append({"op": "save_as", "name": f"{case}.xlsx", "format": "xlsx"})
        steps.append({"op": "close", "save": False})
        books.append({"file": base_file.name, "steps": steps})
    manifest = _manifest(books, part)
    out = root / manifest["job_id"]
    (out / "files").mkdir(parents=True)
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    shutil.copyfile(base_file, out / "files" / base_file.name)
    return out


def held(data: bytes, ref: str) -> str:
    """The cell's value and formula, as the copy saved holds them."""
    import xlio

    sheet, _, cell = ref.partition("!")
    with xlio.open(io.BytesIO(data)) as book:
        for found in book.sheet(sheet).cells(f"{cell}:{cell}"):
            formula = found.formula.text if found.formula is not None else None
            return f"{found.value!r}" + (f" ={formula}" if formula else "")
    return "None"


def _said(step: dict[str, Any]) -> str:
    """The act's status, Excel's error and the boxes it showed."""
    found = [str(step.get("status", "absent"))]
    error = step.get("error")
    if isinstance(error, dict):
        found.append(str(error.get("description") or error.get("message") or error.get("type")))
    result = step.get("result")
    if isinstance(result, dict):
        for box in [*(result.get("boxes") or []), *(result.get("dialogs") or [])]:
            kept = {k: box[k] for k in ("title", "texts", "text", "buttons") if box.get(k)}
            found.append("box " + json.dumps(kept))
    return "\t".join(" ".join(x.split()) for x in found)


def record(results: Path) -> Path:
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    part = next((p for p in PARTS if p and result["job_id"].endswith(p.replace("_", "-"))), "")
    lines = [f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}; base "
             f"{_base(part).name}"]  # fmt: skip
    for (case, acts), book in zip(PARTS[part][1].items(), result["workbooks"], strict=True):
        steps = {s.get("id"): s for s in book["steps"] if s.get("id")}
        for k, act in enumerate(acts, 1):
            lines.append(f"{case}\t{k}\t{' '.join(act)}\t{_said(steps.get(f'{case}__{k}', {}))}")
        copy = results / "artifacts" / f"{case}.xlsx"
        after = held(copy.read_bytes(), acts[-1][1]) if copy.exists() else "not saved"
        lines.append(f"{case}\t\t{after}")
    target = CAPTURES / "windows" / f"{SUITE}{part}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac(part: str = "") -> None:
    """Make every case in Excel for Mac; copies and a log in ``capture/build``."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import key_lines, osascript, quoted

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def said(script: str) -> str:
        try:
            r = osascript(script)
        except subprocess.TimeoutExpired:  # a box Excel holds open: recorded and backed out next
            return "error timed out, a box open"
        if r.returncode == 0:
            return f"ok {' '.join(r.stdout.split())}".strip()
        return f"error {' '.join(r.stderr.split())[-300:]}"

    def tell(*lines: str) -> str:
        return said('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")

    def person(*lines: str) -> str:
        head = 'tell application "System Events" to tell process "Microsoft Excel"\n'
        return said(head + "\n".join(lines) + "\nend tell")

    def select(ref: str) -> str:
        sheet, _, cells = ref.partition("!")
        return tell("activate", "set display alerts to true",
                    f'activate object worksheet "{sheet}" of active workbook',
                    f'select range "{cells}" of active sheet', "delay 0.5")  # fmt: skip

    def boxes() -> str:
        return person(
            'set out to ""', "repeat with w in windows",
            'if subrole of w is not "AXStandardWindow" then',
            'set out to out & "[" & (name of w) & "] "',
            "repeat with t in (static texts of w)", 'set out to out & (value of t) & " "',
            "end repeat", "repeat with b in (buttons of w)",
            'set out to out & "<" & (name of b) & "> "', "end repeat", "end if", "end repeat",
            "return out",
        ).removeprefix("ok").strip()  # fmt: skip

    def click(*names: str) -> str:
        given = ", ".join(f'"{n}"' for n in names)
        return person("repeat with w in windows", f"repeat with n in {{{given}}}",
                      'if subrole of w is not "AXStandardWindow" and exists button n of w then',
                      "click button n of w", "delay 0.7", "return n as text", "end if",
                      "end repeat", "end repeat")  # fmt: skip

    def made(act: Act) -> str:
        kind, ref, text = act
        sheet, _, cell = ref.partition("!")
        if kind == "value":
            at = f'(range "{cell}" of worksheet "{sheet}" of active workbook)'
            return tell("set display alerts to false", f"set value of {at} to {quoted(text)}")
        select(ref)
        if kind == "paste":
            subprocess.run(["pbcopy"], input=text.encode(), check=True)
            return person('keystroke "v" using command down', "delay 1")
        return person(*key_lines(text), "delay 1")

    for case, acts in PARTS[part][1].items():
        src = CONTAINER / f"{SUITE}_{case}.xlsx"
        shutil.copyfile(_base(part), src)
        opened = tell("activate", "set display alerts to false", f"open workbook workbook file "
                      f'name "{src}" update links do not update links', "delay 0.5")  # fmt: skip
        steps = log["steps"][case] = []
        for act in acts:
            done = made(act)
            box = boxes()
            for _ in range(5):  # a box is answered as a person backs out of it
                if not boxes():
                    break
                click("Cancel", "No", "OK")
            if box:  # No to a validation's question leaves the entry open: Escape cancels it
                person("key code 53", "delay 0.5", "key code 53", "delay 0.5")
            steps.append({"act": " ".join(act), "said": done, "box": box})
        saved = CONTAINER / f"{SUITE}_{case}.mac.xlsx"
        saved.unlink(missing_ok=True)
        save = tell("set display alerts to false", f"save workbook as active workbook filename "
                    f'"{saved}" file format workbook normal file format',
                    "close active workbook saving no")  # fmt: skip
        if saved.exists():
            shutil.copyfile(saved, BUILD / saved.name)
        print(case, opened, steps, save, flush=True)
    tell("set display alerts to true")
    (BUILD / f"{SUITE}{part}_mac.json").write_text(json.dumps(log, indent=1) + "\n")


def mac_record(build: Path) -> Path:
    part = next((p for p in PARTS if p and (build / f"{SUITE}{p}_mac.json").exists()), "")
    log = json.loads((build / f"{SUITE}{part}_mac.json").read_text(encoding="utf-8"))
    lines = [f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}; base {_base(part).name}"]
    for case, acts in PARTS[part][1].items():
        for k, step in enumerate(log["steps"][case], 1):
            box = f"\tbox {step['box']}" if step["box"] else ""
            lines.append(f"{case}\t{k}\t{step['act']}\t{step['said']}{box}")
        copy = build / f"{SUITE}_{case}.mac.xlsx"
        after = held(copy.read_bytes(), acts[-1][1]) if copy.exists() else "not saved"
        lines.append(f"{case}\t\t{after}")
    target = CAPTURES / f"{SUITE}{part}_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "action",
        choices=("base", "job", "record", "mac", "mac-record", "base-probe", "job-probe",
                 "mac-probe", "base-more", "job-more", "mac-more", "base-areas", "job-areas",
                 "mac-areas"),
    )  # fmt: skip
    parser.add_argument("path", type=Path, nargs="?")
    args = parser.parse_args()
    part = "_" + args.action.partition("-")[2] if "-" in args.action else ""
    part = "" if part == "_record" else part
    if args.action.startswith("base"):
        base(_base(part), part)
        print(_base(part))
        return
    if args.action in ("mac", "mac-probe", "mac-more", "mac-areas"):
        mac(part)
        return
    if args.path is None:
        parser.error(f"{args.action} needs a path")
    made = {"job": job, "record": record, "mac-record": mac_record,
            "job-probe": lambda path: job(path, "_probe"),
            "job-more": lambda path: job(path, "_more"),
            "job-areas": lambda path: job(path, "_areas")}  # fmt: skip
    print(made[args.action](args.path))


if __name__ == "__main__":
    main()
