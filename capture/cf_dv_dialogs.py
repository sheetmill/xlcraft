"""What Excel's conditional-format and validation dialogs write by default: ``cf_dv_dialogs``.

    uv run python -m capture.cf_dv_dialogs job OUT_DIR         # the Windows job's folder
    uv run python -m capture.cf_dv_dialogs record RESULTS_DIR...  # windows/cf_dv_dialogs.tsv
    uv run python -m capture.cf_dv_dialogs om-job OUT_DIR      # the object model's formulas
    uv run python -m capture.cf_dv_dialogs om-record RESULTS_DIR  # windows/cf_formulas.tsv

Non-interactive; Excel is driven only by the job, run by a job runner (CAPTURING.md, "Method").
A person's route, by the job format's ``press_keys``: for each case a new workbook, the numbers 1
to 6 in A1:A6, the range
selected, then New Formatting Rule (the Home tab's key tips Alt, H, L, N) or Data Validation
(Alt, A, V, V), the rule type and style chosen by arrow keys, only the values a rule needs typed
(a formula, a text, two bounds), and OK; nothing else is touched, so every other setting is the
dialog's default. Each opened window is pictured by the job runner. Recorded per case: the sheet's
``conditionalFormatting`` and ``dataValidations`` elements, its conditional-format extension, and
the differential formats the rules use, each whole on one line.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

NEW_RULE: list[Any] = [{"key": "alt"}, {"wait": 1}, "h", {"wait": 1}, "l", {"wait": 1}, "n",
                       {"wait": 2}]  # fmt: skip
VALIDATION: list[Any] = [{"key": "alt"}, {"wait": 1}, "a", {"wait": 1}, "v", {"wait": 1}, "v",
                         {"wait": 2}]  # fmt: skip
OK: list[Any] = [{"key": "enter"}, {"wait": 2}]


def _down(n: int) -> list[Any]:
    return [{"key": "down"}] * n


def _tab(n: int = 1) -> list[Any]:
    return [{"key": "tab"}] * n


def _alt(letter: str) -> list[Any]:
    return [{"chord": ["alt", letter]}, {"wait": 1}]


# The New Formatting Rule dialog opens on its rule types' list, the first (Format all cells based
# on their values) chosen; its Format Style box is the first control after the list. A box's item
# is chosen by its first letter, typed (an arrow key opens the box's list instead); the same
# letter again, after a pause, takes the next item that starts with it.
def _pick(*letters: str) -> list[Any]:
    out: list[Any] = []
    for letter in letters:
        out += [letter, {"wait": 2}]
    return out


_STYLE = [*_tab()]
# Format only cells that contain: its first box (Cell Value, Specific Text, Dates Occurring,
# Blanks, No Blanks, Errors, No Errors), then the operator box, then the values.
_CONTAIN = [*_down(1), *_tab()]
CF: dict[str, list[Any]] = {
    "color_scale_2": [],
    "color_scale_3": [*_STYLE, *_pick("3")],
    "data_bar": [*_STYLE, *_pick("d")],
    "icon_set": [*_STYLE, *_pick("i")],
    "cell_between": [*_CONTAIN, *_tab(2), "2", *_tab(), "4"],
    "text": [*_CONTAIN, *_pick("s"), *_tab(2), "abc"],
    "dates": [*_CONTAIN, *_pick("d")],
    "blanks": [*_CONTAIN, *_pick("b")],
    "no_blanks": [*_CONTAIN, *_pick("n")],
    "errors": [*_CONTAIN, *_pick("e")],
    "no_errors": [*_CONTAIN, *_pick("n", "n")],
    "top10": [*_down(2)],
    "above_average": [*_down(3)],
    "duplicate": [*_down(4)],
    "formula": [*_down(5), *_tab(), "=A1>3"],
}
# The Data Validation dialog opens on its Settings tab, its Allow box (Any value, Whole number,
# Decimal, List, Date, Time, Text length, Custom) reached by its label's key (Alt+A), an item by
# its first letter or, where two share it, by Down from Any value; the values by their labels'
# keys.
DV: dict[str, list[Any]] = {
    "whole": [*_alt("a"), *_pick("w"), *_alt("m"), "1", *_alt("x"), "5"],
    "decimal": [*_alt("a"), *_pick("d"), *_alt("m"), "1.5", *_alt("x"), "5.5"],
    "list": [*_alt("a"), *_pick("l"), *_alt("s"), "a,b,c"],
    "date": [*_alt("a"), *_down(4), *_alt("s"), "1/1/2026", *_alt("n"), "12/31/2026"],
    "time": [*_alt("a"), *_pick("t"), *_alt("s"), "9:00", *_alt("n"), "17:00"],
    "text_length": [*_alt("a"), *_down(6), *_alt("m"), "1", *_alt("x"), "10"],
    "custom": [*_alt("a"), *_pick("c"), *_alt("f"), "=A1>0"],
}


# The formulas Excel writes for each text operator and date period (the same whichever route makes
# the rule): by the object model, the job format's add_conditional_format, each on its own range.
PERIODS = ["today", "yesterday", "last_7_days", "this_week", "last_week", "last_month",
           "tomorrow", "next_week", "next_month", "this_month"]  # fmt: skip
TEXTS = ["contains", "not_contains", "begins_with", "ends_with"]
KINDS = ["blanks", "no_blanks", "errors", "no_errors"]


def om_job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [
        {"op": "new_workbook"},
        {"op": "set_text", "range": "A1", "text": [[str(n)] for n in range(1, 7)]},
    ]
    column = 2
    for period in PERIODS:
        steps.append({"op": "add_conditional_format", "range": f"{_col(column)}2:{_col(column)}4",
                      "type": "time_period", "period": period})  # fmt: skip
        column += 1
    for operator in TEXTS:
        steps.append({"op": "add_conditional_format", "range": f"{_col(column)}2:{_col(column)}4",
                      "type": "text", "text": "abc", "text_operator": operator})  # fmt: skip
        column += 1
    for kind in KINDS:
        steps.append({"op": "add_conditional_format", "range": f"{_col(column)}2:{_col(column)}4",
                      "type": kind})  # fmt: skip
        column += 1
    steps.append({"op": "save_as", "name": "om_rules.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-cf-formulas",
        "package": "xlcraft",
        "purpose": "xlcraft: the formulas of each text and date-period rule, by the object model",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def _col(n: int) -> str:
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def _book(name: str, keys: list[Any]) -> dict[str, Any]:
    return {"steps": [
        {"op": "new_workbook"},
        {"op": "set_text", "range": "A1", "text": [[str(n)] for n in range(1, 7)]},
        {"op": "press_keys", "id": name, "select": "A1:A6", "keys": keys},
        {"op": "save_as", "name": f"{name}.xlsx", "format": "xlsx"},
    ]}  # fmt: skip


def job(stamp: str, only: str | None = None) -> dict[str, Any]:
    books = [_book(f"cf_{name}", [*NEW_RULE, *keys, *OK]) for name, keys in CF.items()]
    books += [_book(f"dv_{name}", [*VALIDATION, *keys, *OK]) for name, keys in DV.items()]
    if only is not None:  # one dialog's cases, rerun
        books = [b for b in books if b["steps"][2]["id"].startswith(tuple(only.split(",")))]
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-cf-dv-dialogs",
        "package": "xlcraft",
        "purpose": "xlcraft: what the conditional-format and validation dialogs write by default",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def _one_line(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def rules(path: Path) -> list[str]:
    """The sheet's rules and validation, its extension's rules, and the formats they use."""
    with zipfile.ZipFile(path) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        styles = z.read("xl/styles.xml").decode()
    out = []
    for tag in ("conditionalFormatting", "dataValidations"):
        out += [f"{tag}\t{_one_line(m)}" for m in re.findall(rf"<{tag}\b.*?</{tag}>", sheet, re.S)]
    out += [
        f"x14\t{_one_line(m)}"
        for m in re.findall(
            r"<x14:conditionalFormattings\b.*?</x14:conditionalFormattings>", sheet, re.S
        )
    ]
    dxfs = re.search(r"<dxfs\b[^>]*/>|<dxfs\b.*?</dxfs>", styles, re.S)
    out.append(f"dxfs\t{_one_line(dxfs.group(0)) if dxfs else '-'}")
    return out


def record(*runs: Path) -> Path:
    """The cases of one or more jobs, each case from the first job that saved it."""
    from capture.excel import ROOT

    lines = []
    for results in runs:
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        build = result["environment"]["excel"]["build"]
        lines.append(f"# capture/cf_dv_dialogs.py job {result['job_id']} (manifest_sha256 "
                     f"{result['manifest_sha256']}); Excel {build}")  # fmt: skip
    for name in [*(f"cf_{n}" for n in CF), *(f"dv_{n}" for n in DV)]:
        found = [r / "artifacts" / f"{name}.xlsx" for r in runs]
        saved = [p for p in found if p.exists() and any(
            not line.startswith("dxfs\t") for line in rules(p))]  # fmt: skip
        if not saved:
            lines.append(f"{name}\tmissing")
            continue
        lines += [f"{name}\t{line}" for line in rules(saved[0])]
    target = ROOT / "tests" / "captures" / "windows" / "cf_dv_dialogs.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


# Validation added over cells already validated (whole numbers 1 to 5 on A1:A6, a list on C1:C6,
# both by the object model): the range selected, the Data Validation dialog, and its question
# where the selection mixes validated and other cells, or two rules.
_DECIMAL = [*_alt("a"), *_pick("d"), *_alt("m"), "1.5", *_alt("x"), "5.5"]
OVERLAP: dict[str, tuple[str, list[Any]]] = {
    "same_range": ("A1:A6", [*VALIDATION, *_DECIMAL, *OK]),
    "inside": ("A2:A3", [*VALIDATION, *_DECIMAL, *OK]),
    "partly_yes": ("A5:A8", [*VALIDATION, {"key": "enter"}, {"wait": 2}, *OK]),
    "partly_no": ("A5:A8", [*VALIDATION, "n", {"wait": 2}, *_DECIMAL, *OK]),
    "two_rules": ("A6:C6", [*VALIDATION, {"key": "enter"}, {"wait": 4}, *_DECIMAL, *OK]),
}


def overlap_job(stamp: str) -> dict[str, Any]:
    books = []
    for name, (cells, keys) in OVERLAP.items():
        books.append({"steps": [
            {"op": "new_workbook"},
            {"op": "set_text", "range": "A1", "text": [[str(n)] for n in range(1, 7)]},
            {"op": "add_data_validation", "range": "A1:A6", "type": "whole",
             "operator": "between", "formula1": "1", "formula2": "5"},
            {"op": "add_data_validation", "range": "C1:C6", "type": "list", "formula1": "a,b"},
            {"op": "save_as", "name": f"ov_{name}_base.xlsx", "format": "xlsx"},
            {"op": "press_keys", "id": f"ov_{name}", "select": cells, "keys": keys},
            {"op": "save_as", "name": f"ov_{name}.xlsx", "format": "xlsx"},
        ]})  # fmt: skip
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-dv-overlap",
        "package": "xlcraft",
        "purpose": "xlcraft: validation added over cells already validated, by the dialog",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": books,
    }


def overlap_record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/cf_dv_dialogs.py overlap-job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    for name in OVERLAP:
        for which in ("_base", ""):
            path = results / "artifacts" / f"ov_{name}{which}.xlsx"
            if not path.exists():
                lines.append(f"{name}{which}\tmissing")
                continue
            with zipfile.ZipFile(path) as z:
                sheet = z.read("xl/worksheets/sheet1.xml").decode()
            found = re.findall(r"<dataValidations\b.*?</dataValidations>", sheet, re.S)
            text = re.sub(r' xr:uid="[^"]*"', "", _one_line(found[0])) if found else "-"
            lines.append(f"{name}{which}\t{text}")
    target = ROOT / "tests" / "captures" / "windows" / "dv_overlap.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def om_record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/cf_dv_dialogs.py om-job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    with zipfile.ZipFile(results / "artifacts" / "om_rules.xlsx") as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    names = [f"period_{p}" for p in PERIODS] + [f"text_{t}" for t in TEXTS] + KINDS
    found = re.findall(r"<conditionalFormatting\b.*?</conditionalFormatting>", sheet, re.S)
    by_column = {re.search(r'sqref="([A-Z]+)', f).group(1): f for f in found}  # type: ignore[union-attr]
    for k, name in enumerate(names):
        lines.append(f"{name}\t{_one_line(by_column.get(_col(k + 2), '-'))}")
    target = ROOT / "tests" / "captures" / "windows" / "cf_formulas.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument(
        "action", choices=["job", "om-job", "overlap-job", "record", "om-record", "overlap-record"]
    )
    parser.add_argument("path", nargs="+")
    parser.add_argument(
        "--only", help="the cases whose names start with these (comma-separated), rerun"
    )
    args = parser.parse_args()
    if args.action in ("job", "om-job", "overlap-job"):
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        jobs = {"job": lambda: job(stamp, args.only), "om-job": lambda: om_job(stamp),
                "overlap-job": lambda: overlap_job(stamp)}  # fmt: skip
        made = jobs[args.action]()
        print(write_job(Path(args.path[0]), made, []))
    elif args.action == "overlap-record":
        print(overlap_record(Path(args.path[0])))
    elif args.action == "om-record":
        print(om_record(Path(args.path[0])))
    else:
        print(record(*(Path(p) for p in args.path)))


if __name__ == "__main__":
    main()
