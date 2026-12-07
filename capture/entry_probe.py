"""What Excel makes of text entered into a cell: the value, its type and the number format given.

    uv run python -m capture.entry_probe cases        # list the cases, touching nothing
    uv run python -m capture.entry_probe run          # drive Excel; writes tests/captures/entry.tsv

Each input is entered into a cell of its own, in a column formatted for its target (General,
Text, ``0.00``, ``m/d/yyyy``, ``0%``), twice: through the object model's ``formula`` (text
entered into the cell, as typed) and its ``value`` (a script's assignment of the same text).
The displayed text is read while the workbook is open; the stored value, the cell's type, its
number format, the quote prefix and wrapping are read from the copy Excel saves.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass

import xlio

from capture.excel import ROOT, Read, Step, escape, header, run

SUITE = "entry"
OUT = ROOT / "tests" / "captures" / "entry.tsv"
# target -> (column for the formula method, column for the value method, number format or None)
TARGETS = {
    "general": ("A", "H", None),
    "text": ("B", "I", "@"),
    "fixed2": ("C", "J", "0.00"),
    "date": ("D", "K", "m/d/yyyy"),
    "percent": ("E", "L", "0%"),
}
METHODS = ("formula", "value")

GENERAL = [
    # numbers
    "123", "-123", "(123)", "+5", "007", "  42  ", "0.1", ".5", "5.", "1,234", "1,234.5",
    "1,23", "1,2345", "12,34,56", "-1,234", "1,234-", "5-", "(1,234.50)", "1.5E3", "1.5e-3",
    "1e5", "1E+05", "1234567890123456789", "1 2", "1.2.3", "1_000", "0x1F",
    # currency and percent
    "$1,234.50", "-$5", "($5)", "$-5", "€5", "£5", "¥5", "5$", "50%", "12.5%", "%50", "50 %",
    "-50%", "1,000%",
    # fractions
    "1/2", "0 1/2", "1 1/2", "3/4", "10/3", "1 10/3", "-1 1/2", "1 1/0",
    # dates and times
    "1/2/2026", "1/2/26", "1/2/29", "1/2/30", "2026-01-02", "2026/1/2", "1-2-2026", "1.2.2026",
    "13/1/2026", "2/30/2026", "Jan 2", "2-Jan", "2-Jan-2026", "January 2, 2026", "Jan-26",
    "January 2026", "Jan", "2026", "2-1", "1/1/1900", "2/29/1900", "12/31/1899", "12/31/9999",
    "13:45", "1:45 PM", "1:45 pm", "1:45 p", "1:45:30", "1:45:30.5", "25:00", "12:00 AM", "0:30",
    "1:2", "1/2/2026 13:45", "1/2/2026 1:45 PM", "1:2:3:4",
    # logicals and errors
    "TRUE", "true", "False", "TRUE ", "#N/A", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!",
    "#NULL!", "#GETTING_DATA", "#SPILL!", "#CALC!", "#n/a",
    # text and formulas
    "abc", "'123", "'=A1", "''x", " abc", "12abc", "$", "-", "+", "=", "Inf", "NaN", "1/0",
    "a\nb", "a\tb", "=1+1", "=SUM(1,2)", "+1+1", "-1+1", "@abc", "=A1&\"x\"", "١٢٣",
]  # fmt: skip
FORMATTED = {
    "text": ["123", "1/2", "=1+1", "50%", "TRUE", "#N/A", "'x"],
    "fixed2": ["1/2", "50%", "$5", "1:45", "1.005", "1/2/2026"],
    "date": ["45000", "13:45", "1/2", "50%", "1/2/2026 13:45"],
    "percent": ["50", "0.5", "5%", "1/2", "50.5"],
}


@dataclass(frozen=True)
class Case:
    key: str
    target: str
    method: str
    text: str
    ref: str


def cases() -> list[Case]:
    inputs = [("general", t) for t in GENERAL]
    inputs += [(target, t) for target, texts in FORMATTED.items() for t in texts]
    out = []
    for row, (target, text) in enumerate(inputs, start=2):
        for method, column in zip(METHODS, TARGETS[target][:2], strict=True):
            out.append(Case(f"{target}.{method}.{row}", target, method, text, f"{column}{row}"))
    return out


def steps(all_cases: list[Case]) -> list[Step]:
    out = []
    for formula_col, value_col, code in TARGETS.values():
        if code is not None:
            for column in (formula_col, value_col):
                out.append(Step("number_format", f"{column}:{column}", code))
    for case in all_cases:
        kind = "formula" if case.method == "formula" else "value_text"
        out.append(Step(kind, case.ref, case.text))
    return out


def _value(cell: xlio.Cell | None) -> tuple[str, str]:
    if cell is None:
        return "blank", ""
    value = cell.value
    if isinstance(value, bool):
        return str(cell.type), "TRUE" if value else "FALSE"
    if isinstance(value, float):
        return str(cell.type), repr(value)
    return str(cell.type), escape(str(getattr(value, "text", value)) if value is not None else "")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["cases", "run"])
    args = parser.parse_args()
    all_cases = cases()
    if args.action == "cases":
        for case in all_cases:
            print(case.key, case.ref, escape(case.text), sep="\t")
        print(f"{len(all_cases)} cases")
        return
    reads = [Read(case.key, "text", case.ref) for case in all_cases]
    readings, copy = run(SUITE, steps(all_cases), reads)
    with xlio.open(copy) as book:
        sheet = book.sheet(0)
        styles = book.styles
        cells = {(c.row, c.column): c for c in sheet.cells()}
        lines = header(
            SUITE,
            readings.get("excel_version", "?"),
            "AppleScript object model: formula (entered text) and value (assigned text)",
        )
        lines.append(
            "key\ttarget\tmethod\tinput\tshown\ttype\tvalue\tformula\tnumber_format\t"
            "quote_prefix\twrap"
        )
        for case in all_cases:
            col = ord(case.ref[0]) - ord("A") + 1
            row = int(case.ref[1:])
            cell = cells.get((row, col))
            kind, value = _value(cell)
            fmt = styles.cell_formats[cell.style] if cell is not None else None
            number_format = "" if fmt is None else (fmt.number_format or str(fmt.number_format_id))
            formula = (
                "" if cell is None or cell.formula is None else escape(cell.formula.text or "")
            )
            quote = "" if fmt is None else str(int(fmt.quote_prefix))
            wrap = "" if fmt is None or fmt.alignment is None else str(int(fmt.alignment.wrap_text))
            fields = [case.key, case.target, case.method, escape(case.text),
                      escape(readings.get(case.key, "")), kind, value, formula,
                      escape(number_format), quote, wrap]  # fmt: skip
            lines.append("\t".join(fields))
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"{len(all_cases)} cases written to {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
