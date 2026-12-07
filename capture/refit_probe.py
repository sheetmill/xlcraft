"""When Excel refits a row's height or widens a column after an edit.

    uv run python -m capture.refit_probe cases        # list the cases, touching nothing
    uv run python -m capture.refit_probe run          # drive Excel; writes tests/captures/refit.tsv

Rows: each case uses a row of its own in column A (a font size changed, wrapping turned on, text
entered into a wrapped cell, a height set by hand first, contents cleared). Columns: each case
uses a column of its own, row 2 (a formatted number or date entered or assigned, a format applied
to a number already there, a width set by hand first). Heights and widths are read while the
workbook is open and from the copy Excel saves (the row's ``ht`` and ``customHeight``, the
column's ``width``, ``customWidth`` and ``bestFit``).
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass

import xlio

from capture.excel import ROOT, Read, Step, escape, header, run

SUITE = "refit"
OUT = ROOT / "tests" / "captures" / "refit.tsv"
LONG = "a text long enough to need several lines in a column of the default width"


@dataclass(frozen=True)
class Case:
    key: str
    axis: str  # "row" or "column"
    ref: str  # the cell the case's steps act on
    steps: tuple[Step, ...]


def _row(n: int, key: str, *steps: tuple[str, str | float | bool | None]) -> Case:
    ref = f"A{n}"
    return Case(key, "row", ref, tuple(Step(kind, ref, arg) for kind, arg in steps))


def _col(letter: str, key: str, *steps: tuple[str, str | float | bool | None]) -> Case:
    ref = f"{letter}2"
    out = []
    for kind, arg in steps:
        target = f"{letter}:{letter}" if kind == "column_width" else ref
        out.append(Step(kind, target, arg))
    return Case(key, "column", ref, tuple(out))


def cases() -> list[Case]:
    rows = [
        _row(2, "font_size_up", ("value_text", "x"), ("font_size", 20)),
        _row(3, "font_size_up_empty", ("font_size", 20)),
        _row(4, "font_size_up_custom_height", ("value_text", "x"), ("row_height", 15),
             ("font_size", 20)),
        _row(5, "font_size_down", ("value_text", "x"), ("font_size", 20), ("font_size", 11)),
        _row(6, "wrap_on_long_text", ("value_text", LONG), ("wrap", True)),
        _row(7, "value_into_wrapped", ("wrap", True), ("value_text", LONG)),
        _row(8, "formula_into_wrapped", ("wrap", True), ("formula", LONG)),
        _row(9, "clear_tall_cell", ("value_text", "x"), ("font_size", 20), ("clear", None)),
        _row(10, "value_with_line_break", ("value_text", "a\nb")),
        _row(11, "formula_with_line_break", ("formula", "a\nb")),
        _row(12, "wrap_off_after_fit", ("wrap", True), ("value_text", LONG), ("wrap", False)),
        _row(13, "control_untouched", ("value_text", "x")),
    ]  # fmt: skip
    columns = [
        _col("C", "number_value", ("number_format", "#,##0.00"), ("value_number", 1234567.89)),
        _col("D", "number_formula", ("number_format", "#,##0.00"), ("formula", "1234567.89")),
        _col("E", "currency_typed", ("formula", "$1,234,567.89")),
        _col("F", "date_value", ("number_format", "mmmm d, yyyy"), ("value_number", 46016)),
        _col("G", "date_formula", ("number_format", "mmmm d, yyyy"), ("formula", "12/25/2025")),
        _col("H", "general_big_value", ("value_number", 123456789012)),
        _col("I", "general_big_formula", ("formula", "123456789012")),
        _col("J", "format_after_value", ("value_number", 1234567.89),
             ("number_format", "#,##0.00")),
        _col("K", "custom_width_first", ("column_width", 5), ("number_format", "#,##0.00"),
             ("formula", "1234567.89")),
        _col("L", "long_text", ("formula", LONG)),
        _col("M", "datetime_typed", ("formula", "12/25/2025 13:45")),
        _col("N", "percent_typed", ("formula", "12.3456%")),
        _col("O", "formula_result", ("number_format", "#,##0.00"), ("formula", "=1234567.89")),
        _col("P", "control_untouched", ("value_text", "x")),
    ]  # fmt: skip
    return rows + columns


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["cases", "run"])
    args = parser.parse_args()
    all_cases = cases()
    if args.action == "cases":
        for case in all_cases:
            print(case.axis, case.key, case.ref, *(f"{s.kind}={s.arg!r}" for s in case.steps))
        print(f"{len(all_cases)} cases")
        return
    steps = [step for case in all_cases for step in case.steps]
    reads = []
    for case in all_cases:
        reads.append(Read(f"{case.key}.shown", "text", case.ref))
        size = "height" if case.axis == "row" else "width"
        reads.append(Read(f"{case.key}.{size}", size, case.ref))
    readings, copy = run(SUITE, steps, reads)
    with xlio.open(copy) as book:
        sheet = book.sheet(0)
        list(sheet.cells())  # the rows are read with the cells
        rows = sheet.rows
        columns = sheet.columns
        default = sheet.format
        lines = header(
            SUITE, readings.get("excel_version", "?"), "AppleScript object model, each step in turn"
        )
        lines.append(f"# sheet format: {escape(repr(default))}")
        lines.append("axis\tkey\tref\tshown\tlive_size\tfile_size\tcustom\tbest_fit")
        for case in all_cases:
            shown = escape(readings.get(f"{case.key}.shown", ""))
            if case.axis == "row":
                live = readings.get(f"{case.key}.height", "")
                fmt = rows.get(int(case.ref[1:]))
                size = "" if fmt is None or fmt.height is None else repr(fmt.height)
                custom = "" if fmt is None else str(int(fmt.custom_height))
                best = ""
            else:
                live = readings.get(f"{case.key}.width", "")
                col = ord(case.ref[0]) - ord("A") + 1
                found = next((c for c in columns if c.min <= col <= c.max), None)
                size = "" if found is None or found.width is None else repr(found.width)
                custom = "" if found is None else str(int(found.custom_width))
                best = "" if found is None else str(int(found.best_fit))
            fields = [case.axis, case.key, case.ref, shown, live, size, custom, best]
            lines.append("\t".join(fields))
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"{len(all_cases)} cases written to {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
