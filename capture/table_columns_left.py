"""Insert Table Columns to the Left, from xlrecalc's capture ``structure_table_commands``.

    uv run python -m capture.table_columns_left extract SOURCE   # SOURCE: xlrecalc's
                                                                 # tests/captures/windows/
                                                                 # structure_table_commands.tsv

Writes ``tests/captures/windows/table_columns_left.tsv``: the source's records for the case
``columns_left`` (Insert Table Columns to the Left on C4:D6, through the ribbon) that the test of
``insert_cells(shift="right")`` inside a table reads (the result, formulas, the table and values),
and the result of ``columns_left_partly`` (A4:C6, partly outside the table). Nothing here drives
Excel.
"""

from __future__ import annotations

import argparse
from pathlib import Path

KINDS = ("result", "formula", "table_detail", "value")
HEADER = [
    "# The records of xlrecalc's capture structure_table_commands (Windows, its",
    "# tests/captures/windows/structure_table_commands.tsv at 1a53b4f) for Insert Table Columns to"
    " the Left",
    "# on C4:D6 and on A4:C6, partly outside the table: the result, formulas, the table and"
    " values.",
]


def extract(source: Path) -> Path:
    from capture.excel import ROOT

    lines = list(HEADER)
    for line in source.read_text(encoding="utf-8").splitlines():
        fields = line.split("\t")
        if len(fields) < 2:
            continue
        case, kind = fields[0], fields[1]
        if (case == "columns_left" and kind in KINDS) or (
            case == "columns_left_partly" and kind == "result"
        ):
            lines.append(line)
    target = ROOT / "tests" / "captures" / "windows" / "table_columns_left.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["extract"])
    parser.add_argument("source", type=Path)
    args = parser.parse_args()
    print(extract(args.source))


if __name__ == "__main__":
    main()
