"""Edits over cells that hold an array, a spill, a pivot table or other cells: ``overwrites``.

    uv run python -m capture.overwrites base-job OUT_DIR     # job: Excel makes the base workbook
    uv run python -m capture.overwrites base-record RESULTS  # windows/overwrites_base.xlsx
    uv run python -m capture.overwrites job OUT_DIR          # job: one edit to each copy of it
    uv run python -m capture.overwrites job-2 OUT_DIR        # job: a table's header cells
    uv run python -m capture.overwrites job-3 OUT_DIR        # job: tables over empty headers
    uv run python -m capture.overwrites job-4 OUT_DIR        # job: lines over a pivot table
    uv run python -m capture.overwrites job-5 OUT_DIR        # job: what Excel asks before an edit
    uv run python -m capture.overwrites job-6 OUT_DIR        # job: pivot labels typed over
    uv run python -m capture.overwrites job-7 OUT_DIR        # job: headers named and long
    uv run python -m capture.overwrites job-8 OUT_DIR        # job: a table's cells moved out
    uv run python -m capture.overwrites job-9 OUT_DIR        # job: tables without headers, a spill
    uv run python -m capture.overwrites record RESULTS       # windows/overwrites.tsv, _2 to _9
    uv run python -m capture.overwrites job-old OUT_DIR      # job: opens xlcraft 0.1.0's files
    uv run python -m capture.overwrites record-old RESULTS   # windows/overwrites_old.tsv
    uv run python -m capture.overwrites mac                  # Excel for Mac: drives it
    uv run python -m capture.overwrites mac-2                # a table's header cells there
    uv run python -m capture.overwrites mac-3                # tables over empty headers
    uv run python -m capture.overwrites mac-4                # lines over a pivot table
    uv run python -m capture.overwrites mac-5                # what Excel asks before an edit
    uv run python -m capture.overwrites mac-6                # a pivot table's labels typed over
    uv run python -m capture.overwrites mac-7                # headers named and long
    uv run python -m capture.overwrites mac-8                # a table's cells moved out
    uv run python -m capture.overwrites mac-9                # tables without headers, a spill
    uv run python -m capture.overwrites mac-record BUILD     # overwrites_mac.tsv, _2 to _9

Excel is driven only by the jobs and the ``mac`` action. The base (:func:`base`) has on ``Data`` a
list, array formulas entered with Ctrl+Shift+Enter in E2:E4 and G2:H3 and in the one cell J2, and
a formula that spills over L2:L4; on ``Pivot`` a pivot table (a report filter, B2:C2, and the table,
B4:E9), made by Excel; on ``Heads`` a range whose first row holds formulas; on ``Way`` a block to
move, A1:B2, and filled cells, a table and formulas that read them; on ``Over`` a block, B2:C3, in a
ring of filled cells, and a formula reading each. Each case (:data:`CASES`) makes its acts on a copy
of the base: through the object model, or by a person's keys with Excel's alerts on. On the Mac the
object model is AppleScript's, the keys are System Events', and some blocks are dragged with the
mouse, by the selection's border; a box is answered with Cancel, or OK where it has no other.
Recorded: each act's outcome, with Excel's error or the boxes it showed, and what the copy saved
then holds that the base does not (``+``) or no longer holds (``-``).
Operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
"""

from __future__ import annotations

import argparse
import datetime as dt
import io
import json
import re
import shutil
import struct
import subprocess
import time
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any

from capture import archives

ROOT = Path(__file__).resolve().parents[1]
CAPTURES = ROOT / "tests" / "captures"
SUITE = "overwrites"
BASE = CAPTURES / "windows" / f"{SUITE}_base.xlsx"
OLD = CAPTURES / "files" / "table_headers_0_1_0"
"""Tables whose header cells xlcraft 0.1.0 left unlike their columns' names: a formula, another text
or number, nothing; and tables over array formulas."""
PIVOT = {
    "op": "pivot_table", "id": "pivot", "source": "Data!A1:D7", "destination": "Pivot!B4",
    "name": "PT", "rows": ["Region"], "columns": ["Item"], "filters": ["Year"],
    "values": [{"field": "Amount", "function": "sum"}],
}  # fmt: skip
Act = tuple[str, ...]
E, P = "Data!E2:E4", "Pivot!B4:E9"
CASES: dict[str, list[Act]] = {
    # an array formula over several cells, E2:E4 (and G2:H3)
    "array_value_first": [("value", "Data!E2", "5")],
    "array_value_inside": [("value", "Data!E3", "5")],
    "array_value_empty": [("value", "Data!E3", "")],
    "array_formula_inside": [("value", "Data!E3", "=1+1")],
    "array_type_inside": [("type", "Data!E3", "5")],
    "array_type_first": [("type", "Data!E2", "5")],
    "array_delete_part": [("delete_key", "Data!E3")],
    "array_delete_two": [("delete_key", "Data!E3:E5")],
    "array_delete_whole": [("delete_key", E)],
    "array_delete_larger": [("delete_key", "Data!E1:F6")],
    "array_delete_one_and_part": [("delete_key", "Data!E2:G4")],
    "array_contents_part": [("clear", "Data!E3", "contents")],
    "array_contents_whole": [("clear", E, "contents")],
    "array_contents_larger": [("clear", "Data!E1:F6", "contents")],
    "array_all_part": [("clear", "Data!E3", "all")],
    "array_all_whole": [("clear", E, "all")],
    "array_formats_part": [("clear", "Data!E3", "formats")],
    "array_links_part": [("clear", "Data!E3", "hyperlinks")],
    "array_paste_part": [("paste", "Data!E3", "7")],
    "array_paste_whole": [("paste", "Data!E2", "7\n8\n9")],
    "array_paste_larger": [("paste", "Data!E1", "6\n7\n8\n9\n10")],
    "array_copy_whole": [("copy", "Data!D2:D4", "Data!E2")],
    "array_copy_larger": [("copy", "Data!D1:D6", "Data!E1")],
    "array_cut_whole": [("cut", "Data!D2:D4", "Data!E2")],
    "array_fill_into": [("fill_down", "Data!E1:E3")],
    "array_fill_over": [("fill_down", "Data!E1:E5")],
    "array_again_part": [("array", "Data!E3:E5", "=D2:D4")],
    "array_again_whole": [("array", E, "=D2:D4")],
    "array_again_larger": [("array", "Data!E1:E5", "=D2:D6")],
    "array_again_inside": [("array", "Data!E3", "=D2")],
    "array_merge_part": [("merge", "Data!E4:E5")],
    "array_merge_whole": [("merge", E)],
    "array_table": [("table", "Data!E1:E4")],
    "array_table_part": [("table", "Data!E3:E6")],
    "array_link": [("link", "Data!E3")],
    "array_note": [("note", "Data!E3")],
    "array_one_cell": [("value", "Data!J2", "5")],
    "array_one_cell_type": [("type", "Data!J2", "5")],
    "array_one_cell_delete": [("delete_key", "Data!J2")],
    # a formula's spilled cells, L2:L4
    "spill_value_first": [("value", "Data!L2", "5")],
    "spill_value_inside": [("value", "Data!L3", "5")],
    "spill_value_empty": [("value", "Data!L3", "")],
    "spill_type_inside": [("type", "Data!L3", "5")],
    "spill_delete_inside": [("delete_key", "Data!L3")],
    "spill_delete_first": [("delete_key", "Data!L2")],
    "spill_delete_whole": [("delete_key", "Data!L2:L4")],
    "spill_contents_inside": [("clear", "Data!L3", "contents")],
    "spill_paste_inside": [("paste", "Data!L3", "7")],
    "spill_copy_inside": [("copy", "Data!D2", "Data!L3")],
    "spill_value_then_gone": [("value", "Data!L3", "5"), ("value", "Data!L3", "")],
    "spill_replace": [("replace", "Data!L2:L4", "0", "9")],
    "spill_table": [("table", "Data!L1:L4")],
    "spill_merge_inside": [("merge", "Data!L3:L4")],
    "spill_merge_whole": [("merge", "Data!L2:L4")],
    "spill_array_inside": [("array", "Data!L3:L4", "=D2:D3")],
    # a pivot table's cells
    "pivot_value_value": [("value", "Pivot!C6", "5")],
    "pivot_value_same": [("value", "Pivot!C6", "1")],
    "pivot_value_item": [("value", "Pivot!B6", "Orient")],
    "pivot_value_caption": [("value", "Pivot!B4", "Total amount")],
    "pivot_value_header": [("value", "Pivot!B5", "Regions")],
    "pivot_value_total": [("value", "Pivot!B9", "All")],
    "pivot_value_corner": [("value", "Pivot!D4", "x")],
    "pivot_value_filter": [("value", "Pivot!C2", "2026")],
    "pivot_value_filter_label": [("value", "Pivot!B2", "Years")],
    "pivot_value_between": [("value", "Pivot!B3", "x")],
    "pivot_value_beside_filter": [("value", "Pivot!D2", "x")],
    "pivot_value_empty": [("value", "Pivot!C6", "")],
    "pivot_type_value": [("type", "Pivot!C6", "5")],
    "pivot_type_item": [("type", "Pivot!B6", "Orient")],
    "pivot_type_other_item": [("type", "Pivot!B6", "West")],
    "pivot_type_corner": [("type", "Pivot!D4", "x")],
    "pivot_type_total": [("type", "Pivot!E6", "5")],
    "pivot_delete_value": [("delete_key", "Pivot!C6")],
    "pivot_delete_item": [("delete_key", "Pivot!B6")],
    "pivot_delete_row": [("delete_key", "Pivot!B6:E6")],
    "pivot_delete_body": [("delete_key", P)],
    "pivot_delete_filters": [("delete_key", "Pivot!B2:C2")],
    "pivot_delete_whole": [("delete_key", "Pivot!B2:E9")],
    "pivot_delete_larger": [("delete_key", "Pivot!A1:G12")],
    "pivot_contents_value": [("clear", "Pivot!C6", "contents")],
    "pivot_contents_item": [("clear", "Pivot!B6", "contents")],
    "pivot_contents_body": [("clear", P, "contents")],
    "pivot_contents_whole": [("clear", "Pivot!B2:E9", "contents")],
    "pivot_contents_larger": [("clear", "Pivot!A1:G12", "contents")],
    "pivot_all_value": [("clear", "Pivot!C6", "all")],
    "pivot_all_body": [("clear", P, "all")],
    "pivot_all_whole": [("clear", "Pivot!B2:E9", "all")],
    "pivot_all_larger": [("clear", "Pivot!A1:G12", "all")],
    "pivot_formats_value": [("clear", "Pivot!C6", "formats")],
    "pivot_paste_value": [("paste", "Pivot!C6", "7")],
    "pivot_paste_larger": [("paste", "Pivot!B8", "7\t7\t7\t7\n7\t7\t7\t7\n7\t7\t7\t7")],
    "pivot_copy_value": [("copy", "Data!D2", "Pivot!C6")],
    "pivot_copy_whole": [("copy", "Data!A1:G12", "Pivot!A1")],
    "pivot_cut_value": [("cut", "Data!D2", "Pivot!C6")],
    "pivot_cut_whole": [("cut", "Way!J1:P12", "Pivot!A1")],
    "pivot_replace": [("replace", P, "1", "2")],
    "pivot_fill": [("fill_down", "Pivot!C6:C7")],
    "pivot_array": [("array", "Pivot!C6:C7", "=1+1")],
    "pivot_merge": [("merge", "Pivot!C6:C7")],
    "pivot_table": [("table", "Pivot!B5:E9")],
    "pivot_table_larger": [("table", "Pivot!A1:G12")],
    "pivot_link": [("link", "Pivot!C6")],
    "pivot_note": [("note", "Pivot!C6")],
    # a table made over a header row of formulas, Heads!A1:G3
    "header_table": [("table", "Heads!A1:G3")],
    "header_table_keys": [("table_keys", "Heads!A1:G3")],
    "header_formula_after": [("table", "Way!D30:E32"), ("value", "Way!E30", '="Am"&"ount"')],
    "header_formula_typed": [("table", "Way!D30:E32"), ("type", "Way!E30", '="Am"&"ount"')],
    "header_array": [("table", "Heads!I1:J3")],
    "header_spill": [("table", "Heads!L1:M3")],
    "header_no_row": [("table_bare", "Heads!A1:G3")],
    # cells moved onto others
    "cut_filled": [("cut", "Way!A1:B2", "Way!D1")],
    "cut_filled_keys": [("cut_keys", "Way!A1:B2", "Way!D1")],
    "cut_empty": [("cut", "Way!A1:B2", "Way!D6")],
    "cut_note": [("note", "Way!D6"), ("cut", "Way!A1:B2", "Way!D6")],
    "cut_comment": [("comment", "Way!D6"), ("cut", "Way!A1:B2", "Way!D6")],
    "cut_link": [("link", "Way!D6"), ("value", "Way!D6", ""), ("cut", "Way!A1:B2", "Way!D6")],
    "cut_validation": [("validation", "Way!D6:D8"), ("cut", "Way!A1:B2", "Way!D6")],
    "cut_condition": [("condition", "Way!D6:D8"), ("cut", "Way!A1:B2", "Way!D6")],
    "cut_format": [("format", "Way!D6:D8"), ("cut", "Way!A1:B2", "Way!D6")],
    "cut_merge": [("merge", "Way!D6:E7"), ("cut", "Way!A1:B2", "Way!D6")],
    "cut_table_header": [("cut", "Way!A1:B2", "Way!D20")],
    "cut_table_body": [("cut", "Way!A1:B2", "Way!D21")],
    "cut_table_whole": [("cut", "Way!A10:B12", "Way!D20")],
    "cut_spill_inside": [("cut", "Way!A1", "Data!L3")],
    "cut_down": [("cut", "Over!B2:C3", "Over!B3")],
    "cut_up": [("cut", "Over!B2:C3", "Over!B1")],
    "cut_left": [("cut", "Over!B2:C3", "Over!A2")],
    "cut_right": [("cut", "Over!B2:C3", "Over!C2")],
    "cut_across": [("cut", "Over!B2:C3", "Over!C3")],
    "cut_down_keys": [("cut_keys", "Over!B2:C3", "Over!B3")],
    # cells deleted that formulas elsewhere read
    "lost_row": [("ribbon", "Way!A1", "hdr")],
    "lost_column": [("ribbon", "Way!D1", "hdc")],
    "lost_sheet": [("ribbon", "Way!A1", "hds")],
}  # fmt: skip
# a table's header cells written over, Way!D20:E20, in a job of their own (``overwrites_2``)
HEADERS: dict[str, list[Act]] = {
    "name_text": [("value", "Way!E20", "New")],
    "name_typed": [("type", "Way!E20", "New")],
    "name_number": [("value", "Way!E20", "5")],
    "name_date": [("value", "Way!E20", "2026-01-02")],
    "name_used": [("value", "Way!E20", "key")],
    "name_empty": [("value", "Way!E20", "")],
    "name_deleted": [("delete_key", "Way!E20")],
    "name_contents": [("clear", "Way!E20", "contents")],
    "name_both_deleted": [("delete_key", "Way!D20:E20")],
    "name_all": [("clear", "Way!E20", "all")],
    "name_formula": [("value", "Way!E20", '="Am"&"ount"')],
    "name_formula_typed": [("type", "Way!E20", '="Am"&"ount"')],
    "name_pasted": [("paste", "Way!D20", "A\tA")],
    "name_swapped": [("paste", "Way!D20", "Qty\tKey")],
    "name_copied": [("copy", "Way!A10:B10", "Way!D20")],
    "name_copied_formula": [("copy", "Heads!B1", "Way!E20")],
}
_ROWS = [("value", f"Way!{c}{r}", "1") for r in (2, 3) for c in "JKLMN"]
# tables made over a first row with empty cells, Way!J1:N1, likewise (``overwrites_3``)
EMPTIES: dict[str, list[Act]] = {
    f"empty_{name}": [
        *_ROWS,
        *[("value", f"Way!{c}1", t) for c, t in zip("JKLMN", texts, strict=False) if t],
        ("table", f"Way!J1:{'JKLMN'[len(texts) - 1]}3"),
    ]
    for name, texts in {
        "mixed": ["a", "", "b", "", ""], "last": ["a", "b", "c", ""],
        "formula": ["a", "b", '=""'], "formulas": ["a", '=""', "b", '=""', ""],
        "used": ["a", "Column1", "", "Column2", ""], "number": ["1", "2", "", "4", "x"],
    }.items()
}  # fmt: skip
# rows, columns and cells deleted over the pivot table, likewise (``overwrites_4``)
PIVOTS: dict[str, list[Act]] = {
    "gone_rows": [("remove", "Pivot!1:12", "up")],
    "gone_exact": [("remove", "Pivot!2:9", "up")],
    "gone_body": [("remove", "Pivot!4:9", "up")],
    "gone_body_and_gap": [("remove", "Pivot!3:10", "up")],
    "gone_filter": [("remove", "Pivot!2:2", "up")],
    "gone_columns": [("remove", "Pivot!B:E", "left")],
    "gone_columns_part": [("remove", "Pivot!B:C", "left")],
    "gone_cells": [("remove", "Pivot!A1:G12", "up")],
    "gone_cells_body": [("remove", "Pivot!B4:E9", "left")],
}
# what Excel asks before an edit, and what it leaves (``overwrites_5``): each by a person's keys
ASKS: dict[str, list[Act]] = {
    "ask_sort_part": [("keys", "Data!A2:A7", "sort")],
    "ask_stop": [("checked", "Data!P5", "stop"), ("type", "Data!P5", "50")],
    "ask_warning": [("checked", "Data!P5", "warning"), ("type", "Data!P5", "50")],
    "ask_information": [("checked", "Data!P5", "information"), ("type", "Data!P5", "50")],
    "ask_merge_insert": [("merge", "Data!P2:Q2"), ("keys", "Data!Q2", "insert_down")],
    "ask_merge_delete": [("merge", "Data!P2:Q2"), ("keys", "Data!Q2", "delete_up")],
    "ask_name_delete": [("value", "Over!K1", "=Dest*2"), ("keys", "Over!A1", "name_delete")],
    "ask_copy_one_cell": [("keys", "Data!A2:A3", "copy_to_B2")],
    "ask_copy_block": [("keys", "Data!A2:A3", "copy_to_B2_B3")],
    "ask_pivot_read": [("value", "Over!K2", '=GETPIVOTDATA("Amount",Pivot!$B$4)'),
                       ("delete_key", "Pivot!B2:E9")],
    "ask_source_sheet": [("keys", "Data!A1", "delete_sheet"), ("refresh", "PT")],
    "ask_close": [("value", "Data!P9", "1"), ("keys", "Data!P9", "close")],
}  # fmt: skip
# a pivot table's labels cleared, or given a name another label has (``overwrites_6``): on the
# base's table, B2 the report filter's label and C2 its choice, B4 the value's caption, C4 the
# column labels' header, B5 the row labels', C5:D5 the column items, B6:B8 the row items, B9 and
# E5 the grand totals
_LABELS = {
    "item": "B6", "caption": "B4", "header": "B5", "column_header": "C4", "total": "B9",
    "filter_label": "B2", "filter_choice": "C2", "column_item": "C5",
}  # fmt: skip
LABELS: dict[str, list[Act]] = {
    "label_clear_item_value": [("value", "Pivot!B6", "")],
    **{f"label_clear_{k}": [("delete_key", f"Pivot!{at}")] for k, at in _LABELS.items()},
    "label_dup_item_case": [("value", "Pivot!B6", "west")],
    "label_dup_item_case_type": [("type", "Pivot!B6", "west")],
    "label_dup_item_column": [("value", "Pivot!B6", "A")],
    "label_dup_column_item": [("value", "Pivot!C5", "B")],
    "label_dup_item_total": [("value", "Pivot!B6", "Grand Total")],
    "label_dup_total_item": [("value", "Pivot!B9", "East")],
    "label_dup_caption_source": [("value", "Pivot!B4", "Amount")],
    "label_dup_caption_source_type": [("type", "Pivot!B4", "Amount")],
    "label_dup_caption_field": [("value", "Pivot!B4", "Region")],
    "label_dup_filter_field": [("value", "Pivot!B2", "Region")],
    "label_field_item": [("value", "Pivot!B6", "Region")],
    "label_field_item_other": [("value", "Pivot!B6", "Item")],
    "label_field_header": [("value", "Pivot!B5", "Region")],
    "label_field_total": [("value", "Pivot!B9", "Amount")],
    "label_column_header": [("value", "Pivot!C4", "Kinds")],
    "label_column_header_type": [("type", "Pivot!C4", "Kinds")],
    "label_column_item": [("value", "Pivot!C5", "Alpha")],
    "label_number_item": [("value", "Pivot!B6", "5")],
    "label_filter_missing": [("value", "Pivot!C2", "2030")],
}
# tables made over headers of duplicates and empties, which Excel numbers, and over texts of 255
# characters and more, likewise; a table's header given such a text (``overwrites_7``)
_LONG = "abcdefghij" * 30
NAMING: dict[str, list[Act]] = {
    **{
        f"count_{name}": [
            *_ROWS,
            *[("value", f"Way!{c}1", t) for c, t in zip("JKLMN", texts, strict=False) if t],
            ("table", f"Way!J1:{'JKLMN'[len(texts) - 1]}3"),
        ]
        for name, texts in {
            "dup_then_empty": ["a", "a", ""], "dups_then_empty": ["a", "a", "a", ""],
            "empty_then_dup": ["", "a", "a"], "empty_between": ["x", "", "x"],
            "number_dup": ["1", "1", ""], "two_dups": ["a", "a", "b", "b", ""],
        }.items()
    },
    "long_255": [*_ROWS, ("value", "Way!J1", _LONG[:255]), ("table", "Way!J1:K3")],
    "long_256": [*_ROWS, ("value", "Way!J1", _LONG[:256]), ("table", "Way!J1:K3")],
    "long_300": [*_ROWS, ("value", "Way!J1", _LONG), ("table", "Way!J1:K3")],
    "long_header_value": [("value", "Way!D20", _LONG)],
    "long_header_type": [("type", "Way!D20", _LONG)],
    "long_header_255": [("value", "Way!D20", _LONG[:255])],
}  # fmt: skip
# the cells of the table T (Way!D20:E22) cut or copied elsewhere, its header's among them
# (``overwrites_8``)
OUT: dict[str, list[Act]] = {
    "out_header_one": [("cut", "Way!D20", "Way!Z1")],
    "out_header_one_keys": [("cut_keys", "Way!D20", "Way!Z1")],
    "out_header_whole": [("cut", "Way!D20:E20", "Way!Z1")],
    "out_header_sheet": [("cut", "Way!D20", "Over!K10")],
    "out_header_column": [("cut", "Way!D20:D22", "Way!Z1")],
    "out_header_in_body": [("cut", "Way!D20", "Way!D22")],
    "out_header_to_header": [("cut", "Way!E20", "Way!D20")],
    "out_body_one": [("cut", "Way!D21", "Way!Z1")],
    "out_header_copied": [("copy", "Way!D20", "Way!Z1")],
}
# tables without a header row over the spill L2:L4 (``overwrites_9``): by the object model, and by
# Ctrl+T, whose dialog guesses the header row (on the Mac, Ctrl+T alone)
BARE: dict[str, list[Act]] = {
    "spill_bare_whole": [("table_bare", "Data!L2:L4")],
    "spill_bare_above": [("table_bare", "Data!L1:L4")],
    "spill_keys_whole": [("table_keys", "Data!L2:L4")],
    "spill_keys_above": [("table_keys", "Data!L1:L4")],
}
JOBS = {
    "1": CASES, "2": HEADERS, "3": EMPTIES, "4": PIVOTS, "5": ASKS, "6": LABELS, "7": NAMING,
    "8": OUT, "9": BARE,
}  # fmt: skip
SEEN_FIELDS = {"6"}  # jobs whose recordings show the pivot fields' names and items' order
_WAIT = {"wait": 1}
_ENTER = {"key": "enter"}
_ESC = {"key": "escape"}


def _tips(*letters: str) -> list[Any]:
    """Alt and the ribbon's key tips, a pause after each."""
    return [{"key": "alt"}, _WAIT, *(x for c in letters for x in (c, _WAIT))]


# the keys of each named sequence; every one ends with Escape, so no box or menu stays open
KEYS: dict[str, list[Any]] = {
    "sort": [*_tips("a", "s", "s"), {"wait": 2}, _ESC, _WAIT, _ESC],  # Data > Sort
    "insert_down": [*_tips("h", "i", "i"), "d", _ENTER, {"wait": 2}, _ESC],  # Insert Cells, down
    "delete_up": [*_tips("h", "d", "d"), "u", _ENTER, {"wait": 2}, _ESC],  # Delete Cells, up
    "name_delete": [*_tips("m", "n"), {"wait": 2}, {"key": "down"}, _WAIT,
                    {"chord": ["alt", "d"]}, {"wait": 2}, _ENTER, _WAIT, _ESC],  # Name Manager
    "copy_to_B2": [{"chord": ["ctrl", "c"]}, _WAIT, {"chord": ["ctrl", "g"]}, _WAIT, "B2", _ENTER,
                   _WAIT, {"chord": ["ctrl", "v"]}, {"wait": 2}, _ESC],
    "copy_to_B2_B3": [{"chord": ["ctrl", "c"]}, _WAIT, {"chord": ["ctrl", "g"]}, _WAIT, "B2:B3",
                      _ENTER, _WAIT, {"chord": ["ctrl", "v"]}, {"wait": 2}, _ESC],
    "delete_sheet": [*_tips("h", "d", "s"), {"wait": 2}, _ENTER, {"wait": 2}],  # Delete Sheet
    "close": [{"chord": ["ctrl", "w"]}, {"wait": 2}, _ESC],  # Close, then Cancel
}  # fmt: skip


def base(path: Path) -> None:
    import xlcraft

    with xlcraft.new() as book:
        data = book["Sheet1"]
        book.rename_sheet("Sheet1", "Data")
        rows = [("East", "A"), ("East", "B"), ("West", "A"), ("West", "B"), ("North", "A"),
                ("North", "B")]  # fmt: skip
        data.set_values("A1", [["Region", "Item", "Year", "Amount"]])
        data.set_values("A2", [[r, i, 2025 + k % 2, k + 1] for k, (r, i) in enumerate(rows)])
        data.set("E1", "above")
        data.set_array_formula("E2:E4", "=D2:D4*10")
        data.set("E5", "below")
        data.set_array_formula("G2:H3", "=D2:D3*{1,2}")
        data.set_array_formula("J2", "=SUM(D2:D4*2)")
        data.set_formula("L2", "=D2:D4*10")
        data.set_formula("N2", "=SUM(E2:E4)")
        data.set_formula("N3", "=SUM(L2:L4)")
        data.set_formula("N4", "=SUM(L2#)")
        book.create_sheet("Pivot", activate=False)
        heads = book.create_sheet("Heads", activate=False)
        heads.set("A1", "Name")
        for ref, formula in (
            ("B1", '="Am"&"ount"'), ("C1", "=YEAR(DATE(2026,1,1))"), ("D1", "=DATE(2026,1,2)"),
            ("E1", "=NA()"), ("F1", "=A1"), ("G1", '=""'), ("B6", '=B1&"!"'), ("C6", "=C1+1"),
            ("D6", "=D1+1"),
        ):  # fmt: skip
            heads.set_formula(ref, formula)
        heads.format("D1", number_format="d-mmm-yy")
        heads.set_values("A2", [[10 * r + c for c in range(1, 8)] for r in (1, 2)])
        heads.set_array_formula("I1:J1", '={"p","q"}')
        heads.set_values("I2", [[1, 2], [3, 4]])
        heads.set_formula("L1", '={"p","q"}')
        heads.set_values("L2", [[1, 2], [3, 4]])
        way = book.create_sheet("Way", activate=False)
        way.set_values("A1", [[1, None], ["x", 4]])
        way.set_formula("B1", "=A1*2")
        way.set_values("D1", [[5, 6], [7, 8]])
        for k, formula in enumerate(("=D1+E2", "=SUM(D1:E9)", "=A1", "=D1:E2*1"), 1):
            way.set_formula(f"G{4 * k - 3}", formula)
        way.set_values("A10", [["h1", "h2"], [1, 2], [3, 4]])
        way.set_values("D20", [["Key", "Qty"], [1, 10], [2, 20]])
        way.add_table("D20:E22", name="T")
        way.set_formula("G20", "=SUM(T[Qty])")
        way.set_values("D30", [["Key", "Qty"], [1, 10], [2, 20]])
        book.define_name("Dest", "=Way!$D$1")
        book.define_name("Area", "=Way!$D$1:$E$2")
        over = book.create_sheet("Over", activate=False)
        over.set_values("A1", [[11, 12, 13, 14], [15, 1, 2, 16], [17, 3, 4, 18], [19, 20, 21, 22]])
        for r in range(1, 5):
            for c, name in enumerate("ABCD"):
                over.set_formula(f"{'FGHI'[c]}{r}", f"={name}{r}")
        over.set_formula("F6", "=Way!D1+Way!A1")
        over.set_formula("F7", "=SUM(Way!D1:D3)")
        book.save(path)


def _manifest(name: str, purpose: str, books: list[dict[str, Any]]) -> dict[str, Any]:
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    return {
        "schema": 1, "job_id": f"xlcraft-{stamp}-{name}", "package": "xlcraft",
        "purpose": f"xlcraft overwritten cells: {purpose}",
        "requires": {"edition": "Microsoft 365"}, "workbooks": books,
    }  # fmt: skip


def _write(root: Path, manifest: dict[str, Any]) -> Path:
    out = root / manifest["job_id"]
    (out / "files").mkdir(parents=True)
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def base_job(root: Path) -> Path:
    steps = [{"op": "open"}, PIVOT, {"op": "save_as", "name": BASE.name, "format": "xlsx"}]
    out = _write(root, _manifest("overwrites-base", "the base workbook",
                                 [{"file": "made.xlsx", "steps": steps}]))  # fmt: skip
    base(out / "files" / "made.xlsx")
    return out


def _keys(ref: str, keys: list[Any]) -> dict[str, Any]:
    sheet, _, cells = ref.partition("!")
    return {"op": "press_keys", "sheet": sheet, "select": cells, "alerts": True, "keys": keys}


def _step(act: Act) -> dict[str, Any]:
    kind, ref, *rest = act
    match kind:
        case "value":
            return {"op": "set_text", "range": ref, "text": [[rest[0]]]}
        case "type" if ref.startswith("Pivot!"):  # a box can open at the first key
            return _keys(ref, [rest[0], _WAIT, _ENTER, _WAIT])
        case "type":
            return {"op": "type_keys", "range": ref, "text": [rest[0], _ENTER], "alerts": True}
        case "delete_key":
            return _keys(ref, [{"key": "delete"}, _WAIT])
        case "keys":
            return _keys(ref, KEYS[rest[0]])
        case "checked":  # a whole number from 1 to 10, of the style given
            return {"op": "add_data_validation", "range": ref, "type": "whole",
                    "operator": "between", "formula1": "1", "formula2": "10",
                    "alert_style": rest[0]}  # fmt: skip
        case "refresh":
            return {"op": "refresh_pivot", "pivot": ref}
        case "fill_down":
            return _keys(ref, [{"chord": ["ctrl", "d"]}, _WAIT])
        case "array":
            return _keys(ref, [rest[0], {"chord": ["ctrl", "shift", "enter"]}, _WAIT])
        case "table_keys":
            return _keys(ref, [{"chord": ["ctrl", "t"]}, _WAIT, _ENTER, {"wait": 2}])
        case "ribbon":
            letters = [x for c in rest[0] for x in (c, _WAIT)]
            return _keys(ref, [{"key": "alt"}, _WAIT, *letters])
        case "cut_keys":
            to = rest[0].partition("!")[2]
            return _keys(ref, [{"chord": ["ctrl", "x"]}, _WAIT, {"chord": ["ctrl", "g"]}, _WAIT,
                               to, _ENTER, _WAIT, {"chord": ["ctrl", "v"]}, _WAIT])  # fmt: skip
        case "clear":
            return {"op": "clear", "range": ref, "what": rest[0]}
        case "paste":
            return {"op": "paste_text", "range": ref, "text": rest[0]}
        case "copy" | "cut":
            return {"op": f"{kind}_range", "range": ref, "destination": rest[0]}
        case "replace":
            return {"op": "replace", "range": ref, "what": rest[0], "replacement": rest[1],
                    "look_at": "part"}  # fmt: skip
        case "remove":
            return {"op": "delete", "range": ref, "shift": rest[0]}
        case "merge":
            return {"op": "merge", "range": ref}
        case "table" | "table_bare":
            return {"op": "add_table", "range": ref, "has_headers": kind == "table",
                    "name": "Made", "style": ""}  # fmt: skip
        case "link":
            return {"op": "add_hyperlink", "range": ref, "address": "https://example.com/",
                    "text_to_display": "shown"}  # fmt: skip
        case "note":
            return {"op": "add_note", "range": ref, "text": "a note"}
        case "comment":
            return {"op": "add_threaded_comment", "range": ref, "text": "a comment"}
        case "validation":
            return {"op": "add_data_validation", "range": ref, "type": "whole",
                    "operator": "greater", "formula1": "0"}  # fmt: skip
        case "condition":
            return {"op": "add_conditional_format", "range": ref, "type": "blanks",
                    "format": {"interior": {"color": 65535}}}  # fmt: skip
        case "format":
            return {"op": "format", "range": ref, "interior": {"color": 65535}}
    raise ValueError(kind)


def job(root: Path, which: str = "1") -> Path:
    books = []
    for case, acts in JOBS[which].items():
        steps = [{"op": "open"}, *({"id": f"{case}__{k}", **_step(a)} for k, a in
                                   enumerate(acts, 1))]  # fmt: skip
        steps.append({"op": "save_as", "name": f"{case}.xlsx", "format": "xlsx"})
        steps.append({"op": "close", "save": False})
        books.append({"file": BASE.name, "steps": steps})
    name = "overwrites" if which == "1" else f"overwrites-{which}"
    out = _write(root, _manifest(name, "one edit to each copy of a workbook", books))
    shutil.copyfile(BASE, out / "files" / BASE.name)
    return out


def seen(data: bytes, *, fields: bool = False) -> list[str]:
    """What a workbook holds that these edits can change, a line each.

    ``fields``: a pivot table's fields' names and its items' places too (``overwrites_6``).
    """
    import xlio

    lines = []
    with xlio.open(io.BytesIO(data)) as book:
        for sheet in book.sheets:
            for c in sheet.cells():
                if c.value is not None or c.formula is not None:
                    lines.append(f"{sheet.name}!{_address(c.row, c.column)} {c.value!r}")
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        texts = {n: z.read(n).decode("utf-8") for n in z.namelist() if n.endswith((".xml", "rels"))}
    names = dict(re.findall(r'<sheet\b[^>]*?\bname="([^"]*)"[^>]*?r:id="([^"]*)"',
                            texts["xl/workbook.xml"]))  # fmt: skip
    targets = {}
    for rel in re.findall(r"<Relationship\b[^>]*>", texts["xl/_rels/workbook.xml.rels"]):
        a = dict(re.findall(r'(\w+)="([^"]*)"', rel))
        targets[a["Id"]] = "xl/" + a["Target"].removeprefix("/xl/")
    for name, rid in names.items():
        xml = texts[targets[rid]]
        for cell in re.findall(r"<c\b[^>]*?(?:/>|>.*?</c>)", xml, re.S):
            formula = re.search(r"<f\b([^>]*?)(?:/>|>(.*?)</f>)", cell, re.S)
            at = re.search(r'\br="([A-Z]+\d+)"', cell)
            if formula is not None and at is not None:
                attrs = " ".join(re.findall(r'\b(?:t|ref)="[^"]*"', formula[1]))
                cm = " cm" if re.search(r'\bcm="', cell.split(">")[0]) else ""
                lines.append(f"{name}!{at[1]} formula ={formula[2] or ''} {attrs}{cm}".rstrip())
        for tag in ("mergeCell", "hyperlink", "dataValidation", "conditionalFormatting"):
            for found in re.findall(rf"<{tag}\b[^>]*>", xml):
                place = re.search(r'\b(?:sq)?ref="([^"]*)"', found)
                lines.append(f"{name} {tag} {place[1] if place else '-'}")
    for part, xml in sorted(texts.items()):
        if re.fullmatch(r"xl/tables/\w+\.xml", part):
            ref = re.search(r'<table\b[^>]*?\bref="([^"]*)"', xml)
            table = re.search(r'<table\b[^>]*?\bdisplayName="([^"]*)"', xml)
            columns = re.findall(r'<tableColumn\b[^>]*?\bname="([^"]*)"', xml)
            assert ref is not None
            assert table is not None
            lines.append(f"table {table[1]} {ref[1]} {columns}")
        elif re.fullmatch(r"xl/pivotTables/\w+\.xml", part):
            place = re.search(r'<location\b[^>]*?\bref="([^"]*)"', xml)
            given = [
                f"{tag} {k}={v}"
                for tag, attrs in re.findall(
                    r"<(pivotTableDefinition|location|item|dataField|pageField"
                    + ("|pivotField" if fields else "")
                    + r")\b([^>]*)>",
                    xml,
                )
                for k, v in re.findall(
                    r"\b(\w*[cC]aption|n|name|item|ref"
                    + ("|x|t" if fields else "")
                    + ')="([^"]*)"',
                    attrs,
                )
            ]
            lines.append(f"pivot table {place[1] if place else '-'} {given}")
        elif re.fullmatch(r"xl/(?:comments\d*|threadedComments/\w+)\.xml", part):
            kind = "note" if "comments" in part.split("/")[1] else "comment"
            places = re.findall(r'<(?:comment|threadedComment)\b[^>]*?\bref="([^"]*)"', xml)
            lines += [f"{kind} {at}" for at in places]
    for name, text in re.findall(r'<definedName\b[^>]*?\bname="([^"]*)"[^>]*>([^<]*)<',
                                 texts["xl/workbook.xml"]):  # fmt: skip
        lines.append(f"name {name} ={text}")
    return lines


def _address(row: int, column: int) -> str:
    letters = ""
    while column:
        column, rest = divmod(column - 1, 26)
        letters = chr(65 + rest) + letters
    return f"{letters}{row}"


def changes(before: list[str], after: list[str]) -> list[str]:
    return [f"- {x}" for x in before if x not in after] + [f"+ {x}" for x in after
                                                          if x not in before]  # fmt: skip


def _said(step: dict[str, Any]) -> str:
    """The act's status, Excel's error and the boxes it showed."""
    found = [str(step.get("status", "absent"))]
    error = step.get("error")
    if isinstance(error, dict):
        found.append(str(error.get("description") or error.get("type")))
    result = step.get("result")
    if step.get("op") in ("press_keys", "type_keys") and isinstance(result, dict):
        for box in [*(result.get("boxes") or []), *(result.get("dialogs") or [])]:
            if box.get("title") not in ("Go To", "Create Table"):
                held = {k: box[k] for k in ("title", "texts", "text", "buttons") if box.get(k)}
                if "texts" in held:  # a file's location names the folder the job ran in
                    held["texts"] = [t for t in held["texts"] if "\u200e\u00bb" not in t]
                found.append("box " + json.dumps(held))
    elif found[0] == "ok":
        refused = re.search(r'"status": "refused".*?"description": "((?:[^"\\]|\\.)*)"',
                            json.dumps(result))  # fmt: skip
        if refused is not None:
            found = ["refused", refused[1]]
        elif '"status": "refused"' in json.dumps(result):
            found = ["refused"]
    return "\t".join(" ".join(x.split()) for x in found)


def base_record(results: Path) -> Path:
    from capture.enter_accept import scrubbed

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    for step in result["workbooks"][0]["steps"]:
        print(step["op"], step["status"])
    scrubbed(results / "artifacts" / BASE.name, BASE)
    return BASE


def record(results: Path) -> Path:
    """The recording of one job's results: ``windows/overwrites.tsv``, or ``_2`` to ``_9``."""
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    which = (
        result["job_id"][-1]
        if result["job_id"][-2:] in ("-2", "-3", "-4", "-5", "-6", "-7", "-8", "-9")
        else "1"
    )
    lines = [f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}; base "
             f"{BASE.name}"]  # fmt: skip
    fields = which in SEEN_FIELDS
    before = seen(BASE.read_bytes(), fields=fields)
    for (case, acts), book in zip(JOBS[which].items(), result["workbooks"], strict=True):
        steps = {s.get("id"): s for s in book["steps"] if s.get("id")}
        for k, act in enumerate(acts, 1):
            shown = " ".join(json.dumps(a) if "\n" in a or "\t" in a else a for a in act)
            lines.append(f"{case}\t{k}\t{shown}\t{_said(steps.get(f'{case}__{k}', {}))}")
        copy = results / "artifacts" / f"{case}.xlsx"
        if copy.exists():
            lines += [
                f"{case}\t\t{x}" for x in changes(before, seen(copy.read_bytes(), fields=fields))
            ]
        else:
            lines.append(f"{case}\t\tnot saved")
    target = CAPTURES / "windows" / f"{SUITE}{'' if which == '1' else '_' + which}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


# On the Mac: the cases whose acts AppleScript or the keys reach there, and the drag.
_MAC_ACTS = {
    "value", "type", "delete_key", "clear", "paste", "copy", "cut", "cut_keys", "fill_down",
    "array", "remove", "table_keys", "table_yes", "link", "delete_lines", "delete_sheet", "drag",
}  # fmt: skip
_MAC_ONLY: dict[str, list[Act]] = {
    "array_table": [("table_keys", "Data!E1:E4")],
    "spill_table": [("table_keys", "Data!L1:L4")],
    "pivot_table": [("table_keys", "Pivot!B5:E9")],
    "header_array": [("table_keys", "Heads!I1:J3")],
    "header_spill": [("table_keys", "Heads!L1:M3")],
    "header_formula_after": [("table_keys", "Way!D30:E32"), ("value", "Way!E30", '="Am"&"ount"')],
    "header_formula_typed": [("table_keys", "Way!D30:E32"), ("type", "Way!E30", '="Am"&"ount"')],
    "header_table_yes": [("table_yes", "Heads!A1:G3")],
    "lost_row": [("delete_lines", "Way!1:1")],
    "lost_column": [("delete_lines", "Way!D:D")],
    "lost_sheet": [("delete_sheet", "Way!A1")],
    "drag_filled": [("drag", "Way!A1:B2", "Way!D1")],
    "drag_empty": [("drag", "Way!A1:B2", "Way!D6")],
    "drag_down": [("drag", "Over!B2:C3", "Over!B3")],
}  # fmt: skip


def mac_cases(which: str = "1") -> dict[str, list[Act]]:
    if which == "5":  # every case, its keys as the Mac's menus and shortcuts give them
        return dict(ASKS)
    cases = {**CASES, **_MAC_ONLY} if which == "1" else JOBS[which]
    if which in ("3", "7"):  # through the dialog, its question answered by Yes
        cases = {
            n: [("table_yes", a[1]) if a[0] == "table" else a for a in acts]
            for n, acts in cases.items()
        }
    return {
        name: acts for name, acts in cases.items()
        if all(a[0] in _MAC_ACTS and a[2:] != ("hyperlinks",) for a in acts)
    }  # fmt: skip


_MOUSE = """ObjC.import("CoreGraphics");
function at(kind, x, y) {
  var e = $.CGEventCreateMouseEvent(null, kind, $.CGPointMake(x, y), 0);
  $.CGEventPost(0, e); delay(0.05);
}
var a = [%f, %f], b = [%f, %f];
at(5, a[0] - 20, a[1] + 10); at(5, a[0], a[1]); delay(0.5); at(1, a[0], a[1]); delay(0.3);
for (var i = 1; i <= 20; i++)
  at(6, a[0] + (b[0] - a[0]) * i / 20, a[1] + (b[1] - a[1]) * i / 20);
delay(0.5); at(2, b[0], b[1]); delay(1); "dragged"
"""


def old_job(root: Path) -> Path:
    """Excel opens the workbooks of :data:`OLD` and saves a copy of each."""
    books = []
    files = sorted(archives.folder(OLD).glob("*.xlsx"))
    for path in files:
        steps = [{"op": "open", "id": "open"},
                 {"op": "save_as", "name": path.name, "format": "xlsx"},
                 {"op": "close", "save": False}]  # fmt: skip
        books.append({"file": path.name, "steps": steps})
    out = _write(root, _manifest("overwrites-old", "tables whose headers differ from their names",
                                 books))  # fmt: skip
    for path in files:
        shutil.copyfile(path, out / "files" / path.name)
    return out


def old_record(results: Path) -> Path:
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    lines = [f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}; "
             f"files/{OLD.name}, made by xlcraft 0.1.0"]  # fmt: skip
    for book in result["workbooks"]:
        name = book["file"]
        said = _said(next((s for s in book["steps"] if s.get("id") == "open"), {}))
        lines.append(f"{name}\topened\t{said}")
        copy = results / "artifacts" / name
        if copy.exists():
            made = seen((archives.folder(OLD) / name).read_bytes())
            lines += [f"{name}\t\t{x}" for x in changes(made, seen(copy.read_bytes()))]
    target = CAPTURES / "windows" / f"{SUITE}_old.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def _corner(picture: Path) -> tuple[float, float]:
    """The right and bottom of the selection's green frame in a picture of the screen, in points."""
    bmp = picture.with_suffix(".bmp")
    subprocess.run(["sips", "-s", "format", "bmp", str(picture), "--out", str(bmp)],
                   capture_output=True, check=True)  # fmt: skip
    data = bmp.read_bytes()
    start, width, height = (struct.unpack_from("<i", data, at)[0] for at in (10, 18, 22))
    deep = struct.unpack_from("<H", data, 28)[0] // 8
    stride = (width * deep + 3) // 4 * 4
    found = []
    for y in range(460, 1400):  # the grid's top, below the ribbon
        row = data[start + stride * (abs(height) - 1 - y if height > 0 else y) :][: width * deep]
        for x in range(0, 1600):
            blue, green, red = row[x * deep : x * deep + 3]
            if red < 50 and 90 < green < 150 and 40 < blue < 110:
                found.append((x, y))
    # the frame's own lines: rows and columns of the picture with many such points
    rows = [y for y, n in Counter(y for _, y in found).items() if n > 100]
    columns = [x for x, n in Counter(x for x, _ in found).items() if n > 40]
    return max(columns) / 2, max(rows) / 2


def mac(which: str = "1") -> None:
    """Make the cases of :func:`mac_cases` in Excel for Mac; copies and a log in
    ``capture/build``."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import key_lines, osascript, quoted

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def said(script: str, language: str = "AppleScript") -> str:
        try:
            r = osascript(script, language)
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

    def drag(source: str, destination: str) -> str:
        select(source)
        picture = BUILD / "drag.png"
        subprocess.run(["screencapture", "-x", str(picture)], check=True)
        right, bottom = _corner(picture)
        places = []
        for ref in (source, destination):
            cell = ref.partition("!")[2].partition(":")[0]
            shown = tell(f'set r to range "{cell}" of active sheet',
                         'return (left position of r as text) & " " & (top of r as text)'
            )  # fmt: skip
            places.append([float(x) for x in shown.split()[1:]])
        (x0, y0), (x1, y1) = places
        start = (right - 25, bottom - 1.5)
        return said(_MOUSE % (*start, start[0] + x1 - x0, start[1] + y1 - y0), "JavaScript")

    def made(act: Act) -> str:
        kind, ref, *rest = act
        sheet, _, cells = ref.partition("!")
        at = f'(range "{cells}" of worksheet "{sheet}" of active workbook)'
        quiet = "set display alerts to false"
        if kind in ("copy", "cut"):
            to, _, there = rest[0].partition("!")
            place = f'(range "{there}" of worksheet "{to}" of active workbook)'
        match kind:
            case "value":
                what = "formula" if rest[0].startswith("=") else "value"
                return tell(quiet, f"set {what} of {at} to {quoted(rest[0])}")
            case "clear":
                command = {"contents": "clear contents", "all": "clear range",
                           "formats": "clear range formats"}[rest[0]]  # fmt: skip
                return tell(quiet, f"{command} {at}")
            case "remove":
                way = {"up": "shift up", "left": "shift to left"}[rest[0]]
                return tell(quiet, f"delete range {at} shift {way}")
            case "copy":
                return tell(quiet, f"copy range {at} destination {place}")
            case "cut":
                return tell(quiet, f"cut range {at}",
                            f'paste worksheet (worksheet "{to}" of active workbook) '
                            f"destination {place}")  # fmt: skip
            case "link":
                given = '{address:"https://example.com/", text to display:"shown"}'
                return tell(quiet, f"make new hyperlink at {at} with properties {given}")
            case "paste":
                select(ref)
                subprocess.run(["pbcopy"], input=rest[0].encode(), check=True)
                return person('keystroke "v" using command down', "delay 1")
            case "type":
                select(ref)
                return person(*key_lines(rest[0]), "delay 1")
            case "delete_key":
                select(ref)
                return person("key code 117", "delay 1")
            case "fill_down":
                select(ref)
                return person('keystroke "d" using control down', "delay 1")
            case "array":
                select(ref)
                return person(f"keystroke {quoted(rest[0])}", "delay 0.5",
                              "key code 36 using {control down, shift down}", "delay 1"
                )  # fmt: skip
            case "table_keys" | "table_yes":
                select(ref)
                person('keystroke "t" using control down', "delay 1.5")
                box = boxes()
                done = f"{person('key code 36', 'delay 1.5')} after {box}"
                if kind == "table_yes":  # what Excel then asks
                    done += f" then {boxes()} {click('Yes')}"
                    time.sleep(1.5)
                return done
            case "cut_keys":
                select(ref)
                person('keystroke "x" using command down', "delay 0.5")
                select(rest[0])
                return person('keystroke "v" using command down', "delay 1")
            case "delete_lines":
                select(ref)
                return person('keystroke "-" using control down', "delay 1")
            case "delete_sheet":
                select(ref)
                return person('click (first menu item of menu 1 of menu item "Sheet" of menu '
                              '"Edit" of menu bar item "Edit" of menu bar 1 whose name starts '
                              'with "Delete")', "delay 1")  # fmt: skip
            case "drag":
                return drag(ref, rest[0])
            case "merge":
                return tell(quiet, f"merge {at}")
            case "checked":  # a whole number from 1 to 10, of the style given
                return tell(quiet, f"add data validation (validation of {at}) type validate whole "
                            f"number alert style valid alert {rest[0]} operator operator between "
                            'formula1 "1" formula2 "10"')  # fmt: skip
            case "refresh":
                return tell(quiet, f'refresh table (pivot table "{ref}" of worksheet "Pivot" '
                            "of active workbook)")  # fmt: skip
            case "keys":
                return mac_keys(ref, rest[0])
        raise ValueError(kind)

    def menu(bar: str, starts: str) -> str:
        return person(f'click (first menu item of menu "{bar}" of menu bar item "{bar}" of menu '
                      f'bar 1 whose name starts with "{starts}")', "delay 1.5")  # fmt: skip

    def mac_keys(ref: str, name: str) -> str:
        """The Mac's way to each of :data:`KEYS`' sequences; a box answered here is recorded."""
        select(ref)
        match name:
            case "sort":
                return menu("Data", "Sort")
            case "insert_down" | "delete_up":
                done = menu("Insert", "Cells") if name == "insert_down" else menu("Edit", "Delete")
                box = boxes()  # the dialog: its default for a row of cells, shift down or up
                return f"{done} {box} {person('key code 36', 'delay 1.5')}"
            case "name_delete":  # the object model's route: the Name Manager's list is not scripted
                return tell('delete named item "Dest" of active workbook')
            case "copy_to_B2" | "copy_to_B2_B3":
                person('keystroke "c" using command down', "delay 0.5")
                select(f"{ref.partition('!')[0]}!{name.removeprefix('copy_to_').replace('_', ':')}")
                return person('keystroke "v" using command down', "delay 1", "key code 53")
            case "delete_sheet":
                person('click (first menu item of menu 1 of menu item "Sheet" of menu "Edit" of '
                       'menu bar item "Edit" of menu bar 1 whose name starts with "Delete")',
                       "delay 1")  # fmt: skip
                box = boxes()
                return f"{box} {click('Delete')}"
            case "close":  # the question is a sheet on the workbook's window
                asked = person(
                    'keystroke "w" using command down', "delay 1.5", 'set out to ""',
                    "repeat with w in windows", "repeat with b in (sheets of w)",
                    "repeat with t in (static texts of b)", 'set out to out & (value of t) & " "',
                    "end repeat", "repeat with k in (buttons of b)",
                    'set out to out & "<" & (name of k) & "> "', "end repeat", "end repeat",
                    "end repeat", "return out",
                )  # fmt: skip
                cancel = person("repeat with w in windows", "if exists sheet 1 of w then",
                                'click button "Cancel" of sheet 1 of w', 'return "Cancel"',
                                "end if", "end repeat")  # fmt: skip
                return f"{asked} {cancel}"
        raise ValueError(name)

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
        """Click the first of the buttons named that the front box shows."""
        given = ", ".join(f'"{n}"' for n in names)
        # the front box first: one may wait behind it
        return person("repeat with w in windows", f"repeat with n in {{{given}}}",
                      'if subrole of w is not "AXStandardWindow" and exists button n of w then',
                      "click button n of w", "delay 0.7", "return n as text", "end if",
                      "end repeat", "end repeat")  # fmt: skip

    for case, acts in mac_cases(which).items():
        src = CONTAINER / f"{SUITE}_{case}.xlsx"
        shutil.copyfile(BASE, src)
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
    name = SUITE if which == "1" else f"{SUITE}_{which}"
    (BUILD / f"{name}_mac.json").write_text(json.dumps(log, indent=1) + "\n")


def mac_record(build: Path) -> Path:
    (held,) = build.glob(f"{SUITE}*_mac.json")
    name = held.stem.removesuffix("_mac")
    log = json.loads(held.read_text(encoding="utf-8"))
    lines = [f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}; base {BASE.name}"]
    fields = name.removeprefix(SUITE).removeprefix("_") in SEEN_FIELDS
    before = seen(BASE.read_bytes(), fields=fields)
    for case in log["steps"]:
        for k, step in enumerate(log["steps"][case], 1):
            box = f"\tbox {step['box']}" if step["box"] else ""
            act = step["act"].replace("\t", "\\t").replace("\n", "\\n")
            lines.append(f"{case}\t{k}\t{act}\t{step['said']}{box}")
        copy = build / f"{SUITE}_{case}.mac.xlsx"
        if copy.exists():
            lines += [
                f"{case}\t\t{x}" for x in changes(before, seen(copy.read_bytes(), fields=fields))
            ]
        else:
            lines.append(f"{case}\t\tnot saved")
    target = CAPTURES / f"{name}_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    actions = ("base-job", "base-record", "job", "job-2", "job-3", "job-4", "job-5", "job-6",
               "job-7", "job-8", "job-9", "job-old", "record", "record-old", "mac", "mac-2",
               "mac-3", "mac-4", "mac-5", "mac-6", "mac-7", "mac-8", "mac-9",
               "mac-record")  # fmt: skip
    parser.add_argument("action", choices=actions)
    parser.add_argument("path", type=Path, nargs="?")
    args = parser.parse_args()
    if args.action in (
        "mac",
        "mac-2",
        "mac-3",
        "mac-4",
        "mac-5",
        "mac-6",
        "mac-7",
        "mac-8",
        "mac-9",
    ):
        mac(args.action[4:] or "1")
        return
    if args.path is None:
        parser.error(f"{args.action} needs a path")
    made = {"base-job": base_job, "base-record": base_record, "job": job, "record": record,
            "job-2": lambda path: job(path, "2"),
            "job-3": lambda path: job(path, "3"), "job-4": lambda path: job(path, "4"),
            "job-5": lambda path: job(path, "5"), "job-6": lambda path: job(path, "6"),
            "job-7": lambda path: job(path, "7"), "job-8": lambda path: job(path, "8"),
            "job-9": lambda path: job(path, "9"),
            "job-old": old_job, "record-old": old_record, "mac-record": mac_record}  # fmt: skip
    print(made[args.action](args.path))


if __name__ == "__main__":
    main()
