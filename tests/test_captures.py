"""The committed captures hold what later code is checked against."""

import csv
import importlib
import json
import re
from collections import Counter
from pathlib import Path
from typing import Any

import pytest

CAPTURES = Path(__file__).parent / "captures"


def _rows(name):
    with (CAPTURES / name).open(encoding="utf-8") as f:
        lines = [line for line in f if not line.startswith("#")]
    return list(csv.DictReader(lines, delimiter="\t", quoting=csv.QUOTE_NONE))


def test_entry_formula_and_value_agree():
    rows = _rows("entry.tsv")
    assert len(rows) == 290
    by_input = {}
    for row in rows:
        by_input.setdefault((row["target"], row["input"]), {})[row["method"]] = row
    fields = ("shown", "type", "value", "formula", "number_format", "quote_prefix", "wrap")
    for methods in by_input.values():
        assert [methods["formula"][f] for f in fields] == [methods["value"][f] for f in fields]


@pytest.mark.parametrize("route", ["keys", "script"])
def test_windows_typing_gives_a_date_the_formats_set_gives_one(route):
    # A date, a time, a time with seconds and a date and time typed into a General cell take
    # Excel's built-in formats 14, 20, 21 and 22 on Windows as on the Mac (DATE_FORMATS).
    from xlcraft._convert import DATE_FORMATS

    rows = {row["input"]: row for row in _rows(f"windows/typing_{route}.tsv")
            if row["target"] == "general"}  # fmt: skip
    codes = {14: "m/d/yyyy", 20: "h:mm", 21: "h:mm:ss", 22: "m/d/yyyy h:mm"}
    typed = {"date": "1/2/2026", "time": "13:45", "time_seconds": "1:45:30",
             "datetime": "1/2/2026 13:45"}  # fmt: skip
    for kind, text in typed.items():
        assert rows[text]["number_format"] == codes[DATE_FORMATS[kind]], kind


def test_refit_rows_follow_scripted_edits_and_columns_do_not():
    all_rows = _rows("refit.tsv")
    rows = {row["key"]: row for row in all_rows if row["axis"] == "row"}
    columns = {row["key"]: row for row in all_rows if row["axis"] == "column"}
    default = float(rows["control_untouched"]["live_size"])
    for key in ("font_size_up", "font_size_up_empty", "wrap_on_long_text", "value_into_wrapped"):
        assert float(rows[key]["live_size"]) > default, key
        assert rows[key]["custom"] == "0", key
    assert rows["font_size_up_custom_height"]["custom"] == "1"
    assert float(rows["font_size_down"]["live_size"]) == default
    widened = {k for k, r in columns.items() if r["best_fit"] == "1"}
    assert widened == {"format_after_value"}


# What xlcraft stores differently from Excel for the entries of capture enter_accept, each with
# its reason; every other cell is the same as Excel's.
ENTER_EXPECTED = {
    # The job ran with Excel's alerts off, which accepts the correction Excel offers for a
    # formula it does not take; with alerts on, Excel asks. xlcraft raises FormulaError instead,
    # and the cell keeps its text.
    "B20": "typed =1+: Excel with alerts off stores the correction =1",
    "B21": "typed ==1: Excel with alerts off stores the correction =1",
    "B22": "typed -5-: Excel with alerts off stores the correction -5",
}


def _unescape(text):
    out, i = [], 0
    while i < len(text):
        if text[i] == "\\":
            out.append({"t": "\t", "n": "\n", "r": "\r", "\\": "\\"}[text[i + 1]])
            i += 2
        else:
            out.append(text[i])
            i += 1
    return "".join(out)


def test_enter_and_paste_as_excel_types_and_pastes(tmp_path):
    import xlio
    import xlrecalc
    from capture.enter_accept import PASTED, TYPED

    import xlcraft

    windows = CAPTURES / "windows"
    lines = (windows / "enter_accept.tsv").read_text(encoding="utf-8").splitlines()
    excel = {row["cell"]: row for row in csv.DictReader(
        [line for line in lines if not line.startswith("#")], delimiter="\t",
        quoting=csv.QUOTE_NONE)}  # fmt: skip
    with xlcraft.open(windows / "enter_accept_base.xlsx") as book:
        sheet = book["Sheet1"]
        for ref, text in TYPED:
            try:
                sheet.enter(ref, text)
            except xlrecalc.FormulaError:
                assert ref in ENTER_EXPECTED
        for ref, text in PASTED:
            sheet.write_text(ref, text)
        book.save(tmp_path / "ours.xlsx")
    with xlio.open(tmp_path / "ours.xlsx") as book:
        formats = book.styles.cell_formats
        ours = {}
        for c in book.sheet(0).cells():
            f = formats[c.style]
            ours[f"{chr(64 + c.column)}{c.row}"] = [
                repr(c.value), str(c.type), "" if c.formula is None else c.formula.text,
                str(f.number_format_id), int(f.quote_prefix),
                int(bool(f.alignment and f.alignment.wrap_text)),
            ]  # fmt: skip
    assert set(ours) == set(excel)
    for ref, row in excel.items():
        theirs = [
            _unescape(row["value"]), row["type"], row["formula"], row["number_format_id"],
            int(row["quote_prefix"]), int(row["wrap"]),
        ]  # fmt: skip
        if ref in ENTER_EXPECTED:
            assert ours[ref] != theirs, ref  # still differs: remove it from the list when not
        else:
            assert ours[ref] == theirs, ref


def test_write_text_ends_as_excels_paste_on_both_platforms(tmp_path):
    import json

    from capture.trailing_breaks import BLOCK, CASES, cell_of

    import xlcraft
    from tests.workbooks import write

    for name in ("trailing_breaks_mac.tsv", "windows/trailing_breaks.tsv"):
        lines = (CAPTURES / name).read_text(encoding="utf-8").splitlines()
        excel = {
            key: block for key, text, block in (line.split("\t") for line in lines[2:])
            if not key.startswith("typed")
        }  # fmt: skip
        assert set(excel) == {key for key, _ in CASES}
        with xlcraft.open(write(tmp_path / "in.xlsx", "")) as book:
            sheet = book["Data"]
            for i, (key, text) in enumerate(CASES):
                row = cell_of(i)
                sheet.set_values(f"B{row}", [["old", "old"]] * BLOCK)
                sheet.write_text(f"B{row}", text)
                got = sheet.values(f"B{row}:C{row + BLOCK - 1}")
                ours = " / ".join("|".join("" if v is None else v for v in r) for r in got)
                assert ours == excel[key], (name, key, json.dumps(text))


# Layout records xlcraft writes differently from Excel in capture layout_accept, with the reason.
LAYOUT_EXPECTED = {}
# M1, 1234567.891 typed straight after a number shown with an exponent, which Excel for Windows
# widens there alone (xlformat's CAPTURING item 127; CAPTURING.md, "Known deviations")
AFTER_AN_EXPONENT = '<col min="13" max="13" width="10" bestFit="1" customWidth="1"/>'


def test_layout_as_excel_lays_it_out_on_both_platforms(tmp_path):
    from capture.layout_accept import edit_with_xlcraft, layout_records

    for name, platform, case in (
        ("layout_mac", "mac", "mac"),
        ("windows/layout", "windows", "windows"),
        ("windows/layout_full", "windows", "windows_full"),
    ):
        lines = (CAPTURES / f"{name}.tsv").read_text(encoding="utf-8").splitlines()
        excel = [tuple(line.split("\t", 1)) for line in lines if not line.startswith("#")]
        out = tmp_path / f"{case}.xlsx"
        full = case != "windows"
        edit_with_xlcraft(CAPTURES / f"{name}_base.xlsx", out, platform, full)
        ours = layout_records(out)
        assert [kind for kind, _ in ours] == [kind for kind, _ in excel], case
        for (kind, mine), (_, theirs) in zip(ours, excel, strict=True):
            if (case, kind) in LAYOUT_EXPECTED:
                assert mine != theirs, (case, kind)  # remove it from the list when equal
            elif kind == "cols" and platform == "windows" and AFTER_AN_EXPONENT in theirs:
                assert mine == theirs.replace(AFTER_AN_EXPONENT, ""), (case, kind)
            else:
                assert mine == theirs, (case, kind)


def _volatile(data):
    """A part without what changes from one new workbook to the next: ids, times."""
    import re

    data = re.sub(rb"\{[0-9A-F-]{36}\}", b"{ID}", data)
    return re.sub(rb"\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ", b"TIME", data)


def test_new_is_excels_new_workbook_on_both_platforms(tmp_path):
    import zipfile

    import xlcraft

    for name, platform in (("windows/new_workbook.xlsx", "windows"),
                           ("new_workbook_mac.xlsx", "mac")):  # fmt: skip
        with xlcraft.new(platform=platform) as book:
            book.save(tmp_path / f"{platform}.xlsx")
        with (
            zipfile.ZipFile(CAPTURES / name) as a,
            zipfile.ZipFile(tmp_path / f"{platform}.xlsx") as b,
        ):
            assert a.namelist() == b.namelist()
            for part in a.namelist():
                assert _volatile(a.read(part)) == _volatile(b.read(part)), (platform, part)


def test_clear_as_excels_clear_menu_on_the_mac(tmp_path):
    from capture.clear_accept import edit_with_xlcraft, plain_records

    lines = (CAPTURES / "clear_mac.tsv").read_text(encoding="utf-8").splitlines()
    excel = [tuple(line.split("\t", 1)) for line in lines if not line.startswith("#")]
    out = tmp_path / "out.xlsx"
    assert edit_with_xlcraft(CAPTURES / "clear_mac_base.xlsx", out) == []
    assert plain_records(out) == excel


def test_clear_on_the_mac_on_the_committed_base(tmp_path):
    import re
    import zipfile

    from capture.accept import compare
    from capture.clear_accept import edit_with_xlcraft, kept_records

    excel, out = CAPTURES / "clear_on_base_mac.xlsx", tmp_path / "out.xlsx"
    assert edit_with_xlcraft(CAPTURES / "clear_mac_base.xlsx", out, "mac") == []
    assert kept_records(out) == kept_records(excel)
    assert not [line for line in compare(excel, out) if not line.startswith("part")]
    # The Mac's Hyperlinks.Delete also resets the cell's style, where the menu's Clear
    # Hyperlinks (Windows) keeps the Hyperlink style, as xlcraft does.
    cells = []
    for path in (excel, out):
        with zipfile.ZipFile(path) as z:
            cells.append(
                re.search(r'<c r="D9"[^>]*>', z.read("xl/worksheets/sheet1.xml").decode())[0]
            )
    assert cells == ['<c r="D9" t="s">', '<c r="D9" s="3" t="s">']


def test_clear_as_excels_clear_menu_on_windows(tmp_path):
    from capture.accept import compare
    from capture.clear_accept import edit_with_xlcraft, kept_records

    excel, out = CAPTURES / "windows/clear_excel.xlsx", tmp_path / "out.xlsx"
    assert edit_with_xlcraft(CAPTURES / "clear_mac_base.xlsx", out, "windows") == []
    assert kept_records(out) == kept_records(excel)
    # Every cell equal. The parts differ by Excel's own save of a Mac file: its descent on every
    # row and its sheet defaults, its note boxes, its relationship ids; and by the unused cell
    # format and the row spans xlio keeps and drops (CAPTURING.md, known deviations).
    assert compare(excel, out) == [
        "part differs: docProps/app.xml", "part differs: docProps/core.xml",
        "part differs: xl/drawings/vmlDrawing1.vml", "part differs: xl/styles.xml",
        "part differs: xl/workbook.xml", "part differs: xl/worksheets/_rels/sheet1.xml.rels",
        "part differs: xl/worksheets/sheet1.xml",
    ]  # fmt: skip


def test_sheets_and_names_as_excel_makes_them_on_both_platforms(tmp_path):
    from capture.book_accept import compare, edit_with_xlcraft

    for folder, platform in ((CAPTURES, "mac"), (CAPTURES / "windows", "windows")):
        prefix = "book_mac" if platform == "mac" else "book"
        out = tmp_path / f"{platform}.xlsx"
        edit_with_xlcraft(folder / f"{prefix}_base.xlsx", out, platform)
        assert compare(folder / f"{prefix}_excel.xlsx", out) == [], platform


def test_wrapped_cells_held_at_the_width_their_rows_were_fitted_at(tmp_path):
    from capture.wrap_fit import held_records, held_with_xlcraft

    for name, platform in (("windows/wrap_held.tsv", "windows"), ("wrap_held_mac.tsv", "mac")):
        lines = (CAPTURES / name).read_text(encoding="utf-8").splitlines()
        held_with_xlcraft(platform, tmp_path / f"{platform}.xlsx")
        assert held_records(tmp_path / f"{platform}.xlsx") == lines[1:], platform


def test_column_fit_over_wrapped_cells(tmp_path):
    import re

    from capture.wrap_fit import CASES, WIDTH, read

    import xlcraft

    pattern = r'<col min="(\d+)" max="\d+" width="([^"]+)"'
    for name, platform in (("windows/wrap_fit.tsv", "windows"), ("wrap_fit_mac.tsv", "mac")):
        lines = (CAPTURES / name).read_text(encoding="utf-8").splitlines()
        excel = dict(re.findall(pattern, lines[1]))
        with xlcraft.new(platform=platform) as book:
            sheet = book["Sheet1"]
            for column, text in CASES:
                sheet.set(f"{column}1", text)
                sheet.format(f"{column}1", alignment=xlcraft.Alignment(wrap_text=True))
                sheet.set_column_width(column, WIDTH)
            for column, _ in CASES:
                sheet.autofit_columns(f"{column}:{column}")
            book.save(tmp_path / "out.xlsx")
        ours = dict(re.findall(pattern, read(tmp_path / "out.xlsx")[0]))
        # Excel fits a wrapped cell to its lines as they wrap at the column's width (18.5,
        # wider than the default the rows were fitted at when wrapping was turned on).
        assert ours == excel, platform


def test_windows_captures_match_their_committed_manifests():
    import hashlib
    import re

    manifests = {
        hashlib.sha256(path.read_bytes()).hexdigest(): path.name
        for path in (CAPTURES / "windows").glob("*.job.json")
    }
    cited = 0
    for path in (CAPTURES / "windows").glob("*.tsv"):
        for sha in re.findall(r"manifest_sha256 ([0-9a-f]{64})", path.read_text(encoding="utf-8")):
            assert sha in manifests, path.name
            cited += 1
    assert cited >= 3


# Differences left to xlio and xlrecalc, by platform and sequence: lines that differ.
STRUCTURE_EXPECTED: dict[tuple[str, str], int] = {}


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_structural_edits_as_excel_makes_them(tmp_path, platform):
    from capture.structure_accept import (
        SEQUENCES,
        edit_with_xlcraft,
        records,
        refusals_with_xlcraft,
    )

    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    base = folder / f"structure_base{suffix}.xlsx"
    lines = (folder / f"structure{suffix}.tsv").read_text(encoding="utf-8").splitlines()
    excel: dict[str, list[str]] = {}
    for line in lines[1:]:
        name, _, rest = line.partition("\t")
        excel.setdefault(name, []).append(rest)
    for name, steps in SEQUENCES.items():
        out = tmp_path / f"{name}.xlsx"
        edit_with_xlcraft(base, out, platform, steps)
        ours = records(out)
        differ = [x for x in excel[name] if x not in ours] + [
            x for x in ours if x not in excel[name]
        ]
        assert len(differ) == STRUCTURE_EXPECTED.get((platform, name), 0), (name, differ)
    # Every refusal Excel makes, xlcraft makes. On the Mac, Excel makes no change and raises no
    # error for a deletion through part of a legacy array, which xlcraft refuses.
    theirs = [line.rsplit("\t", 1)[1] for line in excel["refusal"]]
    ours = [line.rsplit("\t", 1)[1].split()[0] for line in refusals_with_xlcraft(base, platform)]
    assert ours == ["refused"] * len(ours)
    assert (
        theirs
        == ["refused"] * 2 + (["made"] if platform == "mac" else ["refused"]) + ["refused"] * 5
    )


# Codes xlcraft gives where Excel refuses an edit or makes no change (capture structure_more).
MORE_CODES = {
    "table_cut_down": "cells.table",
    "table_partly_down": "cells.table",
    "table_header_rows": "rows.table_header", "name_case_taken": "sheets.name_taken",
    "pivot_rows_through": "rows.pivot_table", "pivot_columns_through": "columns.pivot_table",
}  # fmt: skip
# Edits Excel makes whose result differs from xlcraft's, by case: none left.
MORE_EXPECTED: dict[str, int] = {}


# Cells inserted down inside a table, narrower than it: the object model refuses them, Insert
# Cells inserts a table row (capture structure_ui, both platforms), which xlcraft makes.
TABLE_ROWS = {"table_cut_down"}


def _ui_changes(platform: str = "mac") -> dict[str, set[str]]:
    """structure_ui's changes by case, without the sheet a person had to select."""
    path = CAPTURES / (
        "windows/structure_ui.tsv" if platform == "windows" else "structure_ui_mac.tsv"
    )
    out: dict[str, set[str]] = {}
    for line in path.read_text("utf-8").splitlines()[1:]:
        name, flag, rest = [*line.split("\t", 2), "", ""][:3]
        if not flag and not rest.startswith(("+ active", "- active")):
            out.setdefault(name, set()).add(rest)
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_structural_refusals_and_active_sheet_as_excel(tmp_path, platform):
    from capture.structure_more import CASES, PIVOT_STEPS, changes, edit_with_xlcraft, state

    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    base = folder / f"structure_more_base{suffix}.xlsx"
    rows = [
        line.split("\t", 3)
        for line in (folder / f"structure_more{suffix}.tsv").read_text("utf-8").splitlines()[1:]
    ]
    outcome = {r[0]: r[2] for r in rows if r[1]}
    excel = {name: [r[3] for r in rows if r[0] == name and not r[1]] for name in outcome}
    cases = dict(CASES)
    if platform == "windows":
        cases |= {name: [step] for name, step in PIVOT_STEPS.items()}
    for name, steps in cases.items():
        if name not in outcome:
            continue  # a case added since this platform's capture
        source = CAPTURES / "windows/structure_more_pivot.xlsx" if name in PIVOT_STEPS else base
        out = tmp_path / f"{name}.xlsx"
        ours = edit_with_xlcraft(source, platform, steps, out)
        if name == "table_partly_right":
            # B3:C3 in a table at A1:B5: starts inside, runs past its last column. Excel for
            # Windows inserts table columns there (xlrecalc's structure_table_commands, C4:E5 in
            # B2:F8); Excel for Mac's object model refuses it: the operation follows Windows
            assert ours == "made", name
        elif name == "table_cut_right":  # the object model refuses it; a table column, below
            assert ours == "made", name
        elif name in TABLE_ROWS:  # the object model refuses it; xlcraft inserts a table row
            assert ours == "made", name
            menus = _ui_changes(platform)[name]
            ours_changes = changes(state(base, selection=False), state(out, selection=False))
            assert set(ours_changes) == menus, (name, sorted(set(ours_changes) ^ menus))
        elif name == "pivot_rows_past":  # made below the pivot table: nothing in it moves
            assert ours == "made"
            assert changes(state(source), state(out)) == excel[name] == []
        elif outcome[name] == "unchanged":
            assert ours == MORE_CODES.get(name, "sheets.name_invalid"), name
        else:
            assert ours == "made", name
            differ = set(changes(state(base), state(out))) ^ set(excel[name])
            assert len(differ) == MORE_EXPECTED.get(name, 0), (name, sorted(differ))


def _notes_and_cells(lines):
    notes = ("note ", "thread ")
    return {x.split(" fmt=")[0] for x in lines if x.startswith(notes) or "!" in x.split(" ")[0]}


def _without_boxes(lines):
    return [x for x in lines if not x.startswith("box ")]


# Note boxes Excel moves where xlrecalc's edit_note_shapes does not place them, by platform and
# sequence: lines that differ. A known deviation of xlrecalc's: near rows fitted to their text,
# Excel moves boxes inconsistently. Windows: rows inserted below row 1, 105 points tall by fitting
# (no customHeight), are saved at the default height, yet Excel moves the boxes below them as far
# as two rows of row 1's height (280 pixels). Mac: Excel for Mac's save of this Windows file lays
# out again boxes the edit does not move (rows_delete's box for D3, above both deleted rows), so
# these lines are not the edit's.
NOTE_BOXES = {
    ("windows", "rows_insert"): 6,
    ("mac", "rows_insert"): 10, ("mac", "rows_delete"): 2, ("mac", "columns"): 4,
    ("mac", "cells_down"): 4, ("mac", "cells_left"): 4,
}  # fmt: skip
# Excel keeps a row record for a row whose cells a shift empties when a note is in it.
NOTE_ROWS = {("windows", "cells_left"): 1}


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_notes_and_threads_move_as_excel_moves_them(tmp_path, platform):
    from capture.structure_accept import edit_with_xlcraft
    from capture.structure_notes import SEQUENCES, notes

    suffix = "" if platform == "windows" else "_mac"
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    excel: dict[str, list[str]] = {}
    for line in (folder / f"structure_notes{suffix}.tsv").read_text("utf-8").splitlines()[1:]:
        name, _, rest = line.partition("\t")
        excel.setdefault(name, []).append(rest)
    base = CAPTURES / "windows/structure_notes_base.xlsx"
    for name, steps in SEQUENCES.items():
        out = tmp_path / f"{name}.xlsx"
        edit_with_xlcraft(base, out, platform, steps)
        ours = notes(out)
        boxes = {x for x in ours if x.startswith("box ")} ^ {
            x for x in excel[name] if x.startswith("box ")
        }
        assert len(boxes) == NOTE_BOXES.get((platform, name), 0), (name, sorted(boxes))
        if platform == "mac":  # Excel for Mac's save of a Windows file rewrites its layout
            assert _notes_and_cells(ours) == _notes_and_cells(excel[name]), name
        else:
            rest = set(_without_boxes(ours)) ^ set(_without_boxes(excel[name]))
            assert len(rest) == NOTE_ROWS.get((platform, name), 0), (name, sorted(rest))


# Copies and moves whose result differs from Excel's, by case: none left.
COPY_EXPECTED: dict[str, int] = {}
COPY_REFUSED = {
    "copy_into_merge": "range.merged",
    "cut_merge_half": "range.merged",
    "copy_into_array": "range.legacy_array",
    "copy_past_grid": "range.off_grid",
    "cut_rows": "range.legacy_array",
    "cut_array_part": "range.legacy_array",
}


def _copy_excel(platform: str, route: str) -> dict[str, list[str]]:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    name = f"copy_{route}.tsv" if platform == "windows" else f"copy_{route}_mac.tsv"
    excel: dict[str, list[str]] = {}
    for line in (folder / name).read_text("utf-8").splitlines()[1:]:
        case, *rest = line.split("\t")
        excel.setdefault(case, []).append("\t".join(rest).strip("\t"))
    return excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_copies_and_moves_as_excel_makes_them(tmp_path, platform):
    from capture.copy_accept import CASES, copy_state
    from capture.structure_more import changes

    import xlcraft

    excel = _copy_excel(platform, "script")  # the object model's: the ranges as given
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    base = folder / ("copy_base.xlsx" if platform == "windows" else "copy_base_mac.xlsx")
    before = copy_state(base)
    checked = 0
    for name, steps in CASES.items():
        if name not in excel or name.startswith("copy_sheet"):
            continue  # sheet copies: below
        out = tmp_path / f"{name}.xlsx"
        refused = None
        said: list[xlcraft.Notice] = []
        with xlcraft.open(base, platform=platform, on_notice=said.append) as book:
            try:
                for op, source, destination in steps:
                    sheet, _, ref = source.partition("!")
                    if op == "copy":
                        book[sheet].copy_range(ref, destination)
                    else:
                        book[sheet].move_range(ref, destination, replace=True)
            except xlcraft.RefusedError as e:
                refused = e.code
            else:
                book.save(out)
        # moves over cells formulas read are counted, as Excel shows them #REF!; a block
        # pasted from one cell says what it replaced
        assert {n.code for n in said} <= {"references.lost", "copy.replaces_cells"}, name
        if refused is not None:
            assert COPY_REFUSED.get(name) == refused, name
            assert excel[name][0].endswith("unchanged"), name
            checked += 1
            continue
        assert name not in COPY_REFUSED, name
        theirs = set(excel[name][1:])
        ours = set(changes(before, copy_state(out)))
        assert len(ours ^ theirs) == COPY_EXPECTED.get(name, 0), (name, sorted(ours ^ theirs))
        checked += 1
    assert checked >= 18


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_sheet_copies_as_excel_makes_them(tmp_path, platform):
    from capture.copy_accept import CASES, copy_state
    from capture.structure_more import changes

    import xlcraft

    excel = _copy_excel(platform, "script")
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    base = folder / ("copy_base.xlsx" if platform == "windows" else "copy_base_mac.xlsx")
    before = copy_state(base)
    for name in ("copy_sheet_after", "copy_sheet_before"):
        ((_, sheet, place),) = CASES[name]
        where, _, other = place.partition(":")
        out = tmp_path / f"{name}.xlsx"
        with xlcraft.open(base, platform=platform) as book:
            book.copy_sheet(sheet, **{where: other})
            book.save(out)
        differ = set(changes(before, copy_state(out))) ^ set(excel[name][1:])
        # left to xlrecalc: Excel writes the copy's B1:B6 as one shared formula (the sheet's own
        # are six formulas), reading the same; one line each, ours and Excel's
        assert len(differ) == (12 if name == "copy_sheet_after" else 0), (name, sorted(differ))
        assert all(x.startswith("+ Data (2)!B") for x in differ), sorted(differ)


# The cases with a merge in the source or destination: by keys, selecting a cell of a merge selects
# the whole merge, so a person's paste differs from the object model's there (and only there,
# among these); xlcraft follows the object model, checked above on both platforms.
MERGE_BY_KEYS = {"copy_merge_first", "copy_merge_covered", "cut_merge_half", "copy_into_merge",
                 "cut_into_merge"}  # fmt: skip
MERGE_ALIKE = {"copy_merge", "cut_rows_clear"}


def _platform_values(row: str) -> str:
    """A recorded row without what follows the platform: the Normal font and a row's descent."""
    row = re.sub(r"\('(?:Aptos Narrow|Calibri)', [0-9.]+, ", "('FONT', SIZE, ", row)
    return re.sub(r'x14ac:dyDescent="[0-9.]+"', 'x14ac:dyDescent="D"', row)


def test_a_persons_keys_paste_the_same_on_both_platforms():
    """Capture ``copy_keys`` on both platforms: the same cases, the same cells changed."""
    mac, windows = _copy_excel("mac", "keys"), _copy_excel("windows", "keys")
    for name in MERGE_BY_KEYS | MERGE_ALIKE:
        assert mac[name][0] == windows[name][0], name
        ours = {_platform_values(r) for r in mac[name][1:]}
        theirs = {_platform_values(r) for r in windows[name][1:]}
        assert ours == theirs, (name, sorted(ours ^ theirs))


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_keys_and_the_object_model_differ_where_a_merge_is_selected(platform):
    keys, script = _copy_excel(platform, "keys"), _copy_excel(platform, "script")
    for name in MERGE_BY_KEYS:
        assert set(keys[name]) != set(script[name]), name
    for name in MERGE_ALIKE:
        assert set(keys[name]) == set(script[name]), name


def test_a_sheet_copy_needs_a_place(tmp_path):
    import xlcraft

    # with neither Before nor After Excel's object model makes a new workbook: not here
    with xlcraft.open(CAPTURES / "windows" / "copy_base.xlsx") as book:
        with pytest.raises(ValueError, match="before or after"):
            book.copy_sheet("Other")
        assert [s.name for s in book.sheets] == ["Data", "Other"]


# By sequence (both platforms): columns_delete and delete_s, the base opens on S, so Excel has drawn
# its charts and writes their lost references in its drawn form, where xlcraft writes the form of a
# chart not drawn (capture chart_undrawn; docs/differs.md); cells_right, the ignored error's ranges
# come in another order (B12:B13 A14).
OBJECTS_EXPECTED = {"columns_delete": 2, "delete_s": 2}


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_charts_drawings_and_sheet_places_move_as_excel_moves_them(tmp_path, platform):
    from capture.structure_accept import edit_with_xlcraft
    from capture.structure_more import changes, state
    from capture.structure_objects import SEQUENCES, places

    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    base = folder / f"structure_objects_excel{suffix}.xlsx"  # the base as Excel saved it
    excel: dict[str, list[tuple[str, str]]] = {}
    for line in (folder / f"structure_objects{suffix}.tsv").read_text("utf-8").splitlines()[1:]:
        name, flag, rest = line.split("\t", 2)
        excel.setdefault(name, []).append((flag, rest))
    assert set(places(base)) == {rest for _, rest in excel["none"]}
    for name, steps in SEQUENCES.items():
        out = tmp_path / f"{name}.xlsx"
        edit_with_xlcraft(base, out, platform, steps)
        differ = set(places(out)) ^ {rest for flag, rest in excel[name] if not flag}
        assert len(differ) == OBJECTS_EXPECTED.get(name, 0), (name, sorted(differ))
        cells = set(changes(state(base, selection=False), state(out, selection=False)))
        assert cells == {rest for flag, rest in excel[name] if flag}, name


def _chart_rows(lines: list[str], numbering: dict[str, str] | None = None) -> list[str]:
    """Chart rows (``capture.chart_read``) without the part's name and digest, each series'
    ``uniqueId`` (new at every Excel save) left out; ``numbering`` renames sheet parts."""
    out = []
    for line in lines:
        if line.startswith("part\t"):
            continue
        _, owner, rest = line.split("\t", 2)
        if rest.startswith("sha256\t"):
            continue
        sheet, _, chart = owner.partition(":")
        rest = re.sub(r'uniqueId val="\{[0-9A-F-]+\}"', "uniqueId", rest)
        # an extension as ElementTree writes it, whose prefixes depend on the namespaces another
        # module registered in the same process: compared without them
        rest = re.sub(r"(</?)[\w.-]+:|\sxmlns:[\w.-]+=\"[^\"]*\"", r"\1", rest)
        out.append(f"{(numbering or {}).get(sheet, sheet)}:{chart}\t{rest}")
    return out


def _excel_numbering(path: Path) -> dict[str, str]:
    """A workbook's sheet parts, each as Excel numbers it on a save: by its place in its kind."""
    import xlio

    out, counts = {}, {"worksheet": 0, "chartsheet": 0}
    with xlio.open(path) as book:
        for sheet in book:
            if sheet.kind in counts:
                counts[sheet.kind] += 1
                folder = "worksheets" if sheet.kind == "worksheet" else "chartsheets"
                out[sheet.part.removeprefix("xl/")] = f"{folder}/sheet{counts[sheet.kind]}.xml"
    return out


# The charts Excel had drawn when their references were lost (on the sheet the base opens on, S;
# Other, shown once S is deleted), where Excel writes its drawn form: categories moved into c15
# extensions, values with one point. xlcraft writes the form of a chart not drawn (capture
# chart_undrawn), a listed difference (docs/differs.md). Sheet parts as Excel numbers them.
CHARTS_DRAWN = {
    "rows_delete_all": {"worksheets/sheet1.xml:Chart 1", "worksheets/sheet1.xml:Chart 2"},
    "delete_s": {"worksheets/sheet1.xml:Chart 1"},
}


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_chart_references_move_as_excel_moves_them(tmp_path, platform):
    from capture.chart_read import rows
    from capture.chart_structure import SEQUENCES, edit_with_xlcraft

    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    base = folder / f"chart_structure_excel{suffix}.xlsx"  # the base as Excel saved it
    excel: dict[str, list[str]] = {}
    for line in (folder / f"chart_structure{suffix}.tsv").read_text("utf-8").splitlines()[1:]:
        if not line.startswith("#"):
            case, rest = line.split("\t", 1)
            excel.setdefault(case, []).append(rest)

    def references(lines: list[str]) -> set[str]:
        return {r for r in lines if "\tf\t" in r or "sqref" in r}

    assert set(_chart_rows(rows(base))) == set(_chart_rows(excel["none"]))
    for name, steps in SEQUENCES.items():
        out = tmp_path / f"{name}.xlsx"
        codes = edit_with_xlcraft(base, out, platform, steps)
        assert set(codes) <= {"references.lost"}, (name, codes)
        assert ("references.lost" in codes) == (
            name in ("rows_delete_all", "columns_delete", "delete_s")
        ), name
        ours = references(_chart_rows(rows(out), _excel_numbering(out)))
        differ = ours ^ references(_chart_rows(excel[name]))
        assert {r.split("\t")[0] for r in differ} == CHARTS_DRAWN.get(name, set()), name


def _chart_replay(
    tmp_path: Path, platform: str, suite: str, cases: str = "SEQUENCES", recording: str = ""
) -> dict[str, tuple[set[str], set[str]]]:
    """Each case of a chart capture made by xlcraft on Excel's unedited save of its base: the
    rows Excel's save holds that xlcraft's does not, and the reverse.

    ``recording``: the recording's name, its base Excel's save named after it.
    """
    import importlib

    from capture.chart_read import rows

    module = importlib.import_module(f"capture.{suite}")
    from capture.chart_structure import edit_with_xlcraft

    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    base = folder / f"{recording.removesuffix('_mac') or suite}_excel{suffix}.xlsx"
    if not base.exists():  # a capture whose cases share another's base
        base = folder / f"{suite}_excel{suffix}.xlsx"
    excel: dict[str, list[str]] = {}
    named = f"{recording or suite}{suffix}" if not recording.endswith("_mac") else recording
    for line in (folder / f"{named}.tsv").read_text("utf-8").splitlines()[1:]:
        if not line.startswith("#"):
            case, rest = line.split("\t", 1)
            excel.setdefault(case, []).append(rest)
    assert set(_chart_rows(rows(base))) == set(_chart_rows(excel["none"]))
    out = {}
    for name, steps in getattr(module, cases).items():
        path = tmp_path / f"{suite}_{name}.xlsx"
        codes = edit_with_xlcraft(base, path, platform, steps)
        assert set(codes) <= {"references.lost"}, (name, codes)
        ours = set(_chart_rows(rows(path), _excel_numbering(path)))
        theirs = set(_chart_rows(excel[name]))
        out[name] = (theirs - ours, ours - theirs)
    return out


# Excel for Mac writes its drawn form for S's charts (here worksheets/sheet2.xml), though none is
# shown, for a reason neither the file nor the call gives (chart_undrawn_rule_mac.tsv), where
# xlcraft writes the other form on both platforms (docs/differs.md): how many rows differ, and in
# which charts.
_ON_S = "worksheets/sheet2.xml:Chart"
UNDRAWN_MAC = {
    "rows_delete_all": (25, {f"{_ON_S} 1", f"{_ON_S} 2", f"{_ON_S} 3"}),
    "columns_delete": (6, {f"{_ON_S} 1"}),
    "columns_delete_categories": (8, {f"{_ON_S} 1"}),
}


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_lost_chart_references_take_excels_form_for_a_chart_not_drawn(tmp_path, platform):
    for name, (excel_only, ours_only) in _chart_replay(tmp_path, platform, "chart_undrawn").items():
        differ = excel_only | ours_only
        count, charts = UNDRAWN_MAC.get(name, (0, set())) if platform == "mac" else (0, set())
        assert len(differ) == count, (name, sorted(differ))
        assert {r.split("\t")[0] for r in differ} == charts, name


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_a_lost_references_one_point_is_general_whatever_its_format(tmp_path, platform):
    """The values of B and D shown as 0.0%: a lost reference's one point is under General."""
    found = _chart_replay(
        tmp_path, platform, "chart_undrawn", "FORMATTED", "chart_undrawn_formatted"
    )
    for name, (excel_only, ours_only) in found.items():
        differ = excel_only | ours_only
        count, charts = UNDRAWN_MAC.get(name, (0, set())) if platform == "mac" else (0, set())
        assert len(differ) == count, (name, sorted(differ))
        assert {r.split("\t")[0] for r in differ} == charts, name


def test_excel_for_mac_draws_s_charts_whatever_sheet_is_edited(tmp_path):
    """Not the sheet the edit is made on, nor how the edit reaches the cells: S's charts take the
    drawn form when S's cells are deleted with a shift, Other's chart stays in the other form when a
    cell of Other is read first, and Other's own chart stays in it when Other's rows are deleted."""
    drawn = {f"{_ON_S} 1", f"{_ON_S} 2", f"{_ON_S} 3"}
    found = _chart_replay(
        tmp_path, "mac", "chart_undrawn", "RULE_SEQUENCES", "chart_undrawn_rule_mac"
    )
    charts = {name: {r.split("\t")[0] for r in a | b} for name, (a, b) in found.items()}
    assert charts == {"none": set(), "cells_up": drawn, "touch_other": drawn, "rows_other": set()}


# The stale base's two caches set to values their cells do not hold (capture chart_caches): Excel
# writes them again at any save; xlcraft only where an edit reaches them (docs/differs.md).
_STALE = {"worksheets/sheet2.xml:Chart 1\tser0", "worksheets/sheet2.xml:Chart 11\tser0"}
_REACHES = {  # the stale cache each case's edit reaches
    "set_value": "worksheets/sheet2.xml:Chart 1\tser0",
    "set_text": "worksheets/sheet2.xml:Chart 1\tser0",
    "clear_value": "worksheets/sheet2.xml:Chart 1\tser0",
    "number_format": "worksheets/sheet2.xml:Chart 1\tser0",
    "label": "worksheets/sheet2.xml:Chart 11\tser0",
}


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_chart_caches_are_written_as_excel_writes_them(tmp_path, platform):
    from capture.chart_caches import CASES, STALE, edit_with_xlcraft
    from capture.chart_read import rows

    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    base = folder / f"chart_stale_base{suffix}.xlsx"  # Excel's save, two caches made stale
    excel: dict[str, list[str]] = {}
    for line in (folder / f"chart_caches{suffix}.tsv").read_text("utf-8").splitlines()[1:]:
        if not line.startswith("#"):
            case, rest = line.split("\t", 1)
            excel.setdefault(case, []).append(rest)
    for name, steps in {**CASES, **STALE}.items():
        out = tmp_path / f"{name}.xlsx"
        edit_with_xlcraft(base, out, platform, steps)
        ours = set(_chart_rows(rows(out), _excel_numbering(out)))
        theirs = set(_chart_rows(excel[name]))
        differ = ours ^ theirs
        assert {"\t".join(r.split("\t")[:2]) for r in differ} == _STALE - {_REACHES.get(name)}, name
        assert all(r.split("\t")[3] in ("pts", "strCache", "numCache") for r in differ), name


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("suite", ["chart_shapes", "chart_cache_formats"])
def test_caches_of_rarer_shapes_are_written_as_excel_writes_them(tmp_path, suite, platform):
    """``chart_shapes``: mixed formats, names over several cells, categories over rows and columns
    at once; ``chart_cache_formats``: the formats of blank cells and of texts, hidden ones too."""
    from capture.chart_caches import edit_with_xlcraft
    from capture.chart_read import rows

    cases = importlib.import_module(f"capture.{suite}").CASES
    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    base = folder / f"{suite}_excel{suffix}.xlsx"  # Excel's save of the base
    excel: dict[str, list[str]] = {}
    for line in (folder / f"{suite}{suffix}.tsv").read_text("utf-8").splitlines()[1:]:
        if not line.startswith("#"):
            case, rest = line.split("\t", 1)
            excel.setdefault(case, []).append(rest)
    assert set(_chart_rows(rows(base))) == set(_chart_rows(excel["none"]))
    for name, steps in cases.items():
        out = tmp_path / f"{name}.xlsx"
        edit_with_xlcraft(base, out, platform, steps)
        ours = set(_chart_rows(rows(out), _excel_numbering(out)))
        assert ours == set(_chart_rows(excel[name])), (
            name,
            sorted(ours ^ set(_chart_rows(excel[name]))),
        )


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_pivot_charts_are_written_from_their_table_as_excel_writes_them(tmp_path, platform):
    """A refresh that grows, shrinks or reorders the table: references over the item rows and the
    grand total row, caches of the items alone, the name cached as Total (pivot_chart_refresh)."""
    from capture.chart_caches import edit_with_xlcraft
    from capture.chart_read import rows
    from capture.pivot_chart_refresh import CASES

    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    base = folder / f"pivot_chart_refresh_excel{suffix}.xlsx"  # Excel's save of the base
    excel: dict[str, list[str]] = {}
    for line in (folder / f"pivot_chart_refresh{suffix}.tsv").read_text("utf-8").splitlines()[1:]:
        if not line.startswith("#"):
            case, rest = line.split("\t", 1)
            excel.setdefault(case, []).append(rest)

    def compared(lines: list[str]) -> set[str]:
        return {r for r in _chart_rows(lines) if "\tpivotSource\t" not in r}

    def sources(lines: list[str]) -> set[str]:
        return {r for r in _chart_rows(lines) if "\tpivotSource\t" in r}

    assert len(sources(rows(base))) == 2
    references = set()
    for name, steps in CASES.items():
        out = tmp_path / f"{name}.xlsx"
        edit_with_xlcraft(base, out, platform, steps)
        ours = rows(out)
        assert compared(ours) == compared(excel[name]), (
            name,
            sorted(compared(ours) ^ compared(excel[name])),
        )
        # the file saved (``[grow.xlsx]P!PT``), refreshed or not, under the Mac run's own name
        saved_as = {r.replace(f"pcrefresh_{name}_mac.xlsx", f"{name}.xlsx")
                    for r in sources(excel[name])}  # fmt: skip
        assert sources(ours) == saved_as, name
        references.add(frozenset(r for r in compared(ours) if "\tcat\tstrRef\t" in r))
    assert len(references) == 3  # four items (none, rename), five, three: the cases differ


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_pivot_charts_of_more_table_shapes_are_written_as_excel_writes_them(tmp_path, platform):
    """A column field, two values, no grand total row (capture pivot_chart_shapes): a series a
    column item or a value, each name as Excel caches it, references over the item rows and the
    grand total row where there is one."""
    from capture.chart_caches import edit_with_xlcraft
    from capture.chart_read import rows
    from capture.pivot_chart_shapes import CASES

    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    base = folder / f"pivot_chart_shapes_excel{suffix}.xlsx"  # Excel's save of the base
    excel: dict[str, list[str]] = {}
    for line in (folder / f"pivot_chart_shapes{suffix}.tsv").read_text("utf-8").splitlines()[1:]:
        if not line.startswith("#"):
            case, rest = line.split("\t", 1)
            excel.setdefault(case, []).append(rest)

    def compared(lines: list[str]) -> set[str]:
        return {r for r in _chart_rows(lines) if "\tpivotSource\t" not in r}

    assert compared(rows(base)) == compared(excel["none"])
    for name, steps in CASES.items():
        out = tmp_path / f"{name}.xlsx"
        edit_with_xlcraft(base, out, platform, steps)
        ours = compared(rows(out))
        assert ours == compared(excel[name]), (name, sorted(ours ^ compared(excel[name])))
    assert compared(excel["grow"]) != compared(excel["none"])


def test_a_pivot_chart_with_fewer_series_than_its_table_gains_them(tmp_path):
    """The base's charts, written with one series each: Excel's save gives them a series a
    column item or a value (capture pivot_chart_shapes); xlcraft adds them after a refresh."""
    from capture.chart_read import rows

    import xlcraft

    base = CAPTURES / "pivot_chart_shapes_base.xlsx"
    out = tmp_path / "out.xlsx"
    with xlcraft.open(base, on_notice="ignore") as book:
        book["Data"].set("A2", "Central")
        book.refresh_pivots()
        book.save(out)
    ours = {r for r in _chart_rows(rows(out)) if "\tpivotSource\t" not in r}
    theirs = CAPTURES / "windows" / "pivot_chart_shapes.tsv"
    grow = [
        line.split("\t", 1)[1] for line in theirs.read_text("utf-8").splitlines()[1:]
        if line.startswith("grow\t")
    ]  # fmt: skip
    data = {r for r in _chart_rows(grow) if "\tpivotSource\t" not in r}
    kept = ("\tplotVisOnly\t", "\tdispBlanksAs\t", "\text\t")  # Excel's own save writes these
    assert {r for r in ours if not any(k in r for k in kept)} == {
        r for r in data if not any(k in r for k in kept)
    }


def test_the_windows_rename_box_drops_what_a_name_cannot_hold():
    """Documented departure: xlcraft refuses these names (the object model's and the Mac's box's
    outcome), where Windows' rename box drops the characters as they are typed."""
    changes = _ui_changes("windows")
    for case, kept in (("name_backslash", "ab"), ("name_star", "ab"), ("refusal_7", "quoted")):
        assert any(f"'{kept}'" in line for line in changes[case] if "sheets [" in line), case
    assert not _ui_changes("mac").get("name_backslash")
    import xlcraft

    with xlcraft.new() as book, pytest.raises(xlcraft.RefusedError):
        book.rename_sheet("Sheet1", "a\\b")


def _table_base(path):
    """The base of xlrecalc's structure_tables captures: a table Tb at B2:D8 on sheet S, numbers
    around it, and formulas reading it on S and T (its capture/structure_tables_probe.py)."""
    import openpyxl
    from openpyxl.worksheet.table import Table

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    t = wb.create_sheet("T")
    for c, name in enumerate(("C1", "C2", "C3"), 2):
        s.cell(2, c, name)
    for r in range(3, 9):
        for c in range(2, 5):
            s.cell(r, c, float(r * 10 + c))
    for r in range(1, 13):
        s.cell(r, 1, float(r))
        s.cell(r, 6, float(100 + r))
    s.add_table(Table(displayName="Tb", ref="B2:D8"))
    s["H4"] = '=C4+N("h4")'
    s["H5"] = '=SUM(B3:D8)+N("h5")'
    s["H6"] = '=SUM(C3:C8)+N("h6")'
    t["A1"] = '=S!C5+N("t1")'
    t["A2"] = '=SUM(S!B3:D8)+N("t2")'
    t["A3"] = '=SUM(Tb[C2])+N("t3")'
    t["A4"] = '=S!F5+N("t4")'
    t["A5"] = '=S!A5+N("t5")'
    wb.save(path)


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_cells_shifted_right_in_a_table_insert_table_columns(tmp_path, platform):
    """As Insert Table Columns to the Left on Excel for Windows, on both platforms (Excel for Mac
    inserts whole sheet columns there instead: the operation follows Windows)."""
    import xlio

    import xlcraft

    rows = [
        line.split("\t")
        for line in (CAPTURES / "windows/table_columns_left.tsv").read_text("utf-8").splitlines()
        if not line.startswith("#")
    ]
    made = [r for r in rows if r[0] == "columns_left"]
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    _table_base(base)
    with xlcraft.open(base, platform=platform, on_notice="ignore") as book:
        with pytest.raises(xlcraft.RefusedError) as e:
            book["S"].insert_cells("A4:C6", shift="right")  # partly outside: refused
        assert e.value.code == "cells.table"
        assert any(r[0] == "columns_left_partly" and r[4].startswith("refused") for r in rows)
        book["S"].insert_cells("C4:D6", shift="right")
        book.save(out)
    formulas, values = set(), set()
    with xlio.open(out) as book:
        for sheet in book.sheets:
            for f in sheet.formulas():
                formulas.add((sheet.name, f"{xlcraft._refs.address(f.row, f.column)}",
                              "|" + (f.formula.text or "")))  # fmt: skip
        s = book.sheet("S")
        (table,) = s.tables
        detail = f"ref={table.ref};columns={','.join(c.name for c in table.columns)}"
        formula_cells = {(f.row, f.column) for f in s.formulas()}
        for c in s.cells():  # the capture's values are of cells without a formula
            if c.value is not None and (c.row, c.column) not in formula_cells:
                kind = "s" if isinstance(c.value, str) else "n"
                text = c.value if kind == "s" else f"{c.value:g}"
                values.add((xlcraft._refs.address(c.row, c.column), f"{kind}:{text}"))
    assert formulas == {(r[2], r[3], r[4]) for r in made if r[1] == "formula"}
    assert values == {(r[3], r[4]) for r in made if r[1] == "value" and r[2] == "S"}
    (excel,) = [r[4] for r in made if r[1] == "table_detail"]
    assert detail == f"ref={excel.split(';')[0][4:]};columns={excel.rsplit('columns=', 1)[1]}"


def test_cells_shifted_right_at_a_tables_first_column_grow_it(tmp_path):
    """The table keeps its start and grows (xlrecalc's structure_table_commands)."""
    import xlio

    import xlcraft

    out = tmp_path / "out.xlsx"
    with xlcraft.open(CAPTURES / "windows/structure_more_base.xlsx") as book:
        book["Tab"].insert_cells("A3:A3", shift="right")
        book.save(out)
    with xlio.open(out) as book:
        (table,) = book.sheet("Tab").tables
    assert table.ref == "A1:C5"


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_notes_and_comments_are_added_as_excel_adds_them(tmp_path, platform):
    from capture.notes_accept import CASES, notes

    import xlcraft

    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    excel: dict[str, set[str]] = {}
    for line in (folder / f"notes_accept{suffix}.tsv").read_text("utf-8").splitlines()[1:]:
        name, rest = line.split("\t", 1)
        excel.setdefault(name, set()).add(rest)
    base = folder / f"notes_base{suffix}.xlsx"
    checked = 0
    for name, steps in CASES.items():
        if name not in excel:
            continue  # Windows only
        out = tmp_path / f"{name}.xlsx"
        with xlcraft.open(base, platform=platform, author="someone") as book:
            data = book["Data"]
            first, *more = steps
            kind, cell, text = first
            (data.set_note if kind == "note" else data.add_comment)(cell, text)
            for _, cell, text in more:  # a second note on a cell: its text replaced, Edit Note
                data.set_note(cell, text)
            book.save(out)
        if more:  # Excel's AddComment refuses a second note: the first's box and author stay
            ours = set(notes(out))
            assert {x for x in ours if x.startswith("box ")} == {
                x for x in excel.get(name, set()) if x.startswith("box ")
            } or "refused" in excel[name]
            assert f"note {more[-1][1]} {more[-1][2]}" in ours
            continue
        assert set(notes(out)) == excel[name], (name, sorted(set(notes(out)) ^ excel[name]))
        checked += 1
    assert checked >= 6


TABLE_CASES = {
    "plain": ("A1:C5", False),
    "odd_headers": ("E1:H4", False),
    "totals_keys": ("A1:C5", True),  # Windows: Ctrl+Shift+T
    "totals_script": ("A1:C5", True),  # the Mac: the list object's total
    "no_header": ("J2:K5", False),
    "no_header_full": ("M2:N5", False),
}


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_tables_are_made_as_excel_makes_them(tmp_path, platform):
    from capture.table_accept import tables

    import xlcraft

    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    excel: dict[str, set[str]] = {}
    for line in (folder / f"table_accept{suffix}.tsv").read_text("utf-8").splitlines()[1:]:
        name, rest = line.split("\t", 1)
        excel.setdefault(name, set()).add(rest)
    checked = 0
    for name, (ref, totals) in TABLE_CASES.items():
        if name not in excel:
            continue  # the other platform's route
        out = tmp_path / f"{name}.xlsx"
        with xlcraft.open(folder / f"table_base{suffix}.xlsx", platform=platform) as book:
            header = not name.startswith("no_header")
            assert book["Data"].add_table(ref, header=header, totals=totals) == "Table1"
            book.save(out)
        ours = set(tables(out))
        assert ours == excel[name], (name, sorted(ours ^ excel[name]))
        checked += 1
    assert checked == 5


def _edit_controls(book: Any, op: str, sheet: str, where: str) -> None:
    """One edit of xlrecalc's ``structure_controls`` capture, through xlcraft's public calls."""
    from xlcraft._refs import column_number

    lines = re.fullmatch(r"([A-Z]+|\d+):([A-Z]+|\d+)", where)
    if op == "rename":
        book.rename_sheet(sheet, where)
    elif op == "delete_sheet":
        book.delete_sheet(sheet)
    elif lines is None:
        book[sheet].insert_cells(where, shift="down" if op == "insert_down" else "right")
    else:
        first, last = lines.groups()
        if first.isdigit():
            count = int(last) - int(first) + 1
        else:
            count = column_number(last) - column_number(first) + 1
        name = {"insert_down": "insert_rows", "delete_up": "delete_rows"}.get(op)
        name = name or {"insert_right": "insert_columns", "delete_left": "delete_columns"}[op]
        if (name.endswith("rows")) != first.isdigit():
            raise AssertionError((op, where))
        getattr(book[sheet], name)(first, count)


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_ole_objects_and_controls_move_as_excel_moves_them(tmp_path, platform):
    from capture.structure_controls import EDITS, items, records

    import xlcraft

    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    base = folder / "structure_controls_base.xlsx"
    excel = records(folder / "structure_controls.tsv")
    assert set(items(base)) == excel["none"]
    for name, op, sheet, where in EDITS:
        out = tmp_path / f"{name}.xlsx"
        with xlcraft.open(base, platform=platform) as book:
            _edit_controls(book, op, sheet, where)
            book.save(out)
        assert sorted(set(items(out)) ^ excel[name]) == [], name


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_convert_to_range_as_excel_converts(tmp_path, platform):
    from capture.table_accept import tables

    import xlcraft

    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    name = "convert_keys" if platform == "windows" else "convert_script"
    excel = {
        line.split("\t", 1)[1]
        for line in (folder / f"table_accept{suffix}.tsv").read_text("utf-8").splitlines()[1:]
        if line.startswith(f"{name}\t")
    }
    out = tmp_path / f"{name}.xlsx"
    with xlcraft.open(folder / f"table_base{suffix}.xlsx", platform=platform) as book:
        assert book["Data"].add_table("A1:C5") == "Table1"
        book.convert_to_range("table1")
        book.save(out)
    ours = set(tables(out))
    assert ours == excel, sorted(ours ^ excel)


# The Mac's AppleScript gives a place in the workbook and an e-mail address on an empty cell texts
# of its own (a default address before the place, a file URL): its scripting, not Excel's rule
MAC_SCRIPT_ONLY = {"place_empty", "keys_empty", "keys_on_text"}


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_links_are_added_as_excels_object_model_adds_them(tmp_path, platform):
    from capture.link_accept import CASES, URL, VALUES, links

    import xlcraft

    excel: dict[str, dict[str, str]] = {}
    path = CAPTURES / (
        "windows/link_accept.tsv" if platform == "windows" else "link_accept_mac.tsv"
    )
    for line in path.read_text("utf-8").splitlines()[1:]:
        case, key, value = line.split("\t")
        excel.setdefault(case, {})[key] = value
    out = tmp_path / "links.xlsx"
    with xlcraft.new(platform=platform) as book:
        book.create_sheet("Sheet2", after="Sheet1", activate=False)
        sheet = book["Sheet1"]
        for cell, value in VALUES.items():
            sheet.set(cell, int(value) if value.isdigit() else value)
        for case, (cell, fields) in CASES.items():
            if case == "keys_on_text":  # the keys' route writes no display text there
                continue
            target = fields.get("address") or fields.get("keys") or "#" + fields["sub_address"]
            sheet.set_hyperlink(
                cell, target, text=fields.get("text_to_display"), tooltip=fields.get("screen_tip")
            )
        book.save(out)
    ours = links(out)
    for case in CASES:
        if case == "keys_on_text" or (platform == "mac" and case in MAC_SCRIPT_ONLY):
            continue
        got = {k: v for k, v in (line.split("\t", 1) for line in ours[case]) if k != "cell"}
        want = {k: v for k, v in excel[case].items() if k != "cell"}
        assert got == want, (case, got, want)
    assert URL.startswith("https://")


def _whole_rows(lines: list[str]) -> Counter[str]:
    """The rows of ``capture.pivot_whole`` without what each save numbers anew: part numbers,
    cache ids, relationship ids, digests, uniqueIds, and the file name ``pivotSource`` gives."""
    out: Counter[str] = Counter()
    for line in lines:
        if "\tsha256\t" in line or "\text\t" in line or line == "part\txl/calcChain.xml":
            continue  # the calculation chain is not rebuilt (CAPTURING.md, known deviations)
        line = re.sub(r"\[[^\]]*\]", "[]", line)  # pivotSource's file name
        line = re.sub(r"\t(pivotCache|slicerCache|timelineCache)\t\S+$", r"\t\1", line)
        line = re.sub(r"\tcache=\d+$", "", line)
        line = re.sub(r"(xl/[\w/]*?|worksheets/sheet|charts/chart)\d+", r"\1N", line)
        line = re.sub(r"'(P\d)'!", r"\1!", line)  # Excel quotes these sheets' names on its save
        out[line] += 1
    return out


# What xlcraft writes otherwise than Excel, per case: these charts hold no caches, where Excel
# writes one of two forms by the sheet the workbook opened on, and xlcraft keeps every chart's
# references (xlio's capture pivot_chart_unlink).
_WHOLE_OTHERWISE = {"rows_p1": {"worksheets/sheetN.xml:Chart 2"}}


def _with_charts_of(source: Path, saved: Path, target: Path, table: str) -> Path:
    """``saved``, ``table``'s charts reading what ``source``'s read: those Excel started from.

    ``pivot_whole``'s base has charts without caches, which decides the form Excel gives them;
    Excel's save of it has caches.
    """
    import xlio

    def charts(path: Path) -> dict[tuple[str, str], Any]:
        with xlio.open(path) as book:
            return {(s.name, c.frame.name): c for s in book.sheets for c in s.charts}  # type: ignore[union-attr]

    given = charts(source)
    with xlio.edit.open(saved) as package:
        for key, chart in charts(saved).items():
            if not (chart.pivot_source or "").endswith(f"!{table}"):
                continue
            edited = package.chart(chart.part)
            for old, new in zip(chart.series, given[key].series, strict=True):
                for field in ("tx", "cat", "val"):
                    was, to = getattr(old, field), getattr(new, field)
                    assert to.cache is None
                    edited.set_data(was.where, to.type, reference=to.reference, text=to.text)
        package.save(target)
    return target


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_a_deletion_taking_a_whole_pivot_table_is_made_as_excel_makes_it(tmp_path, platform):
    """Rows, columns, the sheet, Clear All and a paste over a whole table (capture pivot_whole):
    the table and its cache go where nothing else reads it, its sheet takes its slicer, a
    GETPIVOTDATA reads #REF!, and its pivot chart stays as a plain chart."""
    from capture.chart_read import rows
    from capture.pivot_whole import CASES, pivot_rows

    import xlcraft

    tsv = CAPTURES / ("windows/pivot_whole.tsv" if platform == "windows" else "pivot_whole_mac.tsv")
    excel: dict[str, list[str]] = {}
    for line in tsv.read_text("utf-8").splitlines()[1:]:
        if not line.startswith("#"):
            case, rest = line.split("\t", 1)
            excel.setdefault(case, []).append(rest)
    base = CAPTURES / (
        "windows/pivot_whole_excel.xlsx" if platform == "windows" else "pivot_whole_excel_mac.xlsx"
    )  # Excel's save of the base
    assert _whole_rows(pivot_rows(base) + rows(base)) == _whole_rows(excel["none"])
    compared = 0
    for name, steps in CASES.items():
        if name == "none" or excel[name] == ["not saved"]:
            continue
        out = tmp_path / f"{name}.xlsx"
        started = _with_charts_of(
            CAPTURES / "pivot_whole_base.xlsx", base, tmp_path / "started.xlsx",
            f"PT{name[-1]}",
        )  # fmt: skip
        with xlcraft.open(started, platform=platform, on_notice="ignore") as book:  # type: ignore[arg-type]
            for step in steps:
                if step["op"] == "delete_sheet":
                    book.delete_sheet(step["sheet"])
                    continue
                sheet, ref = step["range"].split("!")
                if step["op"] == "delete" and ref[0].isdigit():
                    first, last = (int(n) for n in ref.split(":"))
                    book[sheet].delete_rows(first, last - first + 1)
                elif step["op"] == "delete":
                    first, last = ref.split(":")
                    book[sheet].delete_columns(first, ord(last) - ord(first) + 1)
                elif step["op"] == "clear":
                    book[sheet].clear(ref, step["what"])
                else:
                    book[sheet].copy_range(ref, step["destination"])
            book.save(out)
        ours, theirs = _whole_rows(pivot_rows(out) + rows(out)), _whole_rows(excel[name])
        differ = {f"+{k}" for k in ours - theirs} | {f"-{k}" for k in theirs - ours}
        charts = {r[1:].split("\t")[1] for r in differ if r[1:].startswith("xl/charts/")}
        assert charts == _WHOLE_OTHERWISE.get(name, set()), (name, sorted(differ))
        assert all(r[1:].startswith("xl/charts/") for r in differ), (name, sorted(differ))
        compared += 1
    assert compared == 6  # sheet_p1 stopped Excel on both platforms: not saved


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("field", ["region", "kind"])
def test_a_sheet_whose_slicer_filters_another_sheets_table_is_deleted_as_excel_does(
    tmp_path, platform, field
):
    """Capture pivot_slicer_sheet (the ribbon, the Edit menu): the sheet takes its slicer and the
    slicer's cache; the other table keeps the items hidden on its rows' field, and shows every
    record again where the field is on no axis; the pivot cache stays."""
    from capture.pivot_slicer_sheet import rows

    import xlcraft

    tsv = CAPTURES / (
        "windows/pivot_slicer_sheet.tsv" if platform == "windows" else "pivot_slicer_sheet_mac.tsv"
    )
    excel = [
        line.split("\t", 1)[1] for line in tsv.read_text("utf-8").splitlines()[1:]
        if line.startswith(f"menu_{field}\t")
    ]  # fmt: skip
    base = CAPTURES / "windows" / f"pivot_slicer_sheet_built_{field}.xlsx"
    out = tmp_path / "out.xlsx"
    with xlcraft.open(base, platform=platform, on_notice="ignore") as book:  # type: ignore[arg-type]
        book.delete_sheet("P1")
        book.save(out)
    ours = rows(out)
    assert ours, field
    assert _whole_rows(ours) == _whole_rows(excel)


@pytest.mark.parametrize("suite", ["chart_data_rule", "chart_data_rule_more"])
@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_charts_are_inserted_with_insert_charts_data_rule(tmp_path, platform, suite):
    """Capture chart_data_rule: each range's series, names, categories or x values and caches,
    the title and the legend, as Insert > Chart makes them (the chart's place aside: Excel puts
    it in the window, which no call names)."""
    from capture.chart_data_rule import BASE, KINDS, MORE, cases
    from capture.chart_read import rows

    import xlcraft

    folder, suffix = (CAPTURES / "windows", "") if platform == "windows" else (CAPTURES, "_mac")
    excel: dict[str, list[str]] = {}
    for line in (folder / f"{suite}{suffix}.tsv").read_text("utf-8").splitlines()[1:]:
        if not line.startswith("#"):
            case, rest = line.split("\t", 1)
            excel.setdefault(case, []).append(rest)

    def series(lines: list[str]) -> set[str]:
        out = set()
        for r in _chart_rows(lines):
            _, rest = r.split("\t", 1)
            if not rest.startswith(("ser", "plotVisOnly", "dispBlanksAs")) or "\text\t" in r:
                continue
            out.add(rest)
        return out

    made = 0
    kinds = KINDS if suite == "chart_data_rule" else MORE
    for case, (cells, kind) in cases(kinds).items():
        out = tmp_path / f"{case}.xlsx"
        with xlcraft.open(CAPTURES / BASE, platform=platform) as book:  # type: ignore[arg-type]
            if kind == "pie" and any(r.startswith("ser1\t") for r in series(excel[case])):
                # each further series colored by point, which xlcraft does not write yet
                # (capture chart_kinds_insert's doughnuts): refused
                with pytest.raises(xlcraft.UnsupportedError, match="further series"):
                    book["Data"].add_chart("K2", kind, cells)
                made += 1
                continue
            book["Data"].add_chart("K2", kind, cells)
            book.save(out)
            (view,) = book.charts
        assert series(rows(out)) == series(excel[case]), (
            case, sorted(series(rows(out)) ^ series(excel[case]))
        )  # fmt: skip
        assert view.title == "auto"
        # a pie's legend lists its points: there with one series too (chart_data_rule_more)
        assert view.legend == ("bottom" if len(view.series) > 1 or kind == "pie" else None)
        made += 1
    assert made == (26 if suite == "chart_data_rule" else 39)


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_charts_xlcraft_inserts_open_in_excel_as_written(platform):
    """Capture chart_open: Excel opens the workbook without a repair (Windows refuses one) and
    saves its nine charts' series, names and caches as xlcraft wrote them. The base was written
    for Windows: Excel for Mac's save writes its own short date (m/d/yy) into the date caches."""
    from capture.chart_read import rows

    tsv = CAPTURES / ("windows/chart_open.tsv" if platform == "windows" else "chart_open_mac.tsv")
    saved = [line.split("\t", 1)[1] for line in tsv.read_text("utf-8").splitlines()[1:]
             if line.startswith("saved\t")]  # fmt: skip
    assert saved != ["not saved"]
    ours = set(_chart_rows(rows(CAPTURES / "chart_open_base.xlsx")))
    theirs = set(_chart_rows(saved))
    if platform == "mac":
        theirs = {r.replace("formatCode=m/d/yy\t", "formatCode=m/d/yyyy\t") for r in theirs}
    # the base as Excel opened it gives the title's reference as typed: Excel stores it absolute,
    # as add_chart writes it
    theirs = {r.replace("\ttitle0\ttx\tstrRef\tf\tData!$A$1", "\ttitle0\ttx\tstrRef\tf\tData!A1")
              for r in theirs}  # fmt: skip
    assert ours == theirs, sorted(ours ^ theirs)
    assert len({r.split("\t")[0] for r in ours}) == 9


def test_a_mac_recording_names_its_excel_above_the_columns(tmp_path, monkeypatch):
    """What a run notes as it starts is in the recording's first line; results from before that
    note give the header and the order the committed recordings have."""
    from capture import excel

    columns, rows = "case\tkind", ["none\tpart"]
    old = excel.mac_head("chart_open.py mac", tmp_path, "chart_open", ", on a base")
    assert old == "# capture/chart_open.py mac; Excel for Mac, on a base"
    assert excel.headed(columns, [old, *rows]) == f"{columns}\n{old}\nnone\tpart\n"

    monkeypatch.setattr(excel, "BUILD", tmp_path)
    monkeypatch.delenv("XLCRAFT_EXCEL_EDITION", raising=False)
    with pytest.raises(SystemExit, match="XLCRAFT_EXCEL_EDITION"):
        excel.note_run("chart_open")
    noted = {"excel": "16.115 (16.115.1)", "edition": "Microsoft 365", "channel": "Current",
             "locale": "en_US", "date": "2026-12-17"}  # fmt: skip
    (tmp_path / "chart_open_mac_run.json").write_text(json.dumps(noted))
    new = excel.mac_head("chart_open.py mac", tmp_path, "chart_open")
    assert new == (
        "# capture/chart_open.py mac; Excel for Mac 16.115 (16.115.1), Microsoft 365, update "
        "channel Current, en_US; 2026-12-17"
    )
    assert excel.headed(columns, [new, *rows]) == f"{new}\n{columns}\nnone\tpart\n"
