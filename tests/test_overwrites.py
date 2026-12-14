"""Edits over arrays, spills, pivot tables, tables' headers and filled cells, as in Excel."""

from __future__ import annotations

import io
import re
from collections.abc import Iterator
from functools import partial
from pathlib import Path
from typing import Any

import pytest
from capture.overwrites import BASE, CASES, HEADERS, changes, seen

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
RECORDINGS = {
    "windows": (
        CAPTURES / "windows" / "overwrites.tsv", CAPTURES / "windows" / "overwrites_2.tsv",
    ),
    "mac": (CAPTURES / "overwrites_mac.tsv", CAPTURES / "overwrites_2_mac.tsv"),
}  # fmt: skip
MADE = {**CASES, **HEADERS}
Act = tuple[str, ...]

# Cases xlcraft makes otherwise, on purpose or for now: the error's code, and why.
OTHERWISE: dict[str, str | None] = {
    **dict.fromkeys(
        ("pivot_value_item", "pivot_value_caption", "pivot_value_header", "pivot_value_total",
         "pivot_value_filter_label", "pivot_type_item", "pivot_value_filter",
         "pivot_type_other_item"),
        "range.pivot_table",  # a label or a choice typed over: change_pivot_field and the others
    ),
    **dict.fromkeys(
        ("pivot_delete_whole", "pivot_delete_larger", "pivot_contents_whole",
         "pivot_contents_larger", "pivot_all_whole", "pivot_all_larger", "pivot_copy_whole",
         "pivot_cut_whole"),
        "range.pivot_table",  # the table goes: delete_pivot_table
    ),
    "name_date": None,  # the text given stays a text: the job's assignment makes it a date
    # beside formulas that show numbers Excel numbers an empty header from 3 (known deviation)
    "header_table": None,
    "header_table_yes": None,
    # Excel asks, and the person says no
    **dict.fromkeys(("header_table_keys", "header_spill"), None),
    "spill_table": "range.spill",  # #SPILL! in Excel; not computed yet
    "spill_merge_inside": "range.spill",
    "spill_merge_whole": "range.spill",
    "array_again_inside": "range.legacy_array",  # the selection's whole array, on the Mac
    "array_link": "range.legacy_array",  # Excel makes the link, and drops the text given
}  # fmt: skip
NOT_MADE = {"fill_down", "replace", "ribbon", "drag", "delete_lines", "delete_sheet", "condition",
            "validation", "format", "table_bare", "comment"}  # fmt: skip


def recorded(platform: str) -> dict[str, list[str]]:
    """What each case changed."""
    out: dict[str, list[str]] = {}
    for path in RECORDINGS[platform]:
        for line in path.read_text(encoding="utf-8").splitlines()[1:]:
            case, k, said = line.split("\t", 2)
            changed = out.setdefault(case, [])
            if not k and said != "not saved":  # a refusal ends the case on Windows
                changed.append(said)
    return out


def make(book: xlcraft.Workbook, act: Act) -> None:
    kind, ref, *rest = act
    name, _, cells = ref.partition("!")
    sheet, first = book[name], cells.partition(":")[0]
    if kind == "value" and rest[0].startswith("="):
        sheet.set_formula(first, rest[0])
    elif kind == "value":
        text = rest[0]
        sheet.set(first, None if not text else float(text) if text.isdigit() else text)
    elif kind == "type":
        sheet.enter(first, rest[0])
    elif kind == "delete_key":
        sheet.clear(cells)
    elif kind == "clear":
        sheet.clear(cells, rest[0])  # type: ignore[arg-type]
    elif kind == "paste":
        sheet.write_text(first, rest[0])
    elif kind == "copy":
        sheet.copy_range(cells, rest[0])
    elif kind in ("cut", "cut_keys"):
        sheet.move_range(cells, rest[0], replace=True)
    elif kind == "array":
        sheet.set_array_formula(cells, rest[0])
    elif kind == "merge":
        sheet.merge_cells(cells, discard=True)
    elif kind in ("table", "table_yes", "table_keys"):
        sheet.add_table(cells)
    elif kind == "link":
        sheet.set_hyperlink(cells, "https://example.com/", text="shown")
    elif kind == "note":
        sheet.set_note(cells, "a note")
    else:
        raise AssertionError(kind)


def test_a_header_cell_names_its_column(tmp_path: Path) -> None:
    with xlcraft.open(BASE) as book:
        way = book["Way"]
        way.set_values("D20", [["Qty", "Key"]])  # two names traded
        assert way.formula("G20") == "=SUM(T[Key])"
        way.set_formula("E20", '="Am"&"ount"')  # Excel's 0 (capture overwrites_2)
        assert (way.formula("E20"), way.value("E20")) == (None, "0")
        way.set("E20", "Amount")
        assert [n.code for n in book.notices] == ["table.header_formula"]
        way.set("D20", None)
        book.save(tmp_path / "out.xlsx")
    with xlcraft.open(tmp_path / "out.xlsx") as book:
        assert book["Way"].values("D20:E20") == [["Column1", "Amount"]]
        assert book["Way"].formula("G20") == "=SUM(T[Amount])"


def test_cells_pasted_onto_a_table_keep_it(tmp_path: Path) -> None:
    got: list[xlcraft.Notice] = []
    with xlcraft.open(BASE, on_notice=got.append) as book:
        way = book["Way"]
        book["Heads"].copy_range("B1", "Way!E20")  # a formula's text names the column
        assert (way.formula("E20"), way.value("E20")) == (None, "Amount")
        assert [n.code for n in got] == ["table.header_formula"]
        assert "the text it showed" in got[0].message
        way.copy_range("A11:B12", "D21")  # the body takes the values
        assert way.formula("G20") == "=SUM(T[Amount])"
        assert way.value("G20") == 6
        book.save(tmp_path / "out.xlsx")
    with xlcraft.open(tmp_path / "out.xlsx") as book:
        assert book["Way"].values("D20:E22") == [["Key", "Amount"], [1, 2], [3, 4]]


@pytest.mark.parametrize(
    ("kind", "source", "to"),
    [("copy", "A10:B10", "E20"), ("copy", "A11", "D23"), ("move", "A1:B2", "E22"),
     ("copy", "A10:B11", "C19")],
)  # fmt: skip
def test_cells_pasted_past_a_table_are_not_made(kind: str, source: str, to: str) -> None:
    # the column after it or the row below, which Excel may grow it over: not captured
    with xlcraft.open(BASE) as book:
        way = book["Way"]
        paste = way.copy_range if kind == "copy" else partial(way.move_range, replace=True)
        with pytest.raises(xlcraft.UnsupportedError) as e:
            paste(source, to)
        assert e.value.code == "copy.table_growth"
        assert seen(BASE.read_bytes()) == seen(_bytes(book))


def test_cells_pasted_onto_a_totals_row_are_not_made() -> None:
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [["a", "b"], [1, 2], [3, 4]])
        sheet.add_table("A1:B3", name="T", totals=True)
        sheet.set("D1", 5)
        sheet.copy_range("D1", "A2")  # the body
        with pytest.raises(xlcraft.UnsupportedError) as e:
            sheet.copy_range("D1", "A4")  # its totals row: not captured
        assert e.value.code == "copy.table_growth"
        assert sheet.value("A2") == 5


def test_a_refusal_changes_nothing() -> None:
    with xlcraft.open(BASE) as book:
        data, way = book["Data"], book["Way"]
        for edit in (
            lambda: data.set_values("E1", [[1], [2]]),
            lambda: data.write_text("D3", "1\t2"),
            lambda: data.clear("A1:E3"),
            lambda: way.move_range("A1:B2", "D1"),
            lambda: book["Pivot"].set_values("A1", [[1] * 4] * 4),
        ):
            with pytest.raises(xlcraft.RefusedError):
                edit()
        assert seen(BASE.read_bytes()) == seen(_bytes(book))


def _bytes(book: xlcraft.Workbook) -> bytes:
    buffer = io.BytesIO()
    book._write_to(buffer)
    return buffer.getvalue()


@pytest.mark.parametrize("to", ["B3", "B1", "A2", "C2"])
def test_a_block_moved_over_itself(to: str) -> None:
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set_values("B2", [[1, 2], [3, 4]])
        sheet.move_range("B2:C3", to)  # its own cells are no obstacle
        row, column = int(to[1]), "ABC".index(to[0])
        assert sheet.values(f"{to}:{'BCD'[column]}{row + 1}") == [[1, 2], [3, 4]]
        assert sum(v is not None for line in sheet.values("A1:E5") for v in line) == 4
    with xlcraft.open(BASE) as book:
        with pytest.raises(xlcraft.RefusedError) as refused:
            book["Over"].move_range("B2:C3", to)  # the cells beside it are
        assert refused.value.code == "move.replaces_cells"
        assert len(refused.value.cells) == 2


def test_formats_alone_are_no_obstacle() -> None:
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set("A1", 1)
        sheet.format("C1", fill="#FFFF00")
        sheet.set_note("C1", "a note")
        sheet.move_range("A1", "C1")
        assert sheet.value("C1") == 1


def lines(found: list[str]) -> set[str]:
    """Without what the two files write differently and means the same: a formula's sharing."""
    # the job names a table it makes, the dialog does not
    found = [re.sub(r"^([+-] table) (?:Made|Table1) ", r"\1 T1 ", x) for x in found]
    return {x for x in found if " formula " not in x or 't="array"' in x}


def cases(platform: str) -> Iterator[str]:
    for case in recorded(platform):
        if case in MADE and not any(a[0] in NOT_MADE for a in MADE[case]):
            yield case


@pytest.mark.parametrize(
    ("platform", "case"),
    [(p, c) for p in RECORDINGS for c in cases(p)],
)
def test_as_excel(tmp_path: Path, platform: str, case: str) -> None:
    theirs = recorded(platform)[case]
    out = tmp_path / "out.xlsx"
    refused = None
    with xlcraft.open(BASE, platform=platform, on_notice="ignore") as book:  # type: ignore[arg-type]
        try:
            for act in MADE[case]:
                make(book, act)
        except xlcraft.EditError as exc:
            refused = exc.code
        book.save(out)
    ours = lines(changes(seen(BASE.read_bytes()), seen(out.read_bytes())))
    if case in OTHERWISE:
        assert refused == OTHERWISE[case]
        return
    assert ours == lines(theirs), refused
    quiet = re.match("spill|.*_(formats|note)", case)  # made, and nothing shows it
    assert (refused is not None) == (not ours and not quiet), refused


@pytest.mark.parametrize("order", ["down_then_over", "over_then_down"])
def test_each_report_filter_is_the_tables(order: str) -> None:
    with xlcraft.new() as book:
        book["Sheet1"].set_values("A1", [["A", "B", "C", "D", "N"], [1, 2, 3, 4, 5]])
        sheet = book.create_sheet("P")
        sheet.add_pivot_table(
            "Sheet1!A1:E2", "B6", rows=["A"], pages=["B", "C", "D"], values=[("N", "sum")],
            pages_per_line=2, pages_order=order,  # type: ignore[arg-type]
        )  # fmt: skip
        for r, row in enumerate(sheet.values("A1:H10"), 1):
            for c, value in enumerate(row):
                at = f"{'ABCDEFGH'[c]}{r}"
                if value is not None:
                    with pytest.raises(xlcraft.RefusedError, match="pivot table"):
                        sheet.set(at, "x")
        free = [c for c in ("D2", "B1", "A6", "D6") if sheet.value(c) is None]
        assert free
        for at in free:
            sheet.set(at, "x")


def test_a_whole_sheet_asked_for_takes_its_pivot_tables() -> None:
    with xlcraft.open(BASE) as book:
        with pytest.raises(xlcraft.RefusedError):
            book["Pivot"].clear("A1:G12", "all")  # cells named, not the table
        book["Pivot"].clear("A:XFD", "all")
        assert [t.name for t in book.pivot_tables] == []
        assert [n.code for n in book.notices] == ["pivot.lost"]
    with xlcraft.open(BASE) as book:
        book["Pivot"].clear("A:XFD")  # the contents of the whole sheet: everything on it too
        assert book.pivot_tables == ()
    with xlcraft.open(BASE) as book:
        with pytest.raises(xlcraft.UnsupportedError):
            book.delete_sheet("Pivot")  # delete_pivot_table first (docs/differs.md)
        book["Pivot"].delete_pivot_table("PT")
        book.delete_sheet("Pivot")
    with xlcraft.open(BASE) as book:
        book.write_dataframe(_frame(), "Pivot", if_sheet_exists="replace", index=False)
        assert book.pivot_tables == ()
        assert book["Pivot"].values("A1:B2") == [["a", "b"], [1.0, 2.0]]


def _frame() -> Any:
    pandas = pytest.importorskip("pandas")
    return pandas.DataFrame({"a": [1], "b": [2]})
