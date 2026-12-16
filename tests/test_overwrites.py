"""Edits over arrays, spills, pivot tables, tables' headers and filled cells, as in Excel."""

from __future__ import annotations

import io
import re
from collections.abc import Iterator
from functools import partial
from pathlib import Path
from typing import Any

import pytest
import xlrecalc
from capture.overwrites import (
    BARE,
    BASE,
    CASES,
    EMPTIES,
    HEADERS,
    LABELS,
    NAMING,
    OUT,
    changes,
    seen,
)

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
        ("pivot_delete_whole", "pivot_delete_larger", "pivot_contents_whole",
         "pivot_contents_larger", "pivot_all_whole", "pivot_all_larger", "pivot_copy_whole",
         "pivot_cut_whole"),
        "range.pivot_table",  # the table goes: delete_pivot_table
    ),
    "name_date": None,  # the text given stays a text: the job's assignment makes it a date
    # Excel asks, and the person says no
    **dict.fromkeys(("header_table_keys", "header_spill"), None),
    "array_again_inside": "range.legacy_array",  # the selection's whole array, on the Mac
    "array_link": "range.legacy_array",  # Excel makes the link, and drops the text given
}  # fmt: skip
NOT_MADE = {"fill_down", "replace", "ribbon", "drag", "delete_lines", "delete_sheet", "condition",
            "validation", "format", "table_bare", "comment"}  # fmt: skip


def recorded(platform: str, paths: tuple[Path, ...] | None = None) -> dict[str, list[str]]:
    """What each case changed."""
    out: dict[str, list[str]] = {}
    for path in RECORDINGS[platform] if paths is None else paths:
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
    if (platform, case) == ("mac", "spill_table"):
        pytest.skip("the Mac's Create Table dialog guesses no header row: add_table(header=False)")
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


LABEL_RECORDINGS = {
    "windows": CAPTURES / "windows" / "overwrites_6.tsv", "mac": CAPTURES / "overwrites_6_mac.tsv",
}  # fmt: skip
LABELS_OTHERWISE: dict[str, str] = {}


@pytest.mark.parametrize(("platform", "case"), [(p, c) for p in LABEL_RECORDINGS for c in LABELS])
def test_labels_as_excel(tmp_path: Path, platform: str, case: str) -> None:
    theirs = recorded(platform, (LABEL_RECORDINGS[platform],))[case]
    out = tmp_path / "out.xlsx"
    refused, got = None, []
    with xlcraft.open(BASE, platform=platform, on_notice=got.append) as book:  # type: ignore[arg-type]
        try:
            for act in LABELS[case]:
                make(book, act)
        except xlcraft.EditError as exc:
            refused = exc.code
        book.save(out)
    ours = lines(changes(seen(BASE.read_bytes(), fields=True), seen(out.read_bytes(), fields=True)))
    if case in LABELS_OTHERWISE:
        assert (refused, ours) == (LABELS_OTHERWISE[case], set())
        return
    assert ours == lines(theirs), refused
    assert (refused is not None) == (not ours), refused
    moved = case.startswith(("label_dup_item_case", "label_dup_column_item"))
    field = case == "label_dup_filter_field"
    assert [n.code for n in got] == (
        ["pivot.item_moved"] if moved else ["pivot.field_moved"] if field else []
    )


@pytest.mark.parametrize(
    "edit",
    [
        lambda w: w.set_values("D20", [["x" * 256, "y"]]),
        lambda w: w.enter_values("E20", [["x" * 256]]),
        lambda w: w.write_text("D20", "x" * 256),
        lambda w: w.copy_range("H1", "D20"),
        lambda w: w.copy_range("H1", "D20:E20"),
        lambda w: w.move_range("H1", "E20", replace=True),
    ],
)
def test_a_long_header_text_is_refused(edit: Any) -> None:
    with xlcraft.open(BASE) as book:
        way = book["Way"]
        way.set("H1", "x" * 256)
        before = _bytes(book)
        with pytest.raises(xlcraft.RefusedError) as e:
            edit(way)
        assert e.value.code == "table.column_long"
        assert seen(before) == seen(_bytes(book))
        way.set("D20", "x" * 255)  # Excel's most
        assert way.value("D20") == "x" * 255


def test_captions_of_a_pivot_table(tmp_path: Path) -> None:
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [["R", "N"], ["x", 1], ["y", 2]])
        sheet.add_pivot_table(
            "Sheet1!A1:B3", "D3", rows=["R"], values=[("N", "sum")],
            row_header_caption="Rs", grand_total_caption="All",
        )  # fmt: skip
        sheet.add_pivot_table(
            "Sheet1!A1:B3", "H3", columns=["R"], values=[("N", "sum")],
            column_header_caption="Kinds",
        )  # fmt: skip
        assert sheet.value("I3") == "Kinds"
        assert book.pivot_tables[1].column_header_caption == "Kinds"
        assert [sheet.value("D3"), sheet.value("D6")] == ["Rs", "All"]
        view = book.pivot_tables[0]
        assert (view.row_header_caption, view.grand_total_caption) == ("Rs", "All")
        sheet.change_pivot_table(view.name, row_header_caption=None)
        assert sheet.value("D3") == "Row Labels"
        with pytest.raises(TypeError):
            sheet.change_pivot_table(view.name, grand_total_caption=5)  # type: ignore[arg-type]
        with pytest.raises(TypeError):
            sheet.add_pivot_table(
                "Sheet1!A1:B3", "H3", rows=["R"], values=[("N", "sum")],
                grand_total_caption=5,  # type: ignore[arg-type]
            )  # fmt: skip
        assert len(book.pivot_tables) == 2  # nothing made


def test_labels_by_every_route() -> None:
    with xlcraft.open(BASE, on_notice="ignore") as book:
        pivot = book["Pivot"]
        pivot.enter("B6", "Orient")
        pivot.write_text("B7", "Upper")
        pivot.set_values("B8", [["Lower"]])
        pivot.enter_values("B5", [["Regions"]])
        assert pivot.values("B5:B8") == [["Regions"], ["Orient"], ["Upper"], ["Lower"]]
        pivot.set("C2", 2026)
        assert pivot.value("C2") == 2026
        with pytest.raises(xlcraft.RefusedError):
            pivot.set_values("B6", [["a"], ["b"]])  # two labels at once: not captured
        with pytest.raises(xlcraft.RefusedError):
            pivot.set("C6", 5)  # a value: Excel refuses it
        _bytes(book)  # written whole


NAMED = {"3": EMPTIES, "7": NAMING, "8": OUT}
# the Mac's Create Table dialog takes a first row of numbers, or of texts and empties, as data
GUESSED = {("mac", "empty_mixed"), ("mac", "empty_number"), ("mac", "count_number_dup")}
# Excel cuts a column's name and its header cell to 255 characters: refused (docs/differs.md)
CUT = {"long_256", "long_300", "long_header_value", "long_header_type"}


@pytest.mark.parametrize(
    ("platform", "job", "case"),
    [(p, j, c) for p in ("windows", "mac") for j, cases in NAMED.items() for c in cases],
)
def test_headers_named_as_excel(tmp_path: Path, platform: str, job: str, case: str) -> None:
    if (platform, case) in GUESSED:
        pytest.skip("the Mac's dialog guesses no header row: add_table(header=False) is that")
    name = f"overwrites_{job}" + ("_mac" if platform == "mac" else "")
    path = CAPTURES / ("windows" if platform == "windows" else "") / f"{name}.tsv"
    theirs = recorded(platform, (path,))[case]
    out = tmp_path / "out.xlsx"
    refused = None
    with xlcraft.open(BASE, platform=platform, on_notice="ignore") as book:  # type: ignore[arg-type]
        try:
            for act in NAMED[job][case]:
                make(book, act)
        except xlcraft.EditError as exc:
            refused = exc.code
        book.save(out)
    ours = lines(changes(seen(BASE.read_bytes()), seen(out.read_bytes())))
    if case in CUT:
        assert refused == "table.column_long"
        assert not [x for x in ours if " table " in x or "D20" in x]  # no table made or changed
        return
    assert ours == lines(theirs), refused


BARE_RECORDINGS = {
    "windows": CAPTURES / "windows" / "overwrites_9.tsv", "mac": CAPTURES / "overwrites_9_mac.tsv",
}  # fmt: skip


@pytest.mark.parametrize(("platform", "case"), [(p, c) for p in BARE_RECORDINGS for c in BARE])
def test_tables_without_headers_over_a_spill(tmp_path: Path, platform: str, case: str) -> None:
    theirs = recorded(platform, (BARE_RECORDINGS[platform],)).get(case)
    if theirs is None:
        pytest.skip("not made on this platform")
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE, platform=platform, on_notice="ignore") as book:  # type: ignore[arg-type]
        book["Data"].add_table(BARE[case][0][1].partition("!")[2], header=False)
        book.save(out)
    ours = lines(changes(seen(BASE.read_bytes()), seen(out.read_bytes())))
    # the object model's table is named as the job names it, the dialog's Table1: as T1 both
    assert ours == lines(theirs)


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


def test_a_merge_covering_a_spilling_formula_elsewhere() -> None:
    with xlcraft.open(BASE, on_notice="ignore") as book:
        data = book["Data"]
        data.merge_cells("K2:L4", discard=True)  # the formula moves to K2 (xlio's spill_merge)
        assert (data.formula("K2"), data.value("K2"), data.formula("L2")) == (
            "=D2:D4*10",
            xlrecalc.ErrorValue("#SPILL!"),
            None,
        )
    with xlcraft.open(BASE, on_notice="ignore") as book:
        data = book["Data"]
        data.set("K2", "x")
        before = _bytes(book)
        with pytest.raises(xlcraft.UnsupportedError) as e:
            data.merge_cells("K2:L4", discard=True)  # K2 holds content: not captured
        assert e.value.code == "range.spill"
        assert seen(before) == seen(_bytes(book))
