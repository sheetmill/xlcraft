"""The conditional formats of a pivot table's fields, kept as it is refreshed and changed.

Against xlio's capture ``pivot_conditions``: eight tables Excel gave rules by the New Formatting
Rule dialog, each choice of its "Apply Rule To", then taken through a case's steps. After each, the
sheets' conditional formats, the pivot table's part and its cells are Excel's; the refreshes on both
platforms.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest
import xlio
from capture import archives

import xlcraft
from tests._onto import onto
from tests.test_pivot_moved import _PARTS, CAPTURES, _level, _ours, _said, _wanted
from xlcraft import Font, PivotGroup, cf

FILES = archives.folder(CAPTURES / "files" / "pivot_conditions")
_FORMATTING = re.compile(r"<((?:\w+:)?)conditionalFormatting\b[^>]*>.*?</\1conditionalFormatting>",
                         re.S)  # fmt: skip
SOURCE = "A1:G25"


def _refresh(sheet=None):
    def edit(book):
        if sheet is not None:
            book[sheet].copy_range(SOURCE, onto(SOURCE))
        book["Pivot"].refresh_pivot("PT")

    return edit


def _table(**given):
    return lambda book: book["Pivot"].change_pivot_table("PT", **given)


def _field(field, **given):
    return lambda book: book["Pivot"].change_pivot_field("PT", field, **given)


SAME, GROWN, SHRUNK = _refresh(), _refresh("Next"), _refresh("Next2")
BY_HAND = PivotGroup("discrete", groups={"Group1": ["East", "North"]})
# the steps that are no move of a field, which the capture's part says (_wanted)
STEPS = {
    "p_hid": {2: SAME}, "returned": {1: SHRUNK, 2: GROWN}, "tabular": {1: _table(form="tabular")},
    "no_grand": {1: _table(grand_totals_for_rows=False, grand_totals_for_columns=False)},
    "no_subtotals": {1: _field("Region", subtotals=False)},
    "descending": {1: _field("Product", sort="descending")},
    "hide": {1: _field("Product", hidden_items=["cherry"])},
    "moved": {1: _table(cell="H10")}, "moved_sheet": {1: _table(cell="Next!L3")},
    "group": {1: _field("Region", group=BY_HAND), 2: _field("Region", group=None)},
    "chosen": {1: _field("Year", page_items=2024)},
    "same": {1: SAME}, "grown": {1: GROWN}, "shrunk": {1: SHRUNK},
}  # fmt: skip


def _recorded(platform: str) -> dict[tuple[str, int], list[list[str]]]:
    name = "windows/pivot_conditions.tsv" if platform == "windows" else "pivot_conditions.tsv"
    out: dict[tuple[str, int], list[list[str]]] = {}
    for line in (CAPTURES / name).read_text(encoding="utf-8").splitlines():
        row = line.split("\t")
        if line.startswith(("#", "case\t")) or len(row) < 4:
            continue
        n, _, kind = row[1].rpartition(":")
        out.setdefault((row[0], int(n or 1)), []).append([kind, row[2], "\t".join(row[3:])])
    return out


EXCEL = {platform: _recorded(platform) for platform in ("windows", "mac")}


def _rules(formats) -> dict[str, list[tuple[str, ...]]]:
    """The fields' rules and the sheets' own, each its sheet, its text and its ranges in order."""
    out: dict[str, list[tuple[str, ...]]] = {"fields": [], "sheet": []}
    for at, text in formats:
        found = re.search(r'sqref="([^"]*)"|<xm:sqref>([^<]*)', text)
        cells = " ".join(sorted((found[1] or found[2]).split())) if found else ""
        left = r' id="\{[^"]*"|<x14:id>[^<]*| xmlns:xm="[^"]*"|sqref="[^"]*"|<xm:sqref>[^<]*'
        which = "fields" if 'pivot="1"' in text.split(">", 1)[0] else "sheet"
        out[which].append((at.split("!")[0], re.sub(left, "", text), cells))
    return out


def _formats(path: Path) -> list[tuple[str, str]]:
    out = []
    with zipfile.ZipFile(path) as z, xlio.open(path) as book:
        styles = z.read("xl/styles.xml").decode()
        held = re.search(r"<dxfs\b[^>]*>(.*?)</dxfs>", styles, re.S)
        dxfs = re.findall(r"<dxf\b[^>]*?/>|<dxf\b.*?</dxf>", held[1], re.S) if held else []

        def said(m):
            return f'dxf="{re.sub(r"[<>]", "", dxfs[int(m[1])]).replace(chr(34), "")}"'

        for sheet in book:
            text = z.read(sheet.part).decode()
            out += [(sheet.name, " ".join(re.sub(r'\bdxfId="(\d+)"', said, m[0]).split("\n")))
                    for m in _FORMATTING.finditer(text)]  # fmt: skip
    return out


def _part(lines: list[str]) -> list[str]:
    """The table's own list of rules in no order, which Excel turns over at each save."""
    record = (
        r"<conditionalFormat .*?(?=<conditionalFormat |<pivotTableStyleInfo|<rowHier|<extLst|$)"
    )
    out = []
    for line in lines:
        held = re.findall(record, line)
        out.append(re.sub(record, "", line) + "".join(sorted(x.strip() for x in held)))
    return _level(out)


CASES = sorted({case for case, _ in EXCEL["windows"]})


@pytest.mark.parametrize(
    ("platform", "case"),
    [("windows", c) for c in CASES]
    + [("mac", c) for c in sorted({case for case, _ in EXCEL["mac"]})],
)
def test_kept_as_excel_keeps_them(tmp_path, platform, case):
    excel = EXCEL[platform]
    layout = next(p.stem for p in sorted(FILES.glob("*.xlsx"), key=lambda p: -len(p.stem))
                  if case.startswith(p.stem + "_"))  # fmt: skip
    edits = STEPS.get(case.removeprefix(layout + "_"), {})
    path = FILES / f"{layout}.xlsx"
    for n in range(1, 1 + max(k for c, k in excel if c == case)):
        rows = excel[case, n]
        table = next(text for kind, at, text in rows if "pivotTables/pivotTable" in at
                     and "_rels" not in at)  # fmt: skip
        out = tmp_path / f"{n}.xlsx"
        with xlcraft.open(path, platform=platform, author="user", on_notice="ignore") as book:
            if n in edits:
                edits[n](book)
            else:
                (view,) = book.pivot_tables
                book[view.sheet].change_pivot_table("PT", **_wanted(view, table))
            book.save(out, recalculate="off")
        path = out
        assert (n, _rules(_formats(out))) == (
            n, _rules([(at, text) for kind, at, text in rows if kind == "format"]))  # fmt: skip
        ours = [x for x in _ours(out) if x.startswith(("xl/pivotTables", "cell Pivot!"))]
        wanted = [_said(at, text) if kind == "part" else f"cell {at} {text.split(chr(9))[0]}"
                  for kind, at, text in rows
                  if (kind == "part" and _PARTS.match(at)) or (kind == "cell"
                      and not text.startswith("None"))]  # fmt: skip
        wanted = [x for x in wanted if x.startswith(("xl/pivotTables", "cell Pivot!"))]
        assert (n, _part(ours)) == (n, _part(wanted))


def test_a_rule_of_the_sheet_leaves_the_values_at_a_refresh():
    """As Excel's does (xlio's capture ``pivot_conditions_more``, ``plain``), and it is said.

    A rule over the values alone is the table's own (``pivot_conditions_selected``), and stays.
    """
    with xlcraft.new(platform="windows") as book:
        book["Sheet1"].set_values("A1", [["Region", "Amount"], ["East", 1], ["West", 2]])
        sheet = book.create_sheet("P")
        sheet.add_pivot_table("Sheet1!A1:B3", "A3", rows=["Region"], values=[("Amount", "sum")],
                              name="PT")  # fmt: skip
        sheet.add_conditional_format("B4:B6", cf.ColorScale.two())
        sheet.add_conditional_format("B1:B4", cf.CellIs("greater_than", 1, font=Font(bold=True)))
        sheet.add_conditional_format("A4:B4", cf.ColorScale.two())
        sheet.add_conditional_format("F1:F4", cf.ColorScale.two())
        assert book.notices == ()
        sheet.refresh_pivot("PT")
        (notice,) = book.notices
        assert (notice.code, notice.sheet, notice.count) == ("pivot.lost", "P", 2)
        assert {"B1:B4", "A4:B4"} == set(notice.cells)
        assert "2 conditional formats of the sheet" in notice.message
        sheet.refresh_pivot("PT")  # none is there now
        assert book.notices == (notice,)
        assert _kept(book) == {("B4:B6", True), ("B1:B3", False), ("A4", False), ("F1:F4", False)}


def _kept(book: xlcraft.Workbook, sheet: str = "P") -> set[tuple[str, bool]]:
    with xlio.open(io.BytesIO(book._rebase())) as saved:
        return {(f.sqref, f.pivot) for f in saved.sheet(sheet).conditional_formats}


def test_the_tables_own_rule_follows_its_values():
    """Made over the values, it follows their items, and Clear Rules cuts it."""
    with xlcraft.new(platform="windows") as book:
        rows = [["Region", "Product", "Amount"], ["East", "a", 1], ["West", "a", 3]]
        book["Sheet1"].set_values("A1", rows)
        sheet = book.create_sheet("P")
        sheet.add_pivot_table("Sheet1!A1:C5", "A3", rows=["Region"], values=[("Amount", "sum")],
                              name="PT")  # fmt: skip
        sheet.add_conditional_format("B4:B5", cf.CellIs("greater_than", 2, font=Font(bold=True)))
        book["Sheet1"].set_values("A4", [["North", "b", 5], ["South", "b", 7]])
        sheet.refresh_pivot("PT")  # the new items come after East and West
        assert sheet.values("A4:A8") == [["East"], ["West"], ["North"], ["South"], ["Grand Total"]]
        assert _kept(book) == {("B4:B5", True)}
        sheet.change_pivot_field("PT", "Region", sort="ascending")
        assert _kept(book) == {("B4 B7", True)}
        sheet.change_pivot_table("PT", cell="D10")
        assert _kept(book) == {("E11 E14", True)}
        sheet.clear_conditional_formats("E14")
        assert _kept(book) == {("E11", True)}
        sheet.refresh_pivot("PT")
        assert _kept(book) == {("E11", True)}
        assert book.notices == ()


def test_a_group_and_its_subtotal_give_the_subtotal_alone():
    """As the dialog does (``pivot_conditions_selected``, ``B6:G8``), with a notice naming both."""
    with xlcraft.new(platform="windows") as book:
        rows = [["Region", "Product", "Amount"], ["East", "a", 1], ["East", "b", 2],
                ["West", "a", 3], ["West", "b", 4]]  # fmt: skip
        book["Sheet1"].set_values("A1", rows)
        sheet = book.create_sheet("P")
        sheet.add_pivot_table("Sheet1!A1:C5", "A3", columns=["Region", "Product"],
                              values=[("Amount", "sum")], name="PT")  # fmt: skip
        assert sheet.values("B4:D4") == [["East", None, "East Total"]]
        sheet.add_conditional_format("B6:D6", cf.ColorScale.two())
        (notice,) = book.notices
        assert (notice.code, notice.outcome, notice.cells) == (
            "pivot.rule_cells",
            "changed",
            ("D6",),
        )
        assert dict(notice.context) == {"given": "B6:D6", "applies": "D6"}
        sheet.add_conditional_format("B6:C6", cf.ColorScale.two())  # the items alone: as given
        assert book.notices == (notice,)
        assert _kept(book) == {("D6", True), ("B6:C6", True)}
        sheet.change_pivot_table("PT", columns=[], rows=["Region", "Product"])
        assert sheet.values("A4:A6") == [["East"], ["a"], ["b"]]
        sheet.add_conditional_format("B4:B6", cf.ColorScale.two())  # its subtotal above: all three
        assert [n.code for n in book.notices] == ["pivot.rule_cells"]


def _records(table: str) -> int:
    return len(re.findall(r"<conditionalFormat\b", table))


@pytest.mark.parametrize("case", [
    "one_p_hid", "one_r_hid", "one_c_hid", "one_p_col", "two_p_hid", "two_c_hid", "two_amount",
    "two_units", "values_rows_p_hid", "alone_r_hid", "alone_group", "columns_y_hid",
    "columns_c_hid", "deep_p_hid", "page_y_hid",
])  # fmt: skip
def test_those_a_change_drops_are_told(case):
    """As many as Excel takes out of the table's part, in the notice ``pivot.lost``."""
    layout = next(p.stem for p in sorted(FILES.glob("*.xlsx"), key=lambda p: -len(p.stem))
                  if case.startswith(p.stem + "_"))  # fmt: skip
    path = FILES / f"{layout}.xlsx"
    with zipfile.ZipFile(path) as z:
        before = _records(z.read("xl/pivotTables/pivotTable1.xml").decode())
    table = next(text for _, at, text in EXCEL["windows"][case, 1] if "pivotTables/pivotTable" in at
                 and "_rels" not in at)  # fmt: skip
    gone = before - _records(table)
    with xlcraft.open(path, platform="windows") as book:
        edit = STEPS.get(case.removeprefix(layout + "_"), {}).get(1)
        if edit is not None:
            edit(book)
        else:
            (view,) = book.pivot_tables
            book["Pivot"].change_pivot_table("PT", **_wanted(view, table))
        said = " ".join(n.message for n in book.notices if n.code == "pivot.lost")
    told = re.findall(r"(\d+) formats? of (?:the table's own|'PT') \(of its cells, or cond", said)
    assert [int(n) for n in told] == ([gone] if gone else [])
