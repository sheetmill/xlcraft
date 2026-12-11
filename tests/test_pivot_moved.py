"""``change_pivot_table(cell=, name=)`` as Excel moves and renames a pivot table (xlio's capture
``pivot_moved``, both platforms)."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest
import xlio
from capture import archives

import xlcraft
from xlcraft import CalculatedItem, PivotField, RefusedError

CAPTURES = Path(__file__).parent / "captures" / "xlio"
FILES = archives.folder(CAPTURES / "files" / "pivot_moved")
# case -> what moves or renames its table; a place is below the report filters
MOVES = {
    "right": "H5", "over": "B6", "down": "A30", "top": "F1", "sheet": "Data!M3",
    "two_values": "K3", "formats": "H5", "no_style": "H5", "page": "H7", "page_sheet": "Data!M5",
    "slicer": "H5", "slicer_sheet": "Data!M3",
}  # fmt: skip
NAMES = ("name", "name_slicer", "name_shared")  # the Mac alone
CASES = [("windows", c) for c in MOVES] + [("mac", c) for c in (*MOVES, *NAMES)]
_PARTS = re.compile(r"xl/(pivotTables/pivotTable|slicerCaches/|worksheets/_rels/)")


def _said(name: str, text: str) -> str:
    """A part by what it says: no ids a save gives, attributes in order."""
    if "_rels/" in name:
        found = sorted(re.findall(r'Target="([^"]*)"', text))
        return f"rels {name} " + " ".join(found) if found else ""
    text = re.sub(r' (?:xr|xr10):uid="[^"]*"| cacheId="[^"]*"| dxfId="\d+"', "", text)
    text = re.sub(r'(<reference\b[^>]*?) count="\d+"', r"\1", text.replace("&gt;", ">"))
    text = re.sub(
        r"<([\w:]+)((?:\s[\w:]+=\"[^\"]*\")+)\s*/?>",
        lambda m: f"<{m[1]} " + " ".join(sorted(re.findall(r'[\w:]+="[^"]*"', m[2]))) + ">", text,
    )  # fmt: skip
    text = text[text.index("?>") + 2 :].removeprefix(r"\r\n").strip()
    return f"{name} " + re.sub(r"</[\w:]+>", "", text).replace("/>", ">")


def _ours(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as z:
        out = [
            _said(n, " ".join(z.read(n).decode("utf-8").split("\n")))
            for n in z.namelist() if _PARTS.match(n)
        ]  # fmt: skip
    with xlio.open(path) as book:
        for sheet in book:
            out += [f"merge {sheet.name}!{m}" for m in sheet.merges]
            out += [
                f"cell {sheet.name}!{c.column},{c.row} {c.value!r}" for c in sheet.cells()
                if c.value is not None and not (sheet.name == "Data" and c.column <= 5)
            ]  # fmt: skip
    return sorted(filter(None, out))


def _excels(platform: str, case: str) -> list[str]:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    out = []
    for line in (folder / "pivot_moved.tsv").read_text(encoding="utf-8").splitlines():
        row = line.split("\t")
        if row[0] != case:
            continue
        if row[1] == "part":
            out.append(_said(row[2], "\t".join(row[3:])))
        elif row[1] == "merge":
            out.append(f"merge {row[2]}")
        elif row[1] == "cell" and row[3] != "None":
            out.append(f"cell {row[2]} {row[3]}")
    return sorted(filter(None, out))


@pytest.mark.parametrize(("platform", "case"), CASES, ids=[f"{c}-{p}" for p, c in CASES])
def test_moved_or_renamed_as_excel_does(tmp_path, platform, case):
    given = {"cell": MOVES[case]} if case in MOVES else {"name": "Renamed"}
    with xlcraft.open(FILES / f"{case}.xlsx", platform=platform) as book:
        book["Pivot"].change_pivot_table("PT", **given)
        assert book.notices == ()
        book.save(tmp_path / "out.xlsx", recalculate="off")
    assert _ours(tmp_path / "out.xlsx") == _excels(platform, case)


def _book():
    book = xlcraft.new(platform="windows")
    book["Sheet1"].set_values("A1", [["Region", "Amount"], ["East", 1], ["West", 2]])
    sheet = book.create_sheet("P")
    for name, cell in (("PT", "A3"), ("Two", "F3")):
        sheet.add_pivot_table(
            "Sheet1!A1:B3", cell, rows=["Region"], values=[("Amount", "sum")], name=name
        )
    return book, sheet


def test_a_change_goes_with_the_move():
    book, sheet = _book()
    with book:
        wide = sheet._layout().stored_width(1)
        ref = sheet.change_pivot_table(
            "PT", cell="Sheet1!E5", name="Sales", rows=[PivotField("Region", caption="A caption")],
            form="tabular",
        )  # fmt: skip
        assert ref == "E5:F8"
        assert book["Sheet1"].value("E5") == "A caption"
        assert sheet.value("A3") is None
        assert sheet._layout().stored_width(1) == wide
        assert book["Sheet1"]._layout().stored_width(5) != sheet._layout().stored_width(30)
        assert [(t.sheet, t.name) for t in book.pivot_tables] == [("Sheet1", "Sales"), ("P", "Two")]
        assert book["Sheet1"].refresh_pivot("Sales") == "E5:F8"


def test_places_and_names_refused():
    book, sheet = _book()
    with book:
        sheet.set("J9", "a value")
        before = book.pivot_tables
        for cell in ("F3", "I7", "Sheet1!A1"):
            with pytest.raises(RefusedError) as caught:
                sheet.change_pivot_table("PT", cell=cell)
            assert caught.value.code == "pivot.destination"
        for given, error, message in (
            ({"name": "two"}, ValueError, "already"),
            ({"name": ""}, ValueError, "without a name"),
            ({"cell": "Elsewhere!A1"}, KeyError, "Elsewhere"),
        ):
            with pytest.raises(error, match=message):
                sheet.change_pivot_table("PT", **given)
        assert book.pivot_tables == before


# fields moved ------------------------------------------------------------------------------------

FIELDS = archives.folder(CAPTURES / "files" / "pivot_field_moves")
FIELD_CASES = [
    x.split("\t") for x in (FIELDS / "cases.tsv").read_text(encoding="utf-8").splitlines()[1:]
]


def _steps():
    """Excel's records by case and step: the table's part, and everything compared."""
    out = {}
    recorded = CAPTURES / "windows" / "pivot_field_moves.tsv"
    for line in recorded.read_text(encoding="utf-8").splitlines():
        row = line.split("\t")
        if len(row) < 4 or ":" not in row[1]:
            continue
        n, kind = row[1].split(":")
        said = out.setdefault((row[0], int(n)), {"table": "", "all": []})
        if kind == "part" and _PARTS.match(row[2]):
            if "pivotTables/pivotTable" in row[2] and "_rels" not in row[2]:
                said["table"] = "\t".join(row[3:])
            said["all"].append(_said(row[2], "\t".join(row[3:])))
        elif kind == "cell" and row[3] != "None":
            said["all"].append(f"cell {row[2]} {row[3].replace('ErrorCode.SPILL', 'spill')}")
    return out


@pytest.fixture(scope="module")
def excels():
    return _steps()


def _wanted(view, part):
    """The call that makes a table as Excel's part has it, its fields by their names alone."""
    names = ["Region", "Product", "Channel", "Year", "Size", "Amount", "Units"]

    def listed(tag, attribute):
        found = re.search(rf"<{tag}\b.*?</{tag}>", part)
        return [int(k) for k in re.findall(rf'{attribute}="(-?\d+)"', found[0])] if found else []

    areas = {
        "rows": listed("rowFields", "<field x"), "columns": listed("colFields", "<field x"),
        "pages": listed("pageFields", "<pageField fld"),
    }  # fmt: skip
    given = {}
    for area, at in areas.items():
        fields = [names[k] for k in at if k >= 0]
        if fields != [f.name for f in getattr(view, area)]:
            given[area] = fields
    held = [v.name for v in view.values]
    now = re.findall(r'<dataField name="([^"]*)"', part)
    if now != held:
        given["values"] = [n if n in held else (n.split(" of ")[1], "sum") for n in now]
    if len(now) > 1 and len(held) > 1:
        axis = "rows" if -2 in areas["rows"] else "columns"
        at = areas[axis].index(-2)
        if axis != view.values_axis:
            given["values_axis"] = axis
        given["values_position"] = None if at == len(areas[axis]) - 1 else at
    return given


@pytest.mark.parametrize(
    ("case", "workbook", "steps"), FIELD_CASES, ids=[c[0] for c in FIELD_CASES]
)
def test_fields_moved_as_excel_moves_them(tmp_path, excels, case, workbook, steps):
    """Each step from what the one before left. The cells' formats are not compared; the table's
    format records are, with its part."""
    path = FIELDS / workbook
    for n, step in enumerate(steps.split(), start=1):
        excel = excels[case, n]
        out = tmp_path / f"{n}.xlsx"
        with xlcraft.open(path, platform="windows", author="user", on_notice="ignore") as book:
            sheet = book["Pivot"]
            if step == "clear":
                sheet.clear("F5", "all")
            elif step == "refresh_pivot":
                sheet.refresh_pivot("PT")
            else:
                sheet.change_pivot_table("PT", **_wanted(book.pivot_tables[0], excel["table"]))
            book.save(out, recalculate="off")
        path = out
        if step == "clear":
            continue  # Excel then draws the table by itself
        ours = [x.replace("ErrorCode.SPILL", "spill") for x in _ours(out)
                if x.startswith(("xl/", "cell Pivot!"))]  # fmt: skip
        wanted = sorted(x for x in excel["all"] if x and not x.startswith("rels"))
        assert (n, _level(ours)) == (n, _level(wanted))


def _level(lines):
    """Without the version that updated the table, nor what each differential format holds."""
    return sorted(re.sub(r' (?:updatedVersion|dxf|pivotCacheId)="[^"]*"', "", x) for x in lines)


def test_what_a_move_takes_with_it_is_said():
    for workbook, given, lost in (
        ("filters.xlsx", {"pages": ["Product"]},
         "the filters of 'Product', which is a report filter now"),
        ("page.xlsx", {"rows": ["Region", "Product", "Year"]},
         "the item 2024 chosen in the report filter 'Year', all of whose items show now"),
        ("one.xlsx", {"rows": ["Region"]},
         "15 formats of the table's own (of its cells, or conditional), over 'Region', 'Product', "
         "'Channel'"),
        ("filters.xlsx", {"pages": [PivotField("Product")]}, None),
        ("items.xlsx", {"columns": ["Product"]}, None),
    ):  # fmt: skip
        with xlcraft.open(FIELDS / workbook) as book:
            book["Pivot"].change_pivot_table("PT", **given)
            said = [n.context["lost"] for n in book.notices if n.code == "pivot.lost"]
            assert said == ([] if lost is None else [lost])


def test_a_field_new_to_the_table_takes_its_settings_or_nothing_changes():
    rows = [["Region", "Product", "Size", "Amount"], ["East", "A", 5, 1], ["West", "B", 30, 2],
            ["East", "C", 5, 3], ["North", "A", 12, 4]]  # fmt: skip
    with xlcraft.new(platform="windows") as book:
        book["Sheet1"].set_values("A1", rows)
        sheet = book.create_sheet("P")
        sheet.add_pivot_table(
            "Sheet1!A1:D5", "A5", rows=["Region"], values=[("Amount", "sum")], name="PT"
        )
        sheet.change_pivot_table("PT", rows=["Region", PivotField("Size", hidden_items=[5])])
        (view,) = book.pivot_tables
        assert view.rows[1].hidden_items == (5.0,)
        assert [r[1].value for r in sheet.cells(view.range)][-1] == 6.0
        with pytest.raises(ValueError, match="no item 'Z'"):
            sheet.change_pivot_table("PT", rows=[PivotField("Product", hidden_items=["Z"])])
        assert book.pivot_tables == (view,)
        sheet.change_pivot_table("PT", pages=[PivotField("Product", page_items="A")])
        assert [r[1].value for r in sheet.cells(book.pivot_tables[0].range)][-1] == 4.0


def test_a_field_with_calculated_items_stays_off_the_report_filters():
    with xlcraft.new(platform="windows") as book:
        book["Sheet1"].set_values("A1", [["Region", "Amount"], ["East", 1], ["West", 2]])
        sheet = book.create_sheet("P")
        sheet.add_pivot_table(
            "Sheet1!A1:B3", "A5", rows=["Region"], values=[("Amount", "sum")], name="PT",
            calculated_items=[CalculatedItem("Region", "Both", "=East+West")],
        )  # fmt: skip
        before = book.pivot_tables
        with pytest.raises(RefusedError) as caught:
            sheet.change_pivot_table("PT", pages=["Region"])
        assert caught.value.code == "pivot.calculated"
        assert book.pivot_tables == before
