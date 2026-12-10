"""Calculated fields and items added, changed and deleted, against Excel's dialogs (xlio's capture
``pivot_calc_edits``, Windows).

Each case's workbook before the edit gets xlcraft's, and every pivot and slicer part and every cell
of the ``Pivot`` sheets is compared with what Excel's edit made, not refreshed.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest
import xlio
from capture.pivot_import import driven_records
from capture.pivot_recalc_import import cells

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "xlio"
FILES = CAPTURES / "files" / "pivot_calc_edits"
RECORDED = (CAPTURES / "windows" / "pivot_calc_edits.tsv").read_text(encoding="utf-8").splitlines()


def _twice(sheet):
    return sheet.set_calculated_field("PT", "Twice", "=Amount*2")


def _delete_twice(sheet):
    return sheet.delete_calculated_field("pt", "twice")


def _ew(sheet):
    return sheet.set_calculated_item("PT", "Region", "EW", "=East+West")


def _delete_ew(sheet):
    return sheet.delete_calculated_item("PT", "Region", "ew")


EDITS = {
    "field_add": _twice,
    "field_add_columns": _twice,
    "field_add_second": lambda s: s.set_calculated_field("PT", "Less", "=Amount-Code"),
    "field_change": lambda s: s.set_calculated_field("PT", "twice", "=Amount*3"),
    "field_delete": _delete_twice,
    "field_delete_first": _delete_twice,
    "field_add_shared": _twice,
    "field_delete_shared": _delete_twice,
    "item_add": _ew,
    "item_add_columns": _ew,
    "item_add_second": lambda s: s.set_calculated_item("PT", "Region", "Half", "=South/2"),
    "item_change": lambda s: s.set_calculated_item("PT", "Region", "EW", "=East-West"),
    "item_delete": _delete_ew,
    "item_delete_first": _delete_ew,
    "item_add_shared": _ew,
    "item_add_sliced": _ew,
}


def _plain(lines: list[str]) -> list[str]:
    out = []
    for line in lines:
        line = line.replace("&#13;", "\\r").replace("\r", "\\r")
        line = re.sub(r'\s(?:xr10:uid|xr:uid|mc:Ignorable|xmlns:[\w]+)="[^"]*"', "", line)
        out.append(re.sub(r'(pivotCacheId|cacheId)="\d+"', r'\1="*"', line))
    return sorted(out)


def _excel(case: str) -> list[str]:
    return _plain([line.split("\t", 1)[1] for line in RECORDED if line.startswith(f"{case}\t")])


def _made(case: str, tmp_path: Path, edit) -> bytes:
    path = FILES / f"{case}.xlsx"
    with xlcraft.open(path, platform="windows", author="user", on_notice="ignore") as book:
        edit(book["Pivot"])
        book.save(tmp_path / "out.xlsx", recalculate="off")
    return (tmp_path / "out.xlsx").read_bytes()


def test_every_case_is_edited():
    assert sorted(EDITS) == sorted(p.stem for p in FILES.glob("*.xlsx"))


@pytest.mark.parametrize("case", EDITS)
def test_edited_as_excel_edits_them(tmp_path, case):
    assert _plain(driven_records(_made(case, tmp_path, EDITS[case]))) == _excel(case)


# Added to tables just built, on both platforms (xlrecalc's capture pivot_citem_build) ------------

BUILT = Path(__file__).parent / "captures" / "xlrecalc"
EW = ("Region", "EW", "=East+West")
D_AB, D_MUL = ("Item", "D", "=A-B"), ("Item", "D", "=A*B")
ZW_AA = [("Region", "ZW", "=West*2"), ("Region", "AA", "=East+North")]
# case: (the table it starts from, the items added in turn)
ITEMS = {
    "a_one": ("r", [EW]),
    "a_two": ("r", ZW_AA),
    "a_named": ("r", [EW, ("Region", "DD", "=EW*2")]),
    "a_position": ("r", [("Region", "P", "=Region[1]+Region[-1]")]),
    "a_outer": ("ri", [EW]),
    "a_inner": ("ri", [D_AB]),
    "a_both": ("ri", [EW, D_MUL]),
    "a_both_rev": ("ri", [D_MUL, EW]),
    "a_corner": ("rc", [EW, D_MUL]),
    "a_corner_rev": ("rc", [D_MUL, EW]),
    "a_numbers": ("rz", [("Zero", "S", "='1'+'2'")]),
    "a_text": ("t", [("QtyT", "T", "='1'+'2'")]),
    "a_page": ("rp", [EW]),
    "a_two_data": ("two", [EW]),
    "a_asc": ("asc", [EW]),
    "a_asc_two": ("asc", ZW_AA),
    "a_desc": ("desc", [EW]),
    "a_val": ("val", [EW]),
}
AXES = {
    "r": {"rows": ["Region"]}, "ri": {"rows": ["Region", "Item"]},
    "rc": {"rows": ["Region"], "columns": ["Item"]},
    "rz": {"rows": ["Region"], "columns": ["Zero"]},
    "rp": {"rows": ["Region"], "pages": ["Item"]}, "t": {"rows": ["QtyT"]},
    "two": {"rows": ["Region"], "values": [("Qty", "sum"), ("Sales", "sum")]},
    "asc": {"rows": [xlcraft.PivotField("Region", sort="ascending")]},
    "desc": {"rows": [xlcraft.PivotField("Region", sort="descending")]},
    "val": {"rows": [xlcraft.PivotField("Region", sort=xlcraft.PivotSort("Sum of Qty", True))]},
}  # fmt: skip


def _cells(platform: str, case: str) -> list[str]:
    name = "windows/pivot_citem_build.tsv" if platform == "windows" else "pivot_citem_build_mac.tsv"
    lead = f"{case}\t"
    lines = (BUILT / name).read_text(encoding="utf-8").splitlines()
    return [x.removeprefix(lead) for x in lines if x.startswith(lead + "cell\t")]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", ITEMS)
def test_items_added_to_a_table_just_built(tmp_path, case, platform):
    base, items = ITEMS[case]
    path = BUILT / "files" / "pivot_citem_build" / f"{base}.xlsx"
    with xlcraft.open(path, platform=platform, author="user", on_notice="ignore") as book:
        for item in items:
            book["Pivot"].set_calculated_item("PT", *item)
        book.save(tmp_path / "out.xlsx", recalculate="off")
        book["Pivot"].refresh_pivot("PT")
        book.save(tmp_path / "again.xlsx", recalculate="off")
    excel = _cells(platform, case)
    assert excel
    assert cells((tmp_path / "out.xlsx").read_bytes()) == excel
    assert cells((tmp_path / "again.xlsx").read_bytes()) == excel


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", ITEMS)
def test_a_table_built_with_its_items(tmp_path, case, platform):
    base, items = ITEMS[case]
    path = BUILT / "files" / "pivot_citem_build" / f"{base}.xlsx"
    with xlcraft.open(path, platform=platform, author="user", on_notice="ignore") as book:
        source = book["Data"]
        last = max(r for r in range(1, 60) if source.value(f"A{r}") is not None)
        sheet = book.create_sheet("New")
        sheet.add_pivot_table(
            f"Data!A1:J{last}", "A3", **{"values": [("Qty", "sum")], **AXES[base]},
            calculated_items=[xlcraft.CalculatedItem(*item) for item in items],
        )  # fmt: skip
        theirs = [line.split("\t") for line in _cells(platform, case)]
        assert len(theirs) > 5
        for _, at, _, value in theirs:
            assert repr(sheet.value(at)) == value, at


# The solve order, and formulas naming others (capture pivot_solve_order, Windows) ----------------

DIALOGS = (
    (Path(__file__).parent / "captures" / "windows" / "pivot_solve_order.tsv")
    .read_text(encoding="utf-8").splitlines()
)  # fmt: skip
SWAPPED = [("Region", "Half"), ("Region", "EW")]


def _corner(sheet):
    sheet.set_calculated_item("PT", "Region", "EW", "=East*West")
    sheet.set_calculated_item("PT", "Product", "AB", "=apple+cherry")


def _corner_up(sheet):
    _corner(sheet)
    sheet.set_solve_order("PT", [("Product", "AB"), ("Region", "EW")])


def _sliced(sheet):
    sheet.set_calculated_item("PT", "Region", "EW", "=East+West")
    sheet.delete_calculated_item("PT", "Region", "EW")


# case: (the workbook it starts from, the edits)
IN_DIALOGS = {
    "order_up": ("item_delete_first", lambda s: s.set_solve_order("PT", SWAPPED)),
    "order_down": ("item_delete_first", lambda s: s.set_solve_order("pt", SWAPPED)),
    "corner": ("item_add_columns", _corner),
    "corner_up": ("item_add_columns", _corner_up),
    "item_sliced": ("item_add_sliced", _sliced),
}  # fmt: skip


@pytest.mark.parametrize("case", IN_DIALOGS)
def test_the_dialogs_edits(tmp_path, case):
    start, edit = IN_DIALOGS[case]
    ours = _plain(driven_records(_made(start, tmp_path, edit)))
    lines = [line.split("\t", 1)[1] for line in DIALOGS if line.startswith(f"{case}\t")]
    assert ours == _plain([line for line in lines if not line.startswith("step\t")])


@pytest.mark.parametrize(
    ("case", "start"),
    [("field_unknown", "field_add"), ("item_unknown", "item_add"),
     ("field_itself", "field_change")],
)  # fmt: skip
def test_what_the_dialogs_refuse(case, start):
    """Excel's table stays as it was, where xlcraft raises (:data:`REFUSED`)."""
    lines = [line.split("\t", 1)[1] for line in DIALOGS if line.startswith(f"{case}\t")]
    before = driven_records((FILES / f"{start}.xlsx").read_bytes())
    excel, ours = (
        [x.split("\t")[1:4] for x in found if x.startswith("cell\t")] for found in (lines, before)
    )
    assert excel
    assert excel == ours


# Refused, and what no capture holds whole --------------------------------------------------------


def _set(method: str, *args: object):
    return lambda sheet: getattr(sheet, method)("PT", *args)


def _first(*edits):
    def made(sheet):
        for edit in edits:
            edit(sheet)

    return made


TWICE = _set("set_calculated_field", "Twice", "=Amount*2")
EW_ADDED = _set("set_calculated_item", *EW)
REFUSED = {
    "a field no one has": (
        None, _set("set_calculated_field", "X", "=Nope*2"), xlcraft.RefusedError),
    "a field by itself": (None, _set("set_calculated_field", "X", "=X*2"), xlcraft.RefusedError),
    "a formula cut short": (None, _set("set_calculated_field", "X", "=Amount*("), ValueError),
    "no formula": (None, _set("set_calculated_field", "X", "="), ValueError),
    "a field's name": (None, _set("set_calculated_field", "amount", "=1"), ValueError),
    "no such field": (None, _set("delete_calculated_field", "Amount"), ValueError),
    "a field another names": (
        _first(TWICE, _set("set_calculated_field", "More", "=Twice+1")),
        _set("delete_calculated_field", "Twice"), "pivot.calculated",
    ),
    "an item no one has": (
        None, _set("set_calculated_item", "Region", "X", "=Nope*2"), "pivot.calculated"),
    "an item's formula cut short": (
        None, _set("set_calculated_item", "Region", "X", "=East*("), ValueError),
    "an item's name": (None, _set("set_calculated_item", "Region", "east", "=1"), ValueError),
    "an item of no field": (None, _set("set_calculated_item", "X", "X", "=1"), ValueError),
    "an item of a field on no axis": (
        None, _set("set_calculated_item", "Product", "X", "=1"), "pivot.calculated"),
    "an item another names": (
        _first(EW_ADDED, _set("set_calculated_item", "Region", "More", "=EW+1")),
        _set("delete_calculated_item", "Region", "EW"), "pivot.calculated",
    ),
    # Excel takes it (pivot_solve_order, item_itself), xlrecalc computes none
    "an item by itself": (
        EW_ADDED, _set("set_calculated_item", "Region", "EW", "=EW+1"), "pivot.calculated"),
    "no such item": (None, _set("delete_calculated_item", "Region", "East"), ValueError),
    "an order without an item": (
        _first(EW_ADDED, _set("set_calculated_item", "Region", "Half", "=South/2")),
        _set("set_solve_order", [("Region", "Half")]), ValueError,
    ),
    "an order naming one twice": (
        EW_ADDED, _set("set_solve_order", [("Region", "EW"), ("Region", "ew")]), ValueError),
}  # fmt: skip


@pytest.mark.parametrize("case", REFUSED)
def test_refused_before_any_change(tmp_path, case):
    first, edit, why = REFUSED[case]
    with xlcraft.open(FILES / "field_add.xlsx", on_notice="ignore") as book:
        if first is not None:
            first(book["Pivot"])
        book.save(tmp_path / "before.xlsx", recalculate="off")
        if isinstance(why, str):
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                edit(book["Pivot"])
            assert caught.value.code == why
        else:
            with pytest.raises(why):
                edit(book["Pivot"])
        book.save(tmp_path / "after.xlsx", recalculate="off")
    before, after = ((tmp_path / f"{n}.xlsx").read_bytes() for n in ("before", "after"))
    assert driven_records(after) == driven_records(before)


def test_a_protected_sheet_refuses():
    with xlcraft.open(FILES / "field_add_shared.xlsx", on_notice="ignore") as book:
        other = next(s for s in book.sheets if s.name.startswith("Pivot ("))
        other.protect()
        with pytest.raises(xlcraft.RefusedError) as caught:
            TWICE(book["Pivot"])
    assert caught.value.code == "protection.sheet"


def test_a_cache_saved_without_its_records():
    """Nothing is computed over records the file does not hold; a refresh reads the source."""
    held = io.BytesIO()
    with zipfile.ZipFile(FILES / "field_add.xlsx") as z, zipfile.ZipFile(held, "w") as made:
        for name in z.namelist():
            body = z.read(name)
            if "pivotCacheRecords" in name or name.endswith("pivotCacheDefinition1.xml.rels"):
                continue
            if name == "[Content_Types].xml":
                body = re.sub(rb"<Override [^>]*pivotCacheRecords[^>]*/>", b"", body)
            if name.endswith("pivotCacheDefinition1.xml"):
                body = body.replace(b' r:id="rId1"', b' saveData="0"')
            made.writestr(name, body)
    label = xlcraft.PivotFilter("label_equals", "East")
    for edit in (
        TWICE, EW_ADDED, lambda s: s.set_pivot_filters("PT", "Region", [label]),
        lambda s: s.show_details("B4"),
    ):  # fmt: skip
        with xlcraft.open(io.BytesIO(held.getvalue()), on_notice="ignore") as book:
            with pytest.raises(xlcraft.UnsupportedError, match="without its source data") as caught:
                edit(book["Pivot"])
            assert caught.value.code == "pivot.source"


def test_a_slicer_whose_only_item_goes_shows_all():
    with xlcraft.open(FILES / "item_add_sliced.xlsx", on_notice="ignore") as book:
        pivot = book["Pivot"]
        EW_ADDED(pivot)
        book.select_slicer_items("Region", ["EW"])
        assert pivot.values("A4:A5") == [["EW"], ["Grand Total"]]
        pivot.delete_calculated_item("PT", "Region", "EW")
        assert pivot.values("A4:A8") == [["East"], ["North"], ["South"], ["West"], ["Grand Total"]]
        (slicer,) = book.slicers
        assert slicer.selected == slicer.items


def test_a_field_added_to_no_values(tmp_path):
    """The tables stay as they were, the field among the others, to summarize later."""
    with xlcraft.open(FILES / "field_add.xlsx", on_notice="ignore") as book:
        pivot = book["Pivot"]
        before = pivot.values("A1:E10")
        pivot.set_calculated_field("PT", "Twice", "=Amount*2", add_to_values=False)
        assert pivot.values("A1:E10") == before
        pivot.set_calculated_field("PT", "Twice", "=Amount*3")
        assert pivot.values("A1:E10") == before
        book.save(tmp_path / "out.xlsx")
    with xlio.open(tmp_path / "out.xlsx") as read:
        (table,) = read["Pivot"].pivot_tables
        assert [f.formula for f in table.cache.fields if f.formula] == ["Amount*3"]
