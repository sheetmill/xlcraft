"""Slicers and timelines added, removed, connected and chosen in, against Excel's.

The choices: Excel's own workbooks after one (xlio's capture ``pivot_slicers``), each made from
another by a choice. The rest: xlio's capture ``pivot_slicer_edits`` (Windows), the workbook before
each edit and what Excel's made of it: the pivot, slicer, timeline and drawing parts, the names
and lists beside them and every cell, compared as xlio's own tests compare them.
"""

from __future__ import annotations

import datetime as dt
import re
from pathlib import Path

import pytest
from capture import archives
from capture.pivot_import import driven_records, slicer_records

import xlcraft

CAPTURES = Path(__file__).parent / "captures" / "xlio"
FILES = archives.folder(CAPTURES / "files" / "pivot_slicers")
EDITS = archives.folder(CAPTURES / "files" / "pivot_slicer_edits")
RECORDED = (
    (CAPTURES / "windows" / "pivot_slicer_edits.tsv").read_text(encoding="utf-8").splitlines()
)


def _normal(line: str) -> str:
    """A record without what differs from run to run, or in how a package is written."""
    line = line.replace("&#13;", "\\r").replace("\r", "\\r")
    line = re.sub(
        r'\s(?:xr10:uid|xr:uid|scrollPosition|mc:Ignorable|xmlns:[\w]+)="[^"]*"', "", line
    )
    line = re.sub(r'(pivotCacheId|cacheId)="\d+"', r'\1="*"', line)
    line = re.sub(r'(<filter [^>]*? id=)"\d+"', r'\1"*"', line)
    line = re.sub(r' r:id="\w+"|<a16:creationId[^>]*/>|(?<=<mc:Fallback) xmlns=""', "", line)
    if line.startswith("extensions"):  # an empty entry Excel adds beside a list
        line = re.sub(r"<ext [^>]*><x14:workbookPr/></ext>", "", line)
        line = line.replace("<extLst></extLst>", "")
    kind, name, *rest = line.split("\t")
    text = "\t".join(rest)
    if kind == "cell":  # a header's filter button, which its format shows
        text = re.sub(r'\spivotButton="1"', "", text)
    return f"{kind} {re.sub(r'[0-9]+(?=[.]xml)', '', name)}\t{text}"


def _plain(lines: list[str]) -> list[str]:
    kept = ("part\t", "names\t", "extensions\t", "cell\t")
    found = [_normal(line) for line in lines if line.startswith(kept)]
    return sorted(line for line in found if not line.endswith("\t"))


def _excel(case: str) -> list[str]:
    return _plain([line.split("\t", 1)[1] for line in RECORDED if line.startswith(f"{case}\t")])


def _made(path: Path, tmp_path: Path, edit) -> bytes:
    with xlcraft.open(path, platform="windows", author="user", on_notice="ignore") as book:
        edit(book)
        book.save(tmp_path / "out.xlsx", recalculate="off")
    return (tmp_path / "out.xlsx").read_bytes()


CHOICES = [
    ("timeline_selected", "timeline_selected", "Product", ["pear", "cherry"]),
    ("two_slicers", "two_slicers", "Product", ["cherry", "pear"]),
    ("all", "two_of_four", "Region", ["East", "west"]),
    ("all", "gone_selected", "region", ["North", "East"]),
    ("gone_selected", "one", "Region", ["South"]),
    ("one", "cleared", "Region", None),
    ("page_all", "page", "Product", ["pear", "Apple"]),
    ("page", "page_one", "Product", ["pear"]),
    ("page_chosen_first", "page_one", "Product", ["pear"]),
]


@pytest.mark.parametrize(("before", "after", "name", "items"), CHOICES)
def test_items_chosen_as_excel_chooses_them(tmp_path, before, after, name, items):
    def edit(book):
        if items is None:
            book.clear_slicer(name)
        else:
            book.select_slicer_items(name, items)

    made = _made(FILES / f"{before}.xlsx", tmp_path, edit)
    expected = driven_records((FILES / f"{after}.xlsx").read_bytes())
    assert _plain(driven_records(made)) == _plain(expected)


def test_dates_chosen_as_excel_chooses_them(tmp_path):
    days = (dt.date(2024, 3, 1), dt.date(2024, 12, 31))
    made = _made(FILES / "timeline_none.xlsx", tmp_path,
                 lambda book: book.set_timeline_range("date", *days))  # fmt: skip
    expected = driven_records((FILES / "timeline.xlsx").read_bytes())
    assert _plain(driven_records(made)) == _plain(expected)
    cleared = _made(FILES / "timeline.xlsx", tmp_path, lambda book: book.clear_timeline("Date"))
    expected = driven_records((FILES / "timeline_none.xlsx").read_bytes())
    assert _plain(driven_records(cleared)) == _plain(expected)


ADDED = {
    "add_rows": "Region", "add_off": "Product", "add_number": "Code", "add_date": "Date",
    "add_beside_choice": "Product", "add_hidden": "Region", "add_page_chosen": "Product",
    "add_elsewhere": "Region", "add_shared": "Product", "add_timeline": "Date",
    "add_timeline_chosen": "Date", "add_timeline_rows": "Date", "add_timeline_beside": "Date",
}  # fmt: skip


def _place(lines: list[str]) -> list[str]:
    """Without where a drawing is: the capture's are placed by points, not at a cell."""
    return [
        re.sub(r"<xdr:(from|to)>.*?</xdr:\1>|<a:off [^>]*/>", "", line)
        if "drawings/" in line[:40] else line
        for line in lines
    ]  # fmt: skip


@pytest.mark.parametrize(("case", "field"), ADDED.items())
def test_added_as_excel_adds_it(tmp_path, case, field):
    def edit(book):
        sheet = book["Data" if case == "add_elsewhere" else "Pivot"]
        if "timeline" not in case:
            assert sheet.add_slicer("PT", field, "F3", table_sheet="Pivot") == field
            return
        assert sheet.add_timeline("PT", field, "F3", table_sheet="Pivot") == field
        if case in ("add_timeline_chosen", "add_timeline_rows"):
            book.set_timeline_range(field, dt.date(2024, 3, 1), dt.date(2024, 12, 31))

    ours = _place(_plain(slicer_records(_made(EDITS / f"{case}.xlsx", tmp_path, edit))))
    excel = _place(_excel(case))
    if case == "add_hidden":  # Excel numbers past the shape it deleted before
        excel = [r.replace('<xdr:cNvPr id="3"', '<xdr:cNvPr id="2"') for r in excel]
    assert ours == excel


TAKEN = {
    "remove": lambda b: b.delete_slicer("Region"),
    "remove_off": lambda b: b.delete_slicer("Product"),
    "remove_page": lambda b: b.delete_slicer("product"),
    "remove_page_one": lambda b: b.delete_slicer("Product"),
    "remove_one_of_two": lambda b: b.delete_slicer("Region"),
    "remove_timeline": lambda b: b.delete_timeline("Date"),
    "remove_timeline_rows": lambda b: b.delete_timeline("Date"),
    "connect": lambda b: b.connect_slicer("Region", "PT", table_sheet="Pivot (2)"),
    "disconnect": lambda b: b.disconnect_slicer("Region", "PT", table_sheet="Pivot"),
    "disconnect_off": lambda b: b.disconnect_slicer("Product", "PT", table_sheet="Pivot"),
    "disconnect_page": lambda b: b.disconnect_slicer("Product", "PT", table_sheet="Pivot"),
    "disconnect_timeline": lambda b: b.disconnect_timeline("Date", "PT", table_sheet="Pivot"),
    "disconnect_timeline_rows": lambda b: b.disconnect_timeline("Date", "PT", table_sheet="Pivot"),
    "connect_timeline": lambda b: b.connect_slicer("Region", "PT", table_sheet="Pivot (2)"),
}


@pytest.mark.parametrize("case", list(TAKEN))
def test_taken_away_and_connected_as_excel_does(tmp_path, case):
    made = _made(EDITS / f"{case}.xlsx", tmp_path, TAKEN[case])
    assert _plain(slicer_records(made)) == _excel(case)


def test_moved_to_another_table(tmp_path):
    """Both ticks of the dialog changed at once (``move``): connected, then disconnected."""

    def edit(book):
        book.connect_slicer("Region", "PT", table_sheet="Pivot (2)")
        book.disconnect_slicer("Region", "PT", table_sheet="Pivot")

    assert _plain(slicer_records(_made(EDITS / "move.xlsx", tmp_path, edit))) == _excel("move")


def test_the_comparison_bites(tmp_path):
    made = _made(EDITS / "remove.xlsx", tmp_path, TAKEN["remove"])
    for other in ("remove_off", "disconnect"):
        assert _plain(slicer_records(made)) != _excel(other)


def test_one_edit_after_another(tmp_path):
    """Added, chosen in, refreshed, connected and deleted in one session, then read again."""
    path = EDITS / "add_shared.xlsx"
    with xlcraft.open(path, platform="windows", on_notice="ignore") as book:
        pivot = book["Pivot"]
        whole = pivot.values("A3:B10")
        name = pivot.add_slicer("PT", "Product", "F3", name="Fruit", caption="Fruit", columns=2,
                                style="SlicerStyleDark1", width=200, height=100)  # fmt: skip
        assert name == "Fruit"
        book.select_slicer_items("fruit", ["pear"])
        some = pivot.values("A3:B10")
        assert some != whole
        pivot.refresh_pivot("PT")
        assert pivot.values("A3:B10") == some
        (view,) = book.slicers
        assert (view.name, view.caption, view.columns, view.style, view.selected) == (
            "Fruit", "Fruit", 2, "SlicerStyleDark1", ("pear",))  # fmt: skip
        other = next(
            s.name for s in book.sheets if s.name.startswith("Pivot") and s.name != "Pivot"
        )
        book.connect_slicer("Fruit", "PT", table_sheet=other)
        assert book[other].values("A3:B10") == some
        book.delete_slicer("Fruit")
        assert pivot.values("A3:B10") == book[other].values("A3:B10") == whole
        assert book.slicers == ()
        book.save(tmp_path / "out.xlsx", recalculate="off")


def _refused(path: Path, edit, error: type[Exception], code: str | None = None) -> None:
    """``edit`` raises, and leaves every part as it was."""
    with xlcraft.open(path, platform="windows", on_notice="ignore") as book:
        before = slicer_records(book._engine_snapshot()[1])
        with pytest.raises(error) as caught:
            edit(book)
        if code is not None:
            assert caught.value.code == code  # type: ignore[attr-defined]
        assert slicer_records(book._engine_snapshot()[1]) == before


REFUSED = [
    # what Excel refuses or does not offer
    ("pivot_slicers/one", lambda b: b["Pivot"].add_slicer("PT", "Region", "F3"),
     xlcraft.RefusedError, "pivot.slicer"),
    ("pivot_slicers/one", lambda b: b["Pivot"].add_timeline("PT", "Product", "F3"),
     xlcraft.RefusedError, "pivot.slicer"),
    ("pivot_slicers/two_caches", lambda b: b.connect_slicer(
        b.slicers[0].name, "PT2", table_sheet="Pivot"), xlcraft.RefusedError, "pivot.slicer"),
    # what Excel joins with the other table's slicer
    ("pivot_slicer_edits/connect_other", lambda b: b.connect_slicer(
        b.slicers[0].name, "PT", table_sheet="Pivot (2)"),
     xlcraft.UnsupportedError, "pivot.slicer"),
    ("pivot_group/dates_ymq.grouped", lambda b: b["Pivot"].add_slicer(
        "PT", "Months (Date)", "F3"), xlcraft.UnsupportedError, "pivot.slicer"),
    ("pivot_slicers/one", lambda b: b.select_slicer_items("Region", []), ValueError, None),
    ("pivot_slicers/one", lambda b: b.select_slicer_items("Region", ["Mars"]), ValueError, None),
    ("pivot_slicers/one", lambda b: b.select_slicer_items("Planet", ["Mars"]), KeyError, None),
    ("pivot_slicers/one", lambda b: b["Pivot"].add_slicer("PT", "Planet", "F3"), ValueError, None),
    ("pivot_slicers/one", lambda b: b["Pivot"].add_slicer("None", "Product", "F3"), KeyError, None),
    ("pivot_slicers/one", lambda b: b["Pivot"].add_slicer("PT", "Product", "F3", name="region"),
     ValueError, None),
    ("pivot_slicers/one", lambda b: b["Pivot"].add_slicer("PT", "Product", "F3", width=0),
     ValueError, None),
    ("pivot_slicers/one", lambda b: b["Pivot"].add_slicer("PT", "Product", "F3", columns=0),
     ValueError, None),
    ("pivot_slicers/timeline", lambda b: b.set_timeline_range(
        "Date", dt.date(2024, 2, 1), dt.date(2024, 1, 1)), ValueError, None),
    ("pivot_slicers/one", lambda b: b.disconnect_slicer("Region", "None", table_sheet="Pivot"),
     KeyError, None),
]  # fmt: skip


@pytest.mark.parametrize(("name", "edit", "error", "code"), REFUSED)
def test_refused_before_any_change(name, edit, error, code):
    _refused(archives.workbook(CAPTURES / "files" / f"{name}.xlsx"), edit, error, code)


def test_a_protected_sheet_keeps_its_pivot_table():
    def edit(book):
        book["Pivot"].protect()
        with pytest.raises(xlcraft.RefusedError) as caught:
            book["Pivot"].add_slicer("PT", "Product", "F3")
        assert caught.value.code == "protection.edit_objects"
        with pytest.raises(xlcraft.RefusedError) as caught:
            book.select_slicer_items("Region", ["East"])
        assert caught.value.code == "protection.sheet"
        book["Pivot"].unprotect()
        raise ZeroDivisionError

    with (
        xlcraft.open(FILES / "one.xlsx", platform="windows", on_notice="ignore") as book,
        pytest.raises(ZeroDivisionError),
    ):
        edit(book)
