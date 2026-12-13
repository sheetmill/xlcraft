"""Slicers' and timelines' settings changed and given to new ones.

Against xlio's capture ``pivot_slicer_settings`` (both platforms): Excel's refreshes of workbooks of
its capture ``pivot_slicers`` whose slicers or timeline have the settings. The refresh and the
settings here, in either order, leave the same parts and cells.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest
from capture import archives
from capture import slicer_settings as dialog
from capture.pivot_import import driven_records, slicer_records

import xlcraft
from tests._onto import onto

CAPTURES = Path(__file__).parent / "captures" / "xlio"
FILES = archives.folder(CAPTURES / "files" / "pivot_slicers")
EDITS = archives.folder(CAPTURES / "files" / "pivot_slicer_edits")
DOWN, PLAIN = {"sort": "descending"}, {"sort_using_custom_lists": False}
UNMARKED, IN_PLACE = {"mark_items_with_no_data": False}, {"items_with_no_data_last": False}
HIDDEN, PRESENT = {"hide_items_with_no_data": True}, {"show_deleted_items": False}
# case: (its workbook in pivot_slicers, the settings of every slicer, or of the timeline)
CASES = {
    "descending": ("two_of_four", DOWN),
    "descending_marked": ("two_slicers", DOWN),
    "descending_kinds": ("kinds", DOWN),
    "plain_kinds": ("kinds", PLAIN),
    "unmarked": ("two_slicers", UNMARKED),
    "in_place": ("two_slicers", IN_PLACE),
    "in_place_descending": ("two_slicers", DOWN | IN_PLACE),
    "hidden": ("two_slicers", HIDDEN),
    "present": ("two_of_four", PRESENT),
    "present_off_axis": ("off_axis_gone", PRESENT),
    "present_chosen": ("gone_selected", PRESENT),
    "present_descending": ("two_slicers", DOWN | PRESENT),
    "view": ("two_of_four", {"caption": "Where", "columns": 2, "show_header": False,
                             "style": "SlicerStyleDark3", "button_height": 30}),
    "timeline_view": ("timeline_none", {
        "caption": "When", "show_header": False, "show_selection_label": False,
        "show_time_level": False, "show_scrollbar": False, "level": "quarters",
        "style": "TimeSlicerStyleLight3"}),
}  # fmt: skip


def _recorded(platform: str, case: str) -> list[str]:
    name = "windows/pivot_slicer_settings.tsv" if platform == "windows" else (
        "pivot_slicer_settings.tsv")  # fmt: skip
    return [line.split("\t", 1)[1]
            for line in (CAPTURES / name).read_text(encoding="utf-8").splitlines()
            if line.startswith(f"{case}\t")]  # fmt: skip


def _plain(lines: list[str], case: str) -> list[str]:
    out = []
    for line in lines:
        line = re.sub(r'\s?\bxr\d*:uid="\{[^}]*\}"', "", line)
        line = re.sub(r'\b(cacheId|(?:created|refreshed|updated)Version)="\d+"', r'\1="*"', line)
        line = re.sub(r'<ext uri="\{(?:DA1E1B2C|9F748A41)[^"]*".*?</ext>', "", line)
        line = re.sub(r'\sxmlns:x="[^"]*"', "", line)
        line = re.sub(r'\sscrollPosition="[^"]*"| dataOnRows="1"', "", line)
        if "kinds" in case:  # dates among numbers: Excel writes bounds that are times of day
            line = re.sub(r'\s(?:min|max)Date="[^"]*"', "", line)
        line = re.sub(r"<([\w:]+)((?:\s[\w:]+=\"[^\"]*\")*)\s*(/?>)", _ordered, line)
        out.append(line.replace("&gt;", ">"))
    return sorted(out)


def _ordered(m: re.Match[str]) -> str:
    """An element with its attributes in alphabetical order."""
    return f"<{m[1]}" + "".join(sorted(re.findall(r'\s[\w:]+="[^"]*"', m[2]))) + m[3]


def _set(book: xlcraft.Workbook, case: str) -> None:
    settings = CASES[case][1]
    if case == "timeline_view":
        book.change_timeline("date", **settings)
        return
    for view in book.slicers:
        book.change_slicer(view.name, **settings)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("first", ["settings", "refresh"])
@pytest.mark.parametrize("case", CASES)
def test_as_excel_writes_them(tmp_path, case, first, platform):
    name = CASES[case][0]
    ref = (FILES / f"{name}.ref").read_text(encoding="utf-8").strip()
    with xlcraft.open(FILES / f"{name}.xlsx", platform=platform, author="user",
                      on_notice="ignore") as book:  # fmt: skip
        if first == "settings":
            _set(book, case)
        book["Next"].copy_range(ref, onto(ref))
        book["Pivot"].refresh_pivot("PT")
        if first == "refresh":
            _set(book, case)
        book.save(tmp_path / "out.xlsx", recalculate="off")
    ours = _plain(driven_records((tmp_path / "out.xlsx").read_bytes()), case)
    assert ours == _plain(_recorded(platform, case), case)


def _open(path: Path, **settings) -> xlcraft.Workbook:
    return xlcraft.open(path, platform="windows", author="user", **settings)


def _records(book: xlcraft.Workbook) -> list[str]:
    return sorted(slicer_records(book._engine_snapshot()[1]))


@pytest.mark.parametrize("case", [c for c in CASES if c != "timeline_view"])
def test_read_back_and_back_again(case):
    name, settings = CASES[case]
    with _open(FILES / f"{name}.xlsx") as book:
        before, parts = book.slicers, _records(book)
        _set(book, case)
        for old, new in zip(before, book.slicers, strict=True):
            assert (new.name, new.field, new.tables, set(new.items), set(new.selected)) == (
                old.name, old.field, old.tables, set(old.items), set(old.selected))  # fmt: skip
            assert {k: getattr(new, k) for k in settings} == settings
            assert (new.cell, new.width, new.height) == (old.cell, old.width, old.height)
            back = [*settings, *(["items_with_no_data_last"] if settings == UNMARKED else [])]
            book.change_slicer(new.name, **{k: getattr(old, k) for k in back})
        assert book.slicers == before
        assert _records(book) == parts
        assert book.notices == ()


def test_a_timeline_read_back():
    with _open(FILES / "timeline_none.xlsx") as book:
        (before,) = book.timelines
        assert (before.show_header, before.show_scrollbar, before.level) == (True, True, "months")
        _set(book, "timeline_view")
        (view,) = book.timelines
        settings = CASES["timeline_view"][1]
        assert {k: getattr(view, k) for k in settings} == settings
        book.change_timeline("Date", caption=None, name="When", cell="B2", width=300, height=90)
        (view,) = book.timelines
        assert (view.name, view.caption, view.cell, view.width, view.height) == (
            "When", "Date", "B2", 300, 90)  # fmt: skip


def test_given_to_a_new_one():
    """What ``add_slicer`` and ``add_timeline`` take is what a change sets of one added plain."""
    slicer = {**CASES["view"][1], **DOWN, **PLAIN, **HIDDEN, **PRESENT}
    of_cache = {**UNMARKED, "sort_using_custom_lists": True}
    for settings in (slicer, of_cache, IN_PLACE):
        with _open(EDITS / "add_off.xlsx") as one, _open(EDITS / "add_off.xlsx") as two:
            one["Pivot"].add_slicer("PT", "Product", "F3", **settings)
            two["Pivot"].add_slicer("PT", "Product", "F3")
            two.change_slicer("Product", **settings)
            assert one.slicers == two.slicers
            (view,) = (s for s in one.slicers if s.name == "Product")
            assert {k: getattr(view, k) for k in settings} == settings
            for book in (one, two):
                assert book.notices == ()
    with _open(EDITS / "add_timeline.xlsx") as one:
        settings = CASES["timeline_view"][1]
        one["Pivot"].add_timeline("PT", "Date", "F3", **settings)
        (view,) = one.timelines
        assert {k: getattr(view, k) for k in settings} == settings


def test_moved_and_sized():
    with _open(EDITS / "add_off.xlsx") as one, _open(EDITS / "add_off.xlsx") as two:
        one["Pivot"].add_slicer("PT", "Product", "H5", width=200, height=100)
        two["Pivot"].add_slicer("PT", "Product", "F3")
        two.change_slicer("Product", cell="H5")
        two.change_slicer("Product", width=200)
        two.change_slicer("Product", height=100)
        assert one.slicers == two.slicers
        ids = r'\{[0-9A-F-]{36}\}"|pivotCacheId="\d+"'
        assert [re.sub(ids, "", r) for r in _records(one)] == [
            re.sub(ids, "", r) for r in _records(two)
        ]


def test_sized_where_it_is():
    """One a person placed within a cell keeps its corner; the rest of its shape stays."""
    with _open(FILES / "one.xlsx") as book:
        (before,) = book.slicers
        drawing = next(r for r in _records(book) if "drawings/" in r[:40])
        book.change_slicer("Region", width=before.width)
        assert next(r for r in _records(book) if "drawings/" in r[:40]) == drawing
        book.change_slicer("Region", width=100, height=50)
        (view,) = book.slicers
        assert (view.cell, view.width, view.height) == (before.cell, 100, 50)
        after = next(r for r in _records(book) if "drawings/" in r[:40])
        corner = r"<xdr:from>.*?</xdr:from>"
        assert re.findall(corner, after) == re.findall(corner, drawing)


def _two_of_one_cache(path: Path) -> Path:
    """``one.xlsx`` with its slicer copied and pasted: ``Region 1``, on the same cache."""
    with zipfile.ZipFile(FILES / "one.xlsx") as src, zipfile.ZipFile(path, "w") as dst:
        for info in src.infolist():
            body = src.read(info).decode("utf-8") if info.filename.endswith(".xml") else None
            for part, tag in (("xl/slicers/", "slicer"), ("xl/drawings/", "xdr:twoCellAnchor")):
                if body is not None and info.filename.startswith(part):
                    (one,) = re.findall(rf"<{tag} .*?</{tag}>|<{tag} [^>]*/>", body, re.S)
                    more = one.replace(' name="Region"', ' name="Region 1"')
                    assert more != one
                    body = body.replace(one, one + more)
            dst.writestr(info, src.read(info) if body is None else body)
    return path


def test_the_others_of_its_cache_are_named(tmp_path):
    with _open(_two_of_one_cache(tmp_path / "two.xlsx")) as book:
        one, two = book.slicers
        assert (one.name, two.name, one.field) == ("Region", "Region 1", two.field)
        book.change_slicer("Region", caption="Where", columns=2)
        assert book.notices == ()
        assert book.slicers[1] == two
        book.change_slicer("Region", sort="descending")
        (notice,) = book.notices
        assert (notice.code, notice.outcome, notice.sheet) == ("slicer.shared", "changed", "Pivot")
        assert "'Region 1' on 'Pivot'" in notice.message
        assert [s.sort for s in book.slicers] == ["descending"] * 2
        assert book.slicers[1].caption == two.caption
        book.change_slicer("Region", sort="descending")  # as it is: nothing to report
        assert book.notices == (notice,)


REFUSED = [
    ("one", lambda b: b.change_slicer("Planet", columns=2), KeyError, None),
    ("one", lambda b: b.change_slicer("Region", columns=0), ValueError, None),
    ("one", lambda b: b.change_slicer("Region", button_height=0), ValueError, None),
    ("one", lambda b: b.change_slicer("Region", width=-1), ValueError, None),
    ("one", lambda b: b.change_slicer("Region", sort="up"), ValueError, None),
    ("one", lambda b: b.change_slicer("Region", name=""), ValueError, None),
    ("two_slicers", lambda b: b.change_slicer("Region", name="product"), ValueError, None),
    # one setting Excel drops beside the other (hidden_unmarked)
    ("one", lambda b: b.change_slicer("Region", hide_items_with_no_data=True,
                                      mark_items_with_no_data=False), ValueError, None),
    ("one", lambda b: b.change_slicer("Region", items_with_no_data_last=True,
                                      mark_items_with_no_data=False), ValueError, None),
    ("one", lambda b: b["Pivot"].add_slicer(
        "PT", "Product", "F3", hide_items_with_no_data=True, mark_items_with_no_data=False),
     ValueError, None),
    ("one", lambda b: b.change_slicer("Region", hide_items_with_no_data=True,
                                      items_with_no_data_last=False), ValueError, None),
    ("timeline", lambda b: b.change_timeline("Date", level="weeks"), ValueError, None),
    ("timeline", lambda b: b.change_timeline("Region", level="days"), KeyError, None),
]  # fmt: skip


@pytest.mark.parametrize(("name", "edit", "error", "code"), REFUSED)
def test_refused_before_any_change(name, edit, error, code):
    with _open(FILES / f"{name}.xlsx") as book:
        before = _records(book)
        with pytest.raises(error):
            edit(book)
        assert _records(book) == before


_TOGGLES = {
    "m": "sort_using_custom_lists", "h": "hide_items_with_no_data",
    "v": "mark_items_with_no_data", "i": "items_with_no_data_last", "o": "show_deleted_items",
}  # fmt: skip


def _dialog(book: xlcraft.Workbook, name: str, letters: str) -> None:
    """The dialog with its boxes turned over, as ``capture/slicer_settings.py`` names them."""
    (view,) = (s for s in book.slicers if s.name == name)
    given = {}
    for letter in letters:
        if letter == "g":
            given["sort"] = "descending"
        else:
            setting = _TOGGLES[letter]
            given[setting] = not given.get(setting, getattr(view, setting))
    book.change_slicer(name, **given)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(dialog.CASES))
def test_the_dialog_turned_over(tmp_path, case, platform):
    """Each step of capture ``slicer_settings``: every slicer cache's settings and items."""
    name = "windows/slicer_settings.tsv" if platform == "windows" else "slicer_settings_mac.tsv"
    excel: dict[str, list[str]] = {}
    for line in (CAPTURES.parent / name).read_text(encoding="utf-8").splitlines()[1:]:
        at, k, _, kind, *rest = line.split("\t")
        if at == case and kind == "cache":
            excel.setdefault(k, []).append("\t".join(rest))
    if not excel:
        pytest.skip("not captured on the Mac: AppleScript chooses no slicer's item")
    book = xlcraft.open(archives.workbook(dialog.BASE), platform=platform, author="user",
                        on_notice="ignore")  # fmt: skip
    for k, act in enumerate(dialog.CASES[case], start=1):
        slicer = "Region" if act[1:2] == ("Data",) else "Product"
        if act[0] == "reopen":
            book.close()
            book = xlcraft.open(tmp_path / f"{k - 1}.xlsx", platform=platform, author="user")
        elif act[0] == "slicer":
            book[act[2]].add_slicer("PT", act[1], "S22", table_sheet="Pivot")
        elif act[0] == "protect":
            ours = {"drawing_objects": {"edit_objects": True},
                    "allow_using_pivot_tables": {"use_pivot_tables": True}}  # fmt: skip
            options = {k: v for o in act[2] for k, v in ours[o].items()}
            book[act[1]].protect(**options)
        elif act[0] == "choose":
            with pytest.raises(xlcraft.RefusedError) as caught:
                book.select_slicer_items("Region", [act[2]])
            assert caught.value.code == "protection.sheet"
        elif act[0] == "look":  # it cannot be selected
            with pytest.raises(xlcraft.RefusedError) as caught:
                book.change_slicer("Region", sort="descending")
            assert caught.value.code == "protection.edit_objects"
        elif (case, k) == ("hidden_unmarked", 2):  # the box is off then
            with pytest.raises(ValueError, match="hide_items_with_no_data"):
                _dialog(book, slicer, act[2])
        else:
            _dialog(book, slicer, act[2])
        book.save(tmp_path / f"{k}.xlsx", recalculate="off")
        held = [x.partition("\t")[2] for x in dialog.settings((tmp_path / f"{k}.xlsx").read_bytes())
                if x.startswith("cache")]  # fmt: skip
        assert (k, held) == (k, excel[str(k)])
    book.close()


def test_protected():
    with _open(FILES / "one.xlsx") as book:
        book["Pivot"].protect()
        for change in ({"columns": 2}, {"sort": "descending"}):
            with pytest.raises(xlcraft.RefusedError) as caught:
                book.change_slicer("Region", **change)
            assert caught.value.code == "protection.edit_objects"
