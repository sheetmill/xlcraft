"""Edits in workbooks whose fonts xlformat does not measure: finished, or nothing changed.

A column or row fitted beside an edit never stops it. Where the fit is what was asked for
(``autofit_columns``, ``autofit_rows``), a font without a measured face raises before any change.
"""

from __future__ import annotations

import re
import warnings
import zipfile
from collections.abc import Callable
from pathlib import Path

import pytest
import xlformat
from capture import archives

import xlcraft
from tests.workbooks import write

# name, size, italic: one Excel draws in a measured face, two it draws in others (on the Mac; the
# last on Windows too), and sizes beyond those measured, whole rows' and wrapped texts'
FONTS = {
    "substituted": ("Open Sans", 11, False),
    "substituted_italic": ("Open Sans", 11, True),
    "geneva": ("Geneva", 11, False),
    "ms_sans_serif_italic": ("MS Sans Serif", 11, True),
    "large": ("Calibri", 28, False),
    "huge": ("Calibri", 200, False),
    "tiny": ("Calibri", 1.5, False),
}
CAPTURES = Path(__file__).parent / "captures"
ROWS = "".join(
    f'<row r="{r}">'
    + "".join(f'<c r="{c}{r}" t="inlineStr"><is><t>{t}{r}</t></is></c>'
              for c, t in (("A", "name"), ("B", "a longer text ")))
    + f'<c r="C{r}"><v>{r * 1.5}</v></c></row>'
    for r in range(1, 6)
)  # fmt: skip
PNG = bytes.fromhex(
    "89504e470d0a1a0a0000000d4948445200000001000000010806000000"
    "1f15c4890000000d49444154789c6360606060000000050001a5f64540"
    "0000000049454e44ae426082"
)
Edit = Callable[[xlcraft.Workbook], object]
EDITS: dict[str, Edit] = {
    "enter_number": lambda w: w["Data"].enter("A1", "123456789012"),
    "enter_lines": lambda w: w["Data"].enter("A2", "one\ntwo"),
    "enter_tab": lambda w: w["Data"].set("A2", "one\ttwo\r\nthree"),
    "wrap": lambda w: w["Data"].format("B2", alignment=xlcraft.Alignment(wrap_text=True)),
    "turn": lambda w: w["Data"].format("B2", alignment=xlcraft.Alignment(text_rotation=45)),
    "number_format": lambda w: w["Data"].format("C2", number_format="0.0000000000"),
    "format_column": lambda w: w["Data"].format("B:B", font=xlcraft.Font(bold=True)),
    "format_row": lambda w: w["Data"].format("2:2", font=xlcraft.Font(bold=True)),
    "style_column": lambda w: w["Data"].apply_style("B:B", "Heading 1"),
    "style_row": lambda w: w["Data"].apply_style("2:2", "Heading 1"),
    "group_columns": lambda w: w["Data"].group_columns("B:C"),
    "group_rows": lambda w: w["Data"].group_rows("2:3"),
    "sort": lambda w: w["Data"].sort_range("A1:C5", [xlcraft.SortKey("C", descending=True)]),
    "style_cells": lambda w: w["Data"].apply_style("B2:C3", "Heading 1"),
    "column_width": lambda w: w["Data"].set_column_width("B", 20),
    "default_width": lambda w: w["Data"].set_default_column_width(12),
    "row_height": lambda w: w["Data"].set_row_height(2, 30),
    "hide_columns": lambda w: w["Data"].hide_columns("B"),
    "merge": lambda w: w["Data"].merge_cells("E1:F2"),
    "note": lambda w: w["Data"].set_note("B2", "hello"),
    "comment": lambda w: w["Data"].add_comment("B2", "hello", author="a"),
    "picture": lambda w: w["Data"].insert_picture("F2", PNG),
    "create_sheet": lambda w: w.create_sheet("New"),
    "copy_sheet": lambda w: w.copy_sheet("Data", after="Data"),
    "copy_range": lambda w: w["Data"].copy_range("A1:C3", "F1"),
    "move_range": lambda w: w["Data"].move_range("A1:C3", "F1"),
    "insert_rows": lambda w: w["Data"].insert_rows(2),
    "insert_columns": lambda w: w["Data"].insert_columns("B"),
    "delete_columns": lambda w: w["Data"].delete_columns("B"),
    "add_table": lambda w: w["Data"].add_table("A1:C5"),
    "replace_all": lambda w: w.replace_all("name", "other name"),
}
_ROWS = ["Region", "Product"]
_VALUES = [("Amount", "sum")]
PIVOTS: dict[str, tuple[str, Edit]] = {
    "refresh": ("basic", lambda w: w["Pivot"].refresh_pivot("PT")),
    "refresh_levels": ("levels", lambda w: w["Pivot"].refresh_pivot("PT")),
    "set_filters": ("levels", lambda w: w["Pivot"].change_pivot_field("PT", "Name", filters=[])),
    "change_table": ("levels", lambda w: w["Pivot"].change_pivot_table("PT", form="tabular")),
    "change_value": ("basic", lambda w: w["Pivot"].change_pivot_value(
        "PT", w.pivot_tables[0].values[0].name, function="max")),
    "show_details": ("basic", lambda w: w["Pivot"].show_details("E8")),
    "slicer": ("basic", lambda w: (
        w["Pivot"].add_slicer("PT", "Region", "H3"),
        w.change_slicer(w.slicers[0].name, cell="J5", width=100))),
    **{
        f"add_{form}": ("basic", lambda w, form=form: w["Pivot"].add_pivot_table(
            "Data!A1:D9", "K3", rows=_ROWS, values=_VALUES, form=form))
        for form in ("compact", "outline", "tabular")
    },
}  # fmt: skip
_PIVOT_FILES = {
    "basic": "xlio/files/pivot_refresh/basic.before.xlsx",
    "levels": "xlrecalc/files/pivot_filter/n_inner_top1.xlsx",
}
FITS: dict[str, Edit] = {
    "autofit_columns": lambda w: w["Data"].autofit_columns(),
    "autofit_rows": lambda w: w["Data"].autofit_rows(),
}


def named(path: Path, font: str, rows: str = ROWS) -> Path:
    """A workbook whose every font, the Normal style's too, is ``FONTS[font]``."""
    return _renamed(write(path.with_suffix(".plain.xlsx"), rows), path, font)


def _renamed(plain: Path, path: Path, font: str) -> Path:
    name, size, italic = {**FONTS, "small_georgia": ("Georgia", 10, False)}[font]
    with zipfile.ZipFile(plain) as z, zipfile.ZipFile(path, "w") as made:
        for info in z.infolist():
            body = z.read(info)
            if info.filename == "xl/styles.xml":
                one = f'{"<i/>" if italic else ""}<sz val="{size}"/><name val="{name}"/>'
                body, count = re.subn(
                    rb"<font>.*?</font>", f"<font>{one}</font>".encode(), body, flags=re.S
                )
                assert count
            made.writestr(info, body)
    return path


def parts(book: xlcraft.Workbook, path: Path) -> dict[str, bytes]:
    book.save(path, recalculate="off")
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist() if not n.startswith("docProps/")}


def drawn(font: str, platform: str) -> bool:
    """Whether Excel draws the font in a face xlformat measures."""
    name, size, italic = FONTS[font]
    try:
        xlformat.fallback_font(xlformat.Font(name, size, italic=italic), platform=platform)
    except LookupError:
        return False
    return True


def test_the_fonts_are_of_every_kind():
    assert [f for f in FONTS if not drawn(f, "mac")] == [
        "substituted_italic", "geneva", "ms_sans_serif_italic",
    ]  # fmt: skip
    assert [f for f in FONTS if not drawn(f, "windows")] == ["ms_sans_serif_italic"]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("font", list(FONTS))
@pytest.mark.parametrize("edit", list(EDITS))
def test_an_edit_is_made_whatever_the_font(tmp_path, edit, font, platform):
    path = named(tmp_path / "in.xlsx", font)
    with xlcraft.open(path, platform=platform, on_notice="ignore") as book:
        before = parts(book, tmp_path / "before.xlsx")
    with xlcraft.open(path, platform=platform, on_notice="ignore") as book:
        EDITS[edit](book)
        assert parts(book, tmp_path / "after.xlsx") != before


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("font", [*FONTS, "small_georgia"])
@pytest.mark.parametrize("edit", list(PIVOTS))
def test_a_pivot_table_is_made_whatever_the_font(tmp_path, edit, font, platform):
    """``small_georgia``: the Mac's room beside its labels is not captured."""
    source, change = PIVOTS[edit]
    path = _renamed(archives.workbook(CAPTURES / _PIVOT_FILES[source]), tmp_path / "in.xlsx", font)
    with xlcraft.open(path, platform=platform, on_notice="ignore") as book:
        before = parts(book, tmp_path / "before.xlsx")
    with xlcraft.open(path, platform=platform, on_notice="ignore") as book:
        change(book)
        assert parts(book, tmp_path / "after.xlsx") != before


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_labels_of_several_lines(tmp_path, platform):
    """A line break or a tab in an item stops no pivot table and no Show Details."""
    path = archives.workbook(CAPTURES / _PIVOT_FILES["basic"])
    with xlcraft.open(path, platform=platform, on_notice="ignore") as book:
        book["Data"].set_values("A1", [["Region"], ["Ea\r\nst"], ["We\tst"]])
        made = book["Pivot"].add_pivot_table("Data!A1:D9", "K3", rows=_ROWS, values=_VALUES)
        book["Pivot"].refresh_pivot(made)
        book["Pivot"].show_details("L5")
        book.save(tmp_path / "out.xlsx", recalculate="off")


def test_the_estimate_beside_a_label_is_near_the_measure():
    """Under fonts whose button is captured, Calibri's room is within three points of theirs."""
    from xlcraft._measure import Measure

    measure = Measure("mac")
    for name in ("Arial", "Times New Roman", "Cambria"):
        normal = xlformat.Font(name, 11.0)
        calibri = xlformat.Font("Calibri", 11.0)
        for level in (0, 1):
            room = [measure.label("x", f, f, level, False) - (measure.autofit("x", f, f) or 0)
                    for f in (normal, calibri)]  # fmt: skip
            assert abs(room[0] - room[1]) <= 3


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("font", list(FONTS))
@pytest.mark.parametrize("fit", list(FITS))
def test_a_fit_asked_for_is_made_or_changes_nothing(tmp_path, fit, font, platform):
    path = named(tmp_path / "in.xlsx", font)
    with xlcraft.open(path, platform=platform, on_notice="ignore") as book:
        before = parts(book, tmp_path / "before.xlsx")
        if drawn(font, platform):
            FITS[fit](book)
            assert parts(book, tmp_path / "after.xlsx") != before
            return
        with pytest.raises(LookupError):
            FITS[fit](book)
        assert parts(book, tmp_path / "after.xlsx") == before


def test_a_fit_stopped_by_one_cell_changes_no_other(tmp_path):
    """The last row's font alone has no measured face: the rows before it stay too."""
    path = write(tmp_path / "in.xlsx", ROWS)
    with xlcraft.open(path, platform="mac", on_notice="ignore", refit_rows=False) as book:
        book["Data"].format("A1", font=xlcraft.Font(size=30))
        book["Data"].format("A5", font=xlcraft.Font(name="Geneva"))
        before = parts(book, tmp_path / "before.xlsx")
        for fit in FITS.values():
            with pytest.raises(LookupError):
                fit(book)
            assert parts(book, tmp_path / "after.xlsx") == before


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_a_substituted_font_takes_the_widths_of_the_face_drawn(tmp_path, platform):
    """Open Sans is drawn as Arial on Windows and Times New Roman on the Mac."""
    face = {"windows": "Arial", "mac": "Times New Roman"}[platform]
    found = []
    for font in ("Open Sans", face):
        FONTS["_"] = (font, 11, False)
        try:
            path = named(tmp_path / "in.xlsx", "_")
        finally:
            del FONTS["_"]
        with xlcraft.open(path, platform=platform, on_notice="ignore") as book:
            book["Data"].autofit_columns()
            book["Data"].autofit_rows()
            found.append(parts(book, tmp_path / "out.xlsx")["xl/worksheets/sheet1.xml"])
    assert found[0] == found[1]


def test_an_estimate_is_near_the_measure():
    """Where a size is measured, the estimate used beyond is within a tenth of it."""
    from xlcraft._measure import Measure

    for platform in ("windows", "mac"):
        measure = Measure(platform)
        normal = xlformat.Font("Calibri", 11.0)
        cell = xlformat.RowCell("some words to wrap in it", xlformat.Font("Calibri", 22.0),
                                wrap=True, column_width=20.0)  # fmt: skip
        assert cell.column_width is not None
        real = measure.height([cell], normal)
        at, scale = measure._scaled(xlformat.Font("Calibri", 22.0))
        across = measure._across(cell.column_width, normal, at, scale)
        small = xlformat.RowCell(cell.text, at, wrap=True, column_width=across)
        assert measure.height([small], at) * scale == pytest.approx(real, rel=0.1)


def _notices(path: Path, platform: str, edit: Edit) -> list[xlcraft.Notice]:
    with xlcraft.open(path, platform=platform) as book:
        edit(book)
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", xlcraft.EditNoticeWarning)
            return list(book.save(path.with_name("out.xlsx"), recalculate="off").notices)


_WIDER: dict[str, Edit] = {
    "typed": EDITS["enter_number"],
    "autofit": FITS["autofit_columns"],
}


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("edit", list(_WIDER))
def test_a_width_fitted_in_another_face_is_reported(tmp_path, edit, platform):
    """One notice, whatever the columns, naming the font and the face drawn in its place."""
    (found,) = _notices(named(tmp_path / "in.xlsx", "substituted"), platform, _WIDER[edit])
    face = {"windows": "Arial", "mac": "Times New Roman"}[platform]
    assert (found.code, found.outcome, found.sheet) == ("font.fallback", "approximated", "Data")
    assert found.context == {"fonts": "Open Sans", "drawn": face}
    assert "Open Sans" in found.message


def test_a_width_estimated_is_reported(tmp_path):
    path = named(tmp_path / "in.xlsx", "geneva")
    (found,) = _notices(path, "mac", EDITS["enter_number"])
    assert (found.code, found.outcome) == ("font.no_metrics", "approximated")
    assert found.context == {"fonts": "Geneva", "drawn": "Arial"}


@pytest.mark.parametrize("edit", ["refresh", "show_details", "add_tabular"])
def test_a_pivot_table_s_widths_are_reported(tmp_path, edit):
    source, change = PIVOTS[edit]
    path = _renamed(
        archives.workbook(CAPTURES / _PIVOT_FILES[source]), tmp_path / "in.xlsx", "substituted"
    )
    found = _notices(path, "windows", change)
    assert [n.code for n in found] == ["font.fallback"]


@pytest.mark.parametrize("edit", ["column_width", "enter_lines", "row_height", "insert_rows"])
def test_no_width_fitted_no_notice(tmp_path, edit):
    path = named(tmp_path / "in.xlsx", "substituted")
    assert _notices(path, "windows", EDITS[edit]) == []
    plain = write(tmp_path / "plain.xlsx", ROWS)
    assert _notices(plain, "windows", FITS["autofit_columns"]) == []


def test_a_font_beside_a_measured_one(tmp_path):
    """The sheet's own font is measured; a cell's is not: the columns it is in alone name it."""
    path = write(tmp_path / "in.xlsx", ROWS)
    fonts = [("A2", "Open Sans"), ("B3", "Lato")]

    def edit(columns: str | None) -> Edit:
        def made(book: xlcraft.Workbook) -> None:
            for at, name in fonts:
                book["Data"].format(at, font=xlcraft.Font(name=name))
            book["Data"].autofit_columns(columns)

        return made

    assert _notices(path, "windows", edit("C:C")) == []
    (one,) = _notices(path, "windows", edit("A:A"))
    (both,) = _notices(path, "windows", edit(None))
    assert one.context["fonts"] == "Open Sans"
    assert both.context["fonts"] == "Lato, Open Sans"
