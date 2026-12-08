import datetime as dt

import pytest
import xlio

import xlcraft
from tests.workbooks import SUM, write


def _cells(path):
    with xlio.open(path) as book:
        styles = book.styles
        out = {}
        for c in book.sheet("Data").cells():
            fmt = styles.cell_formats[c.style]
            out[f"{chr(64 + c.column)}{c.row}"] = (c.value, fmt)
        return out


def test_values_dependents_and_dates(tmp_path):
    source = write(tmp_path / "in.xlsx", SUM)
    with xlcraft.open(source) as book:
        sheet = book["data"]
        sheet.set("A1", 10)
        sheet.set_values("B1", [["text", True], [dt.date(2026, 12, 25), None]])
        report = book.save(tmp_path / "out.xlsx")
    assert report.recalculation is not None
    cells = _cells(tmp_path / "out.xlsx")
    assert cells["A3"][0] == 12
    assert cells["B1"][0] == "text"
    assert cells["C1"][0] is True
    assert cells["B2"][0] == 46381
    assert cells["B2"][1].number_format_id == 14
    assert _cells(source)["A1"][0] == 1  # the source is untouched


def test_date_gets_builtin_format_14(tmp_path):
    source = write(tmp_path / "in.xlsx", SUM)
    with xlcraft.open(source) as book:
        book["Data"].set("B2", dt.date(2026, 12, 25))
        book.save(tmp_path / "out.xlsx")
    assert _cells(tmp_path / "out.xlsx")["B2"][1].number_format_id == 14


def test_text_is_text(tmp_path):
    source = write(tmp_path / "in.xlsx", SUM)
    with xlcraft.open(source) as book:
        book["Data"].set("A1", "=A2")
        book.save(tmp_path / "out.xlsx")
    cells = _cells(tmp_path / "out.xlsx")
    assert cells["A1"][0] == "=A2"
    assert cells["A3"][0] == 2  # a text counts for nothing in SUM


def test_format_merges(tmp_path):
    source = write(tmp_path / "in.xlsx", SUM)
    with xlcraft.open(source) as book:
        sheet = book["Data"]
        sheet.format("A1:A2", font=xlcraft.Font(bold=True), number_format="0.00")
        sheet.format("A1", fill="#FFFF00", border=xlcraft.Border(outline="thin"))
        book.save(tmp_path / "out.xlsx")
    cells = _cells(tmp_path / "out.xlsx")
    a1, a2 = cells["A1"][1], cells["A2"][1]
    assert a1.font.bold
    assert a2.font.bold
    assert a1.number_format_id == a2.number_format_id == 2  # 0.00, built in
    assert a1.fill.foreground.rgb.endswith("FFFF00")
    assert a1.border.top.style == a1.border.left.style == "thin"
    assert a2.border.top.style == "none"


def test_refusals_and_save_in_place(tmp_path):
    source = write(tmp_path / "in.xlsx", SUM)
    with xlcraft.open(source) as book:
        with pytest.raises(xlcraft.UnsupportedError):  # every cell's top border: not captured
            book["Data"].format("A:A", border=xlcraft.Border(top="thin"))
        with pytest.raises(TypeError):
            book["Data"].set_values("A1", ["abc"])
        with pytest.raises(ValueError, match="recalculate"):
            book.save(recalculate="always")  # type: ignore[arg-type]
        book["Data"].set("A2", 5)
        book.save()
    assert _cells(source)["A3"][0] == 6


def test_save_sets_the_modified_time(tmp_path):
    import zipfile

    from capture.checks import other_author_file

    source = other_author_file(tmp_path / "in.xlsx")
    with xlcraft.open(source) as book:
        book["Data"].set("A1", 5)
        book.save(tmp_path / "out.xlsx")
    with zipfile.ZipFile(tmp_path / "out.xlsx") as z:
        core = z.read("docProps/core.xml").decode()
    assert "<dc:creator>Someone Else</dc:creator>" in core
    assert "<cp:lastModifiedBy>Another Person</cp:lastModifiedBy>" in core
    assert "2020-01-02T00:00:00Z" not in core
    assert f">{dt.datetime.now(dt.UTC):%Y-%m-%d}T" in core


def test_author_is_the_last_author_and_never_looked_up(tmp_path):
    import zipfile

    from capture.checks import other_author_file

    source = other_author_file(tmp_path / "in.xlsx")
    with xlcraft.open(source, author="A & B") as book:
        book["Data"].set("A1", 5)
        book.save(tmp_path / "named.xlsx")
    with xlcraft.open(source) as book:
        book["Data"].set("A1", 5)
        book.save(tmp_path / "unnamed.xlsx")
    for name, last in (("named", "A &amp; B"), ("unnamed", "Another Person")):
        with zipfile.ZipFile(tmp_path / f"{name}.xlsx") as z:
            core = z.read("docProps/core.xml").decode()
        assert f"<cp:lastModifiedBy>{last}</cp:lastModifiedBy>" in core
        assert "<dc:creator>Someone Else</dc:creator>" in core


def test_values_are_spelled_in_snake_case(tmp_path):
    with xlcraft.open(write(tmp_path / "in.xlsx", SUM)) as book:
        sheet = book["Data"]
        sheet.format(
            "A1",
            font=xlcraft.Font(underline="single_accounting"),
            fill=xlcraft.Fill(pattern="dark_grid", color="#FF0000"),
            border=xlcraft.Border(left="medium_dash_dot"),
            alignment=xlcraft.Alignment(horizontal="center_continuous"),
        )
        fmt = sheet.cell_format("A1")  # reads in snake case too
        assert fmt.font.underline == "single_accounting"
        assert (fmt.fill.pattern, fmt.fill.color) == ("dark_grid", "#FF0000")
        assert fmt.border.left.style == "medium_dash_dot"
        assert fmt.border.right == xlcraft._read.ResolvedSide("none", "automatic")
        assert fmt.alignment.horizontal == "center_continuous"
        plain = sheet.cell_format("Z99")  # every field set, none None
        assert (plain.number_format, plain.font.bold, plain.protection.locked) == (
            "General", False, True,
        )  # fmt: skip
        assert plain.alignment.vertical == "bottom"
        with pytest.raises(ValueError, match="write 'center_continuous'"):
            sheet.format("A2", alignment=xlcraft.Alignment(horizontal="centerContinuous"))  # type: ignore[arg-type]
