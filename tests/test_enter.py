import re
import zipfile

import pytest
import xlio
import xlrecalc

import xlcraft
from tests.workbooks import write
from xlcraft._sheet import text_fields


def _sheet_xml(path):
    with zipfile.ZipFile(path) as z:
        return z.read("xl/worksheets/sheet1.xml").decode()


def _formats(path):
    with xlio.open(path) as book:
        formats = book.styles.cell_formats
        return {
            f"{chr(64 + c.column)}{c.row}": formats[c.style] for c in book.sheet("Data").cells()
        }


def test_enter_converts_as_typed(tmp_path):
    source = write(tmp_path / "in.xlsx", "")
    with xlcraft.open(source) as book:
        sheet = book["Data"]
        sheet.enter_values("A1", [["1"], ["2"], ["3"]])
        for ref, text in [
            ("B1", "=A1:A3"), ("C1", "+1+1"), ("D1", "'=A1"), ("E1", "12/25/2026"),
            ("F1", "50%"), ("G1", "a\nb"), ("H1", "=a1+1"), ("I1", "="), ("J1", "TRUE"),
            ("K1", "#N/A"),
        ]:  # fmt: skip
            sheet.enter(ref, text)
        assert sheet.values("A1:K1") == [
            [1.0, 1.0, 2.0, "=A1", 46381.0, 0.5, "a\nb", 2.0, "=", True,
             xlrecalc.ErrorValue("#N/A")],
        ]  # fmt: skip
        assert sheet.values("B2:B3") == [[2.0], [3.0]]  # the typed range spills
        assert sheet.formula("C1") == "=1+1"
        book.save(tmp_path / "out.xlsx")
    xml = _sheet_xml(tmp_path / "out.xlsx")
    assert '<c r="B1" cm="1"><f t="array" ref="B1:B3">A1:A3</f>' in xml
    assert '<c r="H1"><f>A1+1</f>' in xml  # no dynamic-array marker where none is needed
    formats = _formats(tmp_path / "out.xlsx")
    assert formats["D1"].quote_prefix
    assert formats["E1"].number_format_id == 14
    assert formats["F1"].number_format_id == 9
    assert formats["G1"].alignment is not None
    assert formats["G1"].alignment.wrap_text


def test_enter_follows_the_cells_format(tmp_path):
    source = write(tmp_path / "in.xlsx", "")
    with xlcraft.open(source) as book:
        sheet = book["Data"]
        sheet.format("A1:A3", number_format="@")
        sheet.format("B1", number_format="0%")
        sheet.enter_values("A1", [["=A9"], ["5"], ["'x"]])
        sheet.enter("B1", "50")
        assert sheet.values("A1:B2") == [["=A9", 0.5], ["5", None]]
        assert sheet.formula("A1") is None
        sheet.enter("A3", "plain")  # the mark stays, as Excel keeps it
        assert sheet.cell_format("A3").quote_prefix
        assert sheet.cell_format("A3").number_format_id == 49


def test_a_refused_formula_changes_nothing(tmp_path):
    source = write(tmp_path / "in.xlsx", "")
    with xlcraft.open(source) as book:
        sheet = book["Data"]
        sheet.enter("A1", "keep")
        for text in ("=1+", "=SUM(", "=SUM(A1:A3", "==1", "=IF(1)", "-5-", "+5-"):
            with pytest.raises(xlrecalc.FormulaError):
                sheet.enter("A1", text)
        with pytest.raises(xlrecalc.FormulaError):
            sheet.enter_values("A1", [["changed", "=1+"]])
        assert sheet.values("A1:B1") == [["keep", None]]
        sheet.write_text("A1", "changed\t=1+")  # pasted as its text, as Excel pastes it
        assert sheet.values("A1:B1") == [["changed", "=1+"]]
        with pytest.raises(TypeError):
            sheet.enter("A1", 5)  # type: ignore[arg-type]


def test_write_text_spreads_and_converts_as_pasted(tmp_path):
    source = write(tmp_path / "in.xlsx", "")
    with xlcraft.open(source) as book:
        sheet = book["Data"]
        sheet.set_values("A1", [["old", "old", "old"], [], [], ["old", "old", "old"]])
        sheet.write_text("A1", 'x\t\t\'7\n"a\tb"\t1/2\t=A2\r\n')
        assert sheet.values("A1:C2") == [["x", None, "'7"], ["a\tb", 46024.0, "a\tb"]]
        assert not sheet.cell_format("C1").quote_prefix
        sheet.write_text("A3", 'a\tb\tc\n"x\ny"')  # a rectangle: B4 and C4 emptied
        assert sheet.values("A3:C4") == [["a", "b", "c"], ["x\ny", None, None]]
        assert sheet.cell_format("A4").alignment.wrap_text
        with pytest.raises(ValueError, match="past the sheet"):
            sheet.write_text("XFD1", "a\tb")


@pytest.mark.parametrize(
    ("text", "rows"),
    [
        ("", []),
        ("a", [["a"]]),
        ("a\n", [["a"], [""]]),
        ("a\n\n", [["a"], [""], [""]]),
        ("a\r\n", [["a"]]),
        ("a\r\n\r\n", [["a"], [""]]),
        ("a\r", [["a"]]),
        ("a\tb\r\nc\rd", [["a", "b"], ["c"], ["d"]]),
        ('"a\tb"\tc', [['"a\tb"', "c"]]),
        ('"x\n""y"""\tz', [['"x\n""y"""', "z"]]),
        ('say "hi"\t"x', [['say "hi"', '"x']]),
        ("a\t", [["a", ""]]),
    ],
)
def test_text_fields(text, rows):
    assert text_fields(text) == rows


def test_entered_formulas_with_recalculation_off(tmp_path):
    source = write(tmp_path / "in.xlsx", "")
    with xlcraft.open(source) as book:
        sheet = book["Data"]
        sheet.enter("A1", "=SEQUENCE(3)")
        sheet.enter("B1", "=1+1")
        book.save(tmp_path / "out.xlsx", recalculate="off")
    xml = _sheet_xml(tmp_path / "out.xlsx")
    # each cell's formula by its attributes, in whatever order they are written
    assert _formula(xml, "A1") == (
        {"cm": "1"},
        {"t": "array", "ref": "A1:A3", "aca": "1", "ca": "1"},
        "_xlfn.SEQUENCE(3)",
    )
    assert _formula(xml, "B1") == ({}, {"ca": "1"}, "1+1")


def _formula(xml: str, cell: str) -> tuple[dict[str, str], dict[str, str], str]:
    """A cell's attributes but ``r``, its formula's attributes and the formula's text."""
    found = re.search(rf'<c r="{cell}"([^>]*)><f\b([^>]*)>([^<]*)</f>', xml)
    assert found is not None
    cell_attrs, formula_attrs, text = found.groups()
    return (
        dict(re.findall(r'(\w+)="([^"]*)"', cell_attrs)),
        dict(re.findall(r'(\w+)="([^"]*)"', formula_attrs)),
        text,
    )


@pytest.mark.parametrize(
    ("text", "rows"),
    [("a\n", 1), ("a\n\n", 2), ("a\r\n", 1), ("a\r\n\r\n", 1), ("a\r", 1), ("a", 1)],
)
def test_drop_final_break_drops_one(tmp_path, text, rows):
    with xlcraft.open(write(tmp_path / "in.xlsx", "")) as book:
        sheet = book["Data"]
        sheet.set_values("A1", [["old"]] * 3)
        sheet.write_text("A1", text, drop_final_break=True)
        got = [row[0] for row in sheet.values("A1:A3")]
        assert got == ["a", *[None] * (rows - 1), *["old"] * (3 - rows)]
