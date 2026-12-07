import csv
import io

import xlcraft
from tests.workbooks import SUM, write

ROWS = (
    '<row r="1"><c r="A1"><v>1</v></c><c r="B1" t="inlineStr"><is><t>a\tb</t></is></c></row>'
    '<row r="2" hidden="1"><c r="A2"><v>2</v></c></row>'
    '<row r="3"><c r="A3"><f>SUM(A1:A2)</f><v>3</v></c>'
    '<c r="B3" t="inlineStr"><is><t>say "hi"</t></is></c></row>'
)


def test_reads_see_edits_and_compute(tmp_path):
    with xlcraft.open(write(tmp_path / "in.xlsx", SUM)) as book:
        sheet = book["Data"]
        assert sheet.value("A3") == 3
        sheet.set("A1", 10)
        assert sheet.value("A3") == 12
        assert sheet.values("A1:A3") == [[10.0], [2.0], [12.0]]
        assert sheet.formula("A3") == "=SUM(A1:A2)"
        sheet.format("A1", number_format="0.00")
        assert sheet.texts("A1:A3") == [["10.00"], ["2"], ["12"]]
        assert sheet.cell_format("A1").number_format_id == 2


def test_read_text_as_pythons_csv_writes(tmp_path):
    source = write(tmp_path / "in.xlsx", ROWS)
    with xlcraft.open(source) as book:
        sheet = book["Data"]
        assert sheet.texts("A1:B3")[1] == ["2", ""]  # a hidden row is still read
        # hidden rows included; rows past the last cell left out; quotes as csv.writer's
        assert sheet.read_text("A1:B4") == '1\t"a\tb"\r\n2\t\r\n3\t"say ""hi"""\r\n'
        assert sheet.read_text("A3:B3", text=lambda c: c.formula or c.text) == (
            '=SUM(A1:A2)\t"say ""hi"""\r\n'
        )
        assert sheet.read_text("A3:B3", dialect="excel") == '3,"say ""hi"""\r\n'
    with xlcraft.open(source, platform="mac") as book:
        assert book["Data"].read_text("A1:A1") == "1\r\n"


def test_cells_are_read_only_views(tmp_path):
    import dataclasses

    import pytest

    with xlcraft.open(write(tmp_path / "in.xlsx", SUM)) as book:
        cell = book["Data"].cells("A3")[0][0]
        assert (cell.value, cell.formula, cell.text) == (3.0, "=SUM(A1:A2)", "3")
        with pytest.raises(dataclasses.FrozenInstanceError):
            cell.value = 4  # type: ignore[misc]


def test_quotes_doubled_inside_a_quoted_field(tmp_path):
    rows = (
        '<row r="1"><c r="A1" t="inlineStr"><is><t>a\t"b</t></is></c></row>'
        '<row r="2"><c r="A2" t="inlineStr"><is><t>x\n"y"</t></is></c></row>'
    )
    with xlcraft.open(write(tmp_path / "in.xlsx", rows)) as book:
        sheet = book["Data"]
        assert sheet.read_text("A1") == '"a\t""b"\r\n'
        assert sheet.read_text("A2") == '"x\n""y"""\r\n'


def test_csv_as_pythons_csv_writer(tmp_path):
    source = write(tmp_path / "in.xlsx", "")
    with xlcraft.open(source) as book:
        sheet = book["Data"]
        row = ["a,b", 'say "hi"', 'a,"b"', '"q"', "x\ny", " lead", "日本"]
        sheet.set_values("A1", [row])
        expected = io.StringIO()
        csv.writer(expected).writerow(row)
        assert sheet.read_text("A1:G1", dialect="excel") == expected.getvalue()
        assert expected.getvalue() == '"a,b","say ""hi""","a,""b""","""q""","x\ny", lead,日本\r\n'


def test_read_text_leaves_hidden_lines_out_when_asked(tmp_path):
    source = write(tmp_path / "in.xlsx", ROWS)
    with xlcraft.open(source) as book:
        sheet = book["Data"]
        sheet.hide_columns("B")
        assert sheet.read_text("A1:B3", include_hidden=False) == "1\r\n3\r\n"


def test_read_text_takes_a_csv_dialect(tmp_path):
    class Semicolons(csv.excel):
        delimiter = ";"
        lineterminator = "\n"

    with xlcraft.open(write(tmp_path / "in.xlsx", SUM)) as book:
        sheet = book["Data"]
        assert sheet.read_text("A1:A3", dialect=Semicolons) == "1\n2\n3\n"
        assert sheet.read_text("A1:A2", dialect=Semicolons()) == "1\n2\n"
        import pytest

        with pytest.raises(ValueError, match=r"csv\.Dialect"):
            sheet.read_text("A1", dialect="unix")  # type: ignore[arg-type]
