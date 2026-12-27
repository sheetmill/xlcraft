"""A currency stays its own in a file edited in one region and then in another.

Excel writes a code beside the currency formats' ids, in the layout of the region it runs in, and a
code in a file wins for every later viewer (xlio's captures ``currency_ids_de`` and
``currency_ids_en``, both platforms).
"""

import re
import zipfile
from pathlib import Path

import pytest
from xlformat import RegionalSettings

import xlcraft
from xlcraft import PivotValue

GERMANY = RegionalSettings("de-DE")
PLATFORMS = ("windows", "mac")


def codes(path: Path) -> dict[int, str]:
    """The codes the file holds, by id."""
    with zipfile.ZipFile(path) as z:
        styles = z.read("xl/styles.xml").decode()
    found = re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"', styles)
    return {int(n): code.replace("&quot;", '"') for n, code in found}


def texts(path: Path, ref: str, sheet: str = "Sheet1", **options: object) -> list[str]:
    with xlcraft.open(path, **options) as book:  # type: ignore[arg-type]
        return [cell.text.strip() for row in book[sheet].cells(ref) for cell in row]


@pytest.mark.parametrize("platform", PLATFORMS)
def test_euros_are_saved_as_euros(platform: str, tmp_path: Path) -> None:
    path = tmp_path / "euros.xlsx"
    with xlcraft.new(platform=platform, regional_settings=GERMANY) as book:
        book["Sheet1"].enter("A1", "5 €")
        book["Sheet1"].enter("A2", "1,50 €")
        book.save(path)
    assert codes(path)[6] == '#,##0\\ "€";[Red]\\-#,##0\\ "€"'
    assert codes(path)[8] == '#,##0.00\\ "€";[Red]\\-#,##0.00\\ "€"'
    assert texts(path, "A1:A2", platform=platform) == ["5 €", "1.50 €"]
    assert texts(path, "A1:A2", platform=platform, regional_settings=GERMANY) == ["5 €", "1,50 €"]


def test_a_currency_of_its_own_in_an_en_us_region(tmp_path: Path) -> None:
    """Settings of the United States with another currency: its code goes into the file too."""
    path = tmp_path / "francs.xlsx"
    with xlcraft.new(regional_settings=RegionalSettings(currency="CHF")) as book:
        book["Sheet1"].enter("A1", "CHF5")
        book.save(path)
    assert codes(path)[6] == '"CHF"#,##0_);[Red]\\("CHF"#,##0\\)'
    assert texts(path, "A1") == ["CHF5"]


def test_en_us_writes_no_code_another_way(tmp_path: Path) -> None:
    given, left = tmp_path / "given.xlsx", tmp_path / "left.xlsx"
    for path, settings in ((given, RegionalSettings("en-US")), (left, None)):
        with xlcraft.new(regional_settings=settings) as book:
            book["Sheet1"].enter("A1", "$5")
            book.save(path)
    assert codes(given) == codes(left) == {6: '"$"#,##0_);[Red]\\("$"#,##0\\)'}


@pytest.mark.parametrize("platform", PLATFORMS)
def test_each_cell_keeps_its_currency_through_two_regions(platform: str, tmp_path: Path) -> None:
    path = tmp_path / "mixed.xlsx"
    with xlcraft.new(platform=platform) as book:
        book["Sheet1"].enter("A1", "$5")
        book["Sheet1"].enter("B1", "$2.50")
        book.save(path)
    with xlcraft.open(path, platform=platform, regional_settings=GERMANY) as book:
        sheet = book["Sheet1"]
        sheet.enter("A2", "5 €")
        shown = [c.text.strip() for r in sheet.cells("A1:B2") for c in r]
        assert shown == ["$5", "$2,50", "5 €", ""]
        book.save(path)
        sheet.enter("B2", "2,50 €")  # a second edit and save of the same workbook
        book.save(path)
        shown = [c.text.strip() for r in sheet.cells("A1:B2") for c in r]
        assert shown == ["$5", "$2,50", "5 €", "2,50 €"]
    assert texts(path, "A1:B2", platform=platform) == ["$5", "$2.50", "5 €", "2.50 €"]
    with xlcraft.open(path, platform=platform) as book:
        book["Sheet1"].enter("A3", "$5")
        book.save(path)
    assert texts(path, "A1:B3", platform=platform) == ["$5", "$2.50", "5 €", "2.50 €", "$5", ""]
    german = texts(path, "A1:B3", platform=platform, regional_settings=GERMANY)
    assert german == ["$5", "$2,50", "5 €", "2,50 €", "$5", ""]


@pytest.mark.parametrize("platform", PLATFORMS)
def test_styles_and_pivot_tables_keep_their_currency(platform: str, tmp_path: Path) -> None:
    path = tmp_path / "held.xlsx"
    with xlcraft.new(platform=platform) as book:
        sheet = book["Sheet1"]
        sheet.set_values("A1", [["Name", "Paid"], ["a", 1], ["b", 2]])
        sheet.set("D1", 7)
        sheet.apply_style("D1", "Currency")
        sheet.enter("D2", "$5")
        sheet.format("D3", number_format=6)
        sheet.set("D3", 9)
        sheet.add_pivot_table(
            "Sheet1!A1:B3", "F1", rows=["Name"], values=[PivotValue("Paid", "sum", number_format=6)]
        )
        book.save(path)
    held = ["$7.00", "$5", "$9"]
    assert texts(path, "D1:D3", platform=platform) == held
    assert texts(path, "G2:G4", platform=platform) == ["$1", "$2", "$3"]
    with xlcraft.open(path, platform=platform, regional_settings=GERMANY) as book:
        sheet = book["Sheet1"]
        for cell, text in (("I1", "5 €"), ("I2", "1,50 €")):
            sheet.enter(cell, text)
        sheet.set("I3", 4)
        sheet.format("I3", number_format=44)
        book.save(path)
        sheet.set("B2", 10)
        book.refresh_pivots()
        sheet.enter("I4", "6 €")
        book.save(path)
    assert texts(path, "D1:D3", platform=platform) == held
    assert texts(path, "G2:G4", platform=platform) == ["$10", "$2", "$12"]
    assert texts(path, "I1:I4", platform=platform) == ["5 €", "1.50 €", "4.00 €", "6 €"]
