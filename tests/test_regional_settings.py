"""``regional_settings=`` on ``open`` and ``new``: what follows it, and what does not."""

import datetime as dt
from pathlib import Path

import pytest
import xlrecalc
from xlformat import RegionalSettings

import xlcraft
from xlcraft import _pivots
from xlcraft._viewer import EN_US, Viewer

GERMANY = RegionalSettings("de-DE")
PLATFORMS = ("windows", "mac")


@pytest.mark.parametrize("platform", PLATFORMS)
def test_what_is_typed_follows_the_region_and_what_is_set_does_not(platform: str) -> None:
    with xlcraft.new(platform=platform, regional_settings=GERMANY) as book:
        sheet = book["Sheet1"]
        sheet.enter("A1", "1.5")
        sheet.enter("A2", "1,5")
        sheet.enter("A3", "=SUM(1,2)")
        sheet.enter("A4", "=SUM(1;2)")
        sheet.set("B1", 1.5)
        sheet.set("B2", "1,5")
        sheet.set_formula("B3", "=SUM(1,2)")
        assert sheet.cells("A1")[0][0].text == "01. Mai"
        assert [sheet.value(f"A{r}") for r in (2, 3, 4)] == [1.5, 1.2, 3]
        assert sheet.formula("A3") == "=SUM(1.2)"
        assert [sheet.value(f"B{r}") for r in (1, 2, 3)] == [1.5, "1,5", 3]
        sheet.write_text("C1", "2,5\t3.4.2026")
        assert sheet.value("C1") == 2.5
        with pytest.raises(xlrecalc.FormulaError):
            sheet.enter("D1", "=SUM(1.5;2)")


def test_a_text_computed_in_another_region_waits_for_a_recalculation(tmp_path: Path) -> None:
    path = tmp_path / "texts.xlsx"
    with xlcraft.new() as book:
        book["Sheet1"].set_values("A1", [[1.5, None], [2.5, None]])
        book["Sheet1"].set_formula("B1", '=A1&""')
        book["Sheet1"].set_formula("B2", '=A2&""')
        book.save(path)
    with xlcraft.open(path, regional_settings=GERMANY) as book:
        sheet = book["Sheet1"]
        assert [sheet.value("B1"), sheet.value("B2")] == ["1.5", "2.5"]
        sheet.set("A1", 3.5)
        assert [sheet.value("B1"), sheet.value("B2")] == ["3,5", "2.5"]
        book.save(path, recalculate="full")
    with xlcraft.open(path) as book:
        assert book["Sheet1"].value("B2") == "2,5"


def test_settings_may_leave_fields_to_the_platform() -> None:
    for settings in (None, RegionalSettings(), RegionalSettings("en-US")):
        for platform, date in (("windows", "2/1/2026"), ("mac", "2/1/26")):
            with xlcraft.new(platform=platform, regional_settings=settings) as book:
                book["Sheet1"].set("A1", dt.date(2026, 2, 1))
                assert book["Sheet1"].cells("A1")[0][0].text == date
    with xlcraft.new(regional_settings=RegionalSettings(short_date="yyyy-mm-dd")) as book:
        book["Sheet1"].enter("A1", "2026-02-01")
        assert book["Sheet1"].cells("A1")[0][0].text == "2026-02-01"


@pytest.mark.parametrize("platform", PLATFORMS)
def test_a_workbook_tells_the_settings_it_follows(platform: str, tmp_path: Path) -> None:
    path = tmp_path / "told.xlsx"
    given = RegionalSettings("de-DE", currency="CHF")
    with xlcraft.new(platform=platform, regional_settings=given) as book:
        assert book.regional_settings == given.resolve(platform)
        assert book.regional_settings.list_separator == ";"
        with pytest.raises(AttributeError):
            book.regional_settings = given  # type: ignore[misc]
        book.save(path)
    with xlcraft.open(path, platform=platform) as book:  # the file holds no region
        assert book.regional_settings == RegionalSettings().resolve(platform)


@pytest.mark.parametrize("given", ["de-DE", {"region": "de-DE"}, 1])
def test_anything_else_is_refused(given: object, tmp_path: Path) -> None:
    with pytest.raises(TypeError, match=r"must be an xlformat\.RegionalSettings"):
        xlcraft.new(regional_settings=given)  # type: ignore[arg-type]
    with pytest.raises(TypeError, match=r"must be an xlformat\.RegionalSettings"):
        xlcraft.open(tmp_path / "none.xlsx", regional_settings=given)  # type: ignore[arg-type]


def test_a_code_is_a_built_in_format_as_excel_takes_it_in_the_region() -> None:
    """Capture ``region_edits``: ``mmm yy`` is 17 in Germany, ``dd.mm.yyyy`` the file's own."""
    german = Viewer.of("windows", GERMANY)
    assert _pivots._builtin_id("mmm\\ yy", 170, german) == 17
    assert _pivots._builtin_id("dd\\.mm\\.yyyy", 170, german) == 170
    assert _pivots._builtin_id("0.00", 170, german) == 2
    assert _pivots._builtin_id("mmm\\ yy", 170, EN_US) == 170
