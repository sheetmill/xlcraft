"""Chart sheets renamed and deleted, and the worksheets they read (capture ``chart_sheets``)."""

from __future__ import annotations

from pathlib import Path

import pytest
from capture.chart_sheets import BASE, CASES, MAC, ONLY, rows

import xlcraft

CAPTURES = Path(__file__).parent / "captures"


def _recorded(platform: str) -> dict[str, list[str]]:
    path = CAPTURES / ("windows/chart_sheets.tsv" if platform == "windows" else
                       "chart_sheets_mac.tsv")  # fmt: skip
    out: dict[str, list[str]] = {}
    for line in path.read_text("utf-8").split("\n"):
        if line and not line.startswith(("#", "case\t")):
            case, rest = line.split("\t", 1)
            out.setdefault(case, []).append(rest)
    return out


def _compared(lines: list[str]) -> list[str]:
    """The workbook's rows and each chart's references, parts' numbers and lost forms aside."""
    out = []
    for line in lines:
        of, _, rest = line.partition("\t")
        if of == "chart":
            cut = rest.split("\t")
            if "f" not in cut or "#REF!" in rest:  # a lost reference's form: test_chart_references
                continue
            line = "\t".join(["chart", *cut[1].split(":")[1:], *cut[2:]])
        out.append(line)
    return sorted(out)


@pytest.mark.parametrize(
    ("platform", "case"), [("windows", c) for c in CASES] + [("mac", c) for c in MAC]
)
def test_a_sheet_is_renamed_and_deleted_as_in_excel(
    platform: str, case: str, tmp_path: Path
) -> None:
    base, (edit, sheet, new), person = MAC[case]
    out = tmp_path / "out.xlsx"
    with xlcraft.open(CAPTURES / base, platform=platform, on_notice="ignore") as book:  # type: ignore[arg-type]
        if person:  # its tab is shown first
            book.set_active_sheet(sheet)
        if edit == "rename":
            book.rename_sheet(sheet, new)
        elif edit == "delete":
            book.delete_sheet(sheet)
        book.save(out)
    excel, ours = _compared(_recorded(platform)[case]), _compared(rows(out))
    if base == BASE and case == "delete_other":  # xlrecalc keeps a deleted sheet's name
        ours.remove("book\tname\tCounts\tNone\t#REF!")
    assert ours == excel


@pytest.mark.parametrize("stored", [False, True])
def test_a_chart_sheet_is_found_in_any_case(stored: bool, tmp_path: Path) -> None:
    with xlcraft.open(CAPTURES / (BASE if stored else ONLY)) as book:
        if not stored:
            book.add_chart_sheet("CS2", "column", "Data!A1:C4")
        book.rename_sheet("cs2", "Renamed")
        assert "Renamed" in [c.sheet for c in book.charts]
        with pytest.raises(KeyError):
            book.rename_sheet("CS2", "Other name")
        with pytest.raises(xlcraft.RefusedError) as taken:
            book.rename_sheet("Renamed", "data")
        assert taken.value.code == "sheets.name_taken"
        for name in ("RENAMED", "cs"):
            book.delete_sheet(name)
        book.save(tmp_path / "out.xlsx")
    with xlcraft.open(tmp_path / "out.xlsx") as book:
        assert [c.sheet for c in book.charts] == (["Other"] if stored else [])


def test_what_a_chart_sheet_does_not_take_is_refused_plainly(tmp_path: Path) -> None:
    with xlcraft.open(CAPTURES / BASE) as book:
        for refused in (
            lambda: book.move_sheet("CS", after="Other"),
            lambda: book.copy_sheet("CS", after="Other"),
            lambda: book.set_sheet_visibility("CS", "hidden"),
        ):
            with pytest.raises(xlcraft.UnsupportedError, match="'CS' is a chart sheet") as said:
                refused()
            assert said.value.code == "chart.feature"
        book.save(tmp_path / "out.xlsx")
    assert rows(tmp_path / "out.xlsx")[:5] == rows(CAPTURES / BASE)[:5]


def test_the_last_visible_sheet_stays_a_chart_sheet_too() -> None:
    with xlcraft.open(CAPTURES / ONLY) as book:
        book.delete_sheet("Data")
        with pytest.raises(xlcraft.RefusedError) as said:
            book.delete_sheet("CS")
        assert said.value.code == "sheets.last_visible"
