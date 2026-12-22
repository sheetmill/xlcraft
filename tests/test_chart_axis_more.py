"""A radar chart's axes deleted, and a date axis's number format (capture chart_axis_more).

Excel inserts each chart, then deletes the axis or gives the date axis ``d-mmm``, which it stores
as ``d\\-mmm``; each chart part is recorded whole, both platforms.
"""

from __future__ import annotations

import difflib
import re
import zipfile
from pathlib import Path

import pytest
from capture.chart_axis_more import CASES
from capture.chart_kinds_insert import BASE, unescaped

import xlcraft
from xlcraft import ChartAxis

CAPTURES = Path(__file__).parent / "captures"
_RANDOM = re.compile(r'((?:axId|crossAx) val=")\d+"|(uniqueId val=")\{[^"]*\}"')
_DELETED = {
    "radar_delete_category": {"category_axis": ChartAxis(deleted=True)},
    "radar_delete_value": {"value_axis": ChartAxis(deleted=True)},
    "radar_delete_both": {"category_axis": ChartAxis(deleted=True),
                          "value_axis": ChartAxis(deleted=True)},
}  # fmt: skip
_FORMATTED = {"column": "A36:C40", "line": "A36:C40", "area": "A36:C40", "stock": "A77:D81"}


def _excel(folder: str) -> dict[str, str]:
    name = "chart_axis_more.tsv" if folder else "chart_axis_more_mac.tsv"
    out = {}
    for line in (CAPTURES / folder / name).read_text("utf-8").splitlines():
        part = line.split("\t", 4)
        if len(part) == 5 and part[1] == "xml":
            out[part[0]] = unescaped(part[4])
    assert set(out) == set(CASES)
    return out


def _diff(ours: str, theirs: str) -> list[str]:
    def lines(xml: str) -> list[str]:
        return re.sub(r"(<[^/])", r"\n\1", _RANDOM.sub(lambda m: (m[1] or m[2]) + '#"', xml)).split(
            "\n"
        )

    return [d for d in difflib.unified_diff(lines(ours), lines(theirs), lineterm="", n=0)
            if d[:1] in "+-" and d[:3] not in ("+++", "---")]  # fmt: skip


def _part(path: Path) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read("xl/charts/chart1.xml").decode()


@pytest.mark.parametrize(("folder", "platform"), [("windows", "windows"), ("", "mac")])
@pytest.mark.parametrize("changed", [False, True])
def test_a_radar_chart_s_axes_are_deleted_as_excel_deletes_them(
    folder: str, platform: str, changed: bool, tmp_path: Path
) -> None:
    """By add_chart's axis arguments, and by change_chart on the chart once added."""
    excel = _excel(folder)
    for case, given in _DELETED.items():
        out = tmp_path / f"{case}.xlsx"
        with xlcraft.open(CAPTURES / BASE, platform=platform) as book:  # type: ignore[arg-type]
            sheet = book["Data"]
            if changed:
                name = sheet.add_chart("K2", "radar", "A1:C8")
                sheet.change_chart(name, **given)  # type: ignore[arg-type]
            else:
                sheet.add_chart("K2", "radar", "A1:C8", **given)  # type: ignore[arg-type]
            book.save(out)
            (view,) = book.charts
        assert _diff(_part(out), excel[case]) == [], case
        for argument in given:
            assert getattr(view, argument).deleted, (case, argument)


@pytest.mark.parametrize(("folder", "platform"), [("windows", "windows"), ("", "mac")])
def test_a_date_axis_takes_a_number_format_as_excel_gives_it(
    folder: str, platform: str, tmp_path: Path
) -> None:
    """Given in Excel's own spelling (``d\\-mmm``), the part is Excel's; given as typed
    (``d-mmm``), it is written as given (CAPTURING.md, "Known deviations")."""
    excel = _excel(folder)
    for kind, cells in _FORMATTED.items():
        for given in ("d\\-mmm", "d-mmm"):
            out = tmp_path / f"{kind}.xlsx"
            with xlcraft.open(CAPTURES / BASE, platform=platform) as book:  # type: ignore[arg-type]
                sheet = book["Data"]
                name = sheet.add_chart("K2", kind, cells)
                sheet.change_chart(name, category_axis=ChartAxis(number_format=given))
                book.save(out)
                (view,) = book.charts
            assert view.category_axis is not None
            assert view.category_axis.number_format == given
            spelled = [] if given == "d\\-mmm" else [
                '-<c:numFmt formatCode="d-mmm" sourceLinked="0"/>',
                '+<c:numFmt formatCode="d\\-mmm" sourceLinked="0"/>',
            ]  # fmt: skip
            assert _diff(_part(out), excel[f"{kind}_date_format"]) == spelled, (kind, given)


def test_what_no_capture_shows_of_these_axes_stays_refused() -> None:
    with xlcraft.open(CAPTURES / BASE) as book:
        sheet = book["Data"]
        with pytest.raises(xlcraft.UnsupportedError, match="change_chart once"):
            sheet.add_chart("K2", "column", "A36:C40",
                            category_axis=ChartAxis(number_format="d-mmm"))  # fmt: skip
        radar = sheet.add_chart("K2", "radar", "A1:C8", category_axis=ChartAxis(deleted=True))
        with pytest.raises(xlcraft.UnsupportedError, match="deleted=False"):
            sheet.change_chart(radar, category_axis=ChartAxis(deleted=False))
        sheet.change_chart(radar, value_axis=ChartAxis(deleted=False))  # shown already: nothing
        text = sheet.add_chart("K20", "column", "A1:C8")  # a text axis
        with pytest.raises(xlcraft.UnsupportedError, match="number_format"):
            sheet.change_chart(text, category_axis=ChartAxis(number_format="0.0"))
        with pytest.raises(xlcraft.UnsupportedError):
            sheet.change_chart(radar, category_axis=ChartAxis(number_format="0.0"))
        for kind, cells in (("area", "A1:C8"), ("doughnut", "A50:A55")):
            with pytest.raises((xlcraft.UnsupportedError, ValueError)):
                sheet.add_chart("K40", kind, cells, category_axis=ChartAxis(deleted=True))
        assert len(book.charts) == 2
