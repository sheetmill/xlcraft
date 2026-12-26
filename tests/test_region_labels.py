"""Texts typed into the dialog of a pivot table's label filter in Germany: ``region_labels``.

Each filter is given to xlcraft as a person types it, and the file's filter and the rows kept are
compared with Excel's, on both platforms.
"""

from __future__ import annotations

import datetime as dt
import re
from pathlib import Path

import pytest
import xlio
from capture.region_edits import TYPED_IN, TYPED_LABELS, held
from xlformat import RegionalSettings

import xlcraft
from xlcraft import PivotField, PivotFilter

CAPTURES = Path(__file__).parent / "captures"
PATHS = {
    "windows": CAPTURES / "windows" / "region_labels.tsv",
    "mac": CAPTURES / "region_labels_mac.tsv",
}
GERMANY = RegionalSettings("de-DE")
NOW = dt.datetime(2026, 12, 25, 9)

REFRESHED = "a text that reads as a value in en-US is written as a refresh writes it, that value"
# what Excel does otherwise (CAPTURING.md, "Known deviations"), by case and platform
DIFFERS = {
    **{(case, p): REFRESHED for p in PATHS
       for case in ("digits_10", "dated_4", "dated_7", "dated_8", "dated_10", "mixed_4")},
    ("plain_1", "windows"): "equals by a text is the form of the object model, a text shown",
    ("plain_12", "mac"): "a label comparison between two symbols, refused",
    ("plain_15", "mac"): "1/2 is a half to a refresh, and the second of January to the dialog",
}  # fmt: skip
# the filter's text is compared with a number's en-US text: gone with xlrecalc's own capture of
# the labels in Germany, and these with it
WAITS = {
    "windows": ("plain_9", "worded_1", "worded_2", "worded_3", "digits_1", "digits_2", "digits_3",
                "digits_6", "digits_7", "digits_8", "digits_9", "dated_11", "mixed_7"),
    "mac": ("plain_1", "plain_2", "plain_3", "plain_4", "plain_5", "plain_6", "plain_7", "plain_9",
            "plain_14", "worded_1", "worded_2", "worded_3", "digits_1", "digits_2", "digits_3",
            "digits_4", "digits_5", "digits_6", "digits_7", "digits_9", "dated_11", "mixed_7"),
}  # fmt: skip


def recorded(platform: str) -> dict[str, list[list[str]]]:
    out: dict[str, list[list[str]]] = {}
    for line in PATHS[platform].read_text(encoding="utf-8").split("\n"):
        row = line.split("\t")
        if row[0] in TYPED_LABELS:
            out.setdefault(row[0], []).append(row[1:])
    return out


RECORDED = {p: recorded(p) for p in PATHS}


def filters_of(rows: list[list[str]], sheet: str) -> str:
    """The ``filters`` of the sheet's pivot table."""
    (part,) = [
        r[2] for r in rows if r[1].startswith("xl/pivotTables/") and f' name="{sheet}"' in r[2]
    ]
    found = re.search("<filters .*</filters>", part)
    return found[0] if found else ""


def labels_of(rows: list[list[str]], sheet: str) -> list[str]:
    return [r[2] for r in rows if r[0] == "cell" and r[1].startswith(f"{sheet}!A")]


def cases() -> list[object]:
    out: list[object] = []
    for platform in PATHS:
        for case, (_, kind, *_) in TYPED_LABELS.items():
            if platform == "mac" and kind == "label_not_between":
                continue  # the Mac's filter window has no such comparison
            why = DIFFERS.get((case, platform))
            if case in WAITS[platform]:
                why = "xlrecalc shows a number's en-US text"
            marks = pytest.mark.xfail(reason=why, strict=True) if why else ()
            out.append(pytest.param(case, platform, marks=marks))
    return out


@pytest.mark.parametrize(("case", "platform"), cases())
def test_a_text_is_read_as_the_dialog_reads_it(case: str, platform: str, tmp_path: Path) -> None:
    sheet, kind, *texts = TYPED_LABELS[case]
    path = tmp_path / "made.xlsx"
    with xlcraft.open(TYPED_IN.base, platform=platform, regional_settings=GERMANY, now=NOW) as book:
        given = PivotFilter(kind, *texts)  # type: ignore[arg-type]
        book[sheet].change_pivot_field(sheet, "Item", filters=[given])
        book.save(path)
    ours = [x.split("\t")[1:] for x in held(case, path, TYPED_IN)]
    excel = RECORDED[platform][case]
    assert filters_of(excel, sheet)
    assert filters_of(ours, sheet) == filters_of(excel, sheet)
    assert labels_of(ours, sheet) == labels_of(excel, sheet)


ROWS = [["Item", "Amount"], [0.5, 1], [1.5, 2], [2.5, 4]]


def criterion(given: PivotFilter, settings: RegionalSettings | None, path: Path) -> list[str]:
    """What the file of a new pivot table holds: the text given, and what is tested."""
    with xlcraft.new(regional_settings=settings, now=NOW) as book:
        book["Sheet1"].set_values("A1", ROWS)
        book["Sheet1"].add_pivot_table(
            "Sheet1!A1:B4", "E3", rows=[PivotField("Item", filters=(given,))],
            values=[("Amount", "sum")], name="Made",
        )  # fmt: skip
        book.save(path)
    with xlio.open(path) as read:
        (f,) = read["Sheet1"].pivot_tables[0].filters
    assert f.auto_filter is not None
    return [str(f.value1), *(c.value or "" for c in f.auto_filter.columns[0].custom)]


def test_a_new_table_s_filters_are_read_alike(tmp_path: Path) -> None:
    path = tmp_path / "made.xlsx"
    comma = PivotFilter("label_greater_than", "1,5")
    assert criterion(comma, GERMANY, path) == ["1,5", "1.5"]
    # a number is the same number everywhere, compared or looked for in the text shown
    number = PivotFilter("label_greater_than", 1.5)
    part = PivotFilter("label_contains", 1.5)
    assert criterion(number, GERMANY, path) == criterion(number, None, path) == ["1.5", "1.5"]
    assert criterion(part, GERMANY, path) == ["1,5", "*1,5*"]
    assert criterion(part, None, path) == ["1.5", "*1.5*"]
    day = PivotFilter("label_begins_with", dt.date(2024, 5, 1))
    assert criterion(day, GERMANY, path) == ["01.05.2024", "01.05.2024*"]
    assert criterion(day, None, path) == ["5/1/2024", "5/1/2024*"]
