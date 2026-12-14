"""A typed value judged by the cell's data validation, as Excel's typing judges it."""

from __future__ import annotations

from pathlib import Path

import pytest
from capture.enter_validation import BASE, CASES

import xlcraft
from xlcraft import dv

CAPTURES = Path(__file__).parent / "captures"
RECORDINGS = {
    "windows": CAPTURES / "windows" / "enter_validation.tsv",
    "mac": CAPTURES / "enter_validation_mac.tsv",
}
# not judged yet: lists (their typing completes an item, a decision pending) and a custom rule over
# two areas, which Excel measures from the corner of the area holding the cell
UNCHECKED = ("list_", "two_areas")


def recorded(platform: str) -> dict[str, tuple[bool, str]]:
    """Each case: whether Excel showed a box, and the cell afterwards."""
    out: dict[str, tuple[bool, str]] = {}
    boxed: dict[str, bool] = {}
    for line in RECORDINGS[platform].read_text(encoding="utf-8").splitlines()[1:]:
        case, k, said = line.split("\t", 2)
        if k:
            boxed[case] = "\tbox " in f"\t{said}"
        else:
            out[case] = (boxed[case], said)
    return out


@pytest.mark.parametrize(("platform", "case"), [(p, c) for p in RECORDINGS for c in CASES])
def test_as_excel(platform: str, case: str) -> None:
    boxed, after = recorded(platform)[case]
    kind, ref, text = CASES[case][0]
    sheet_name, _, cell = ref.partition("!")
    got: list[xlcraft.Notice] = []
    refused = None
    with xlcraft.open(BASE, platform=platform, on_notice=got.append) as book:  # type: ignore[arg-type]
        sheet = book[sheet_name]
        try:
            if kind == "type":
                sheet.enter(cell, text)
            elif kind == "value":
                sheet.set(cell, float(text))
            else:
                sheet.write_text(cell, text)
        except xlcraft.RefusedError as exc:
            refused = exc.code
        value, formula = sheet.value(cell), sheet.formula(cell)
    codes = [n.code for n in got if n.code.startswith("validation.")]
    if case.startswith(UNCHECKED):
        assert (refused, codes) == (None, ["validation.unchecked"])
        return
    style = {"warning_1": "validation.warning", "information_1": "validation.information"}
    if case in style:
        assert (boxed, refused, codes) == (True, None, [style[case]])
        return
    assert (refused == "validation.stop") == boxed, (refused, codes)
    assert codes == []
    if not boxed:  # what Excel's typing stored
        assert f"{value!r}" + (f" {formula}" if formula else "") == after


def test_a_stop_refuses_with_the_rules_message_and_changes_nothing() -> None:
    with xlcraft.open(BASE) as book:
        sheet = book["V"]
        with pytest.raises(xlcraft.RefusedError) as e:
            sheet.enter("B36", "50")
        assert e.value.code == "validation.stop"
        assert "Too big: From 1 to 10" in str(e.value)
        with pytest.raises(xlcraft.RefusedError) as e:
            sheet.enter_values("B2", [["5"], ["5"], ["5"], ["5"], ["5"], ["5"]])  # B3: not 3 to 7
        assert e.value.cells == ("B3",)
        assert sheet.values("B2:B7") == [[None]] * 6  # the block whole or nothing
        sheet.set("B2", 50)  # the object model's route: not judged
        sheet.write_text("B3", "5")  # a paste: not judged
        assert [sheet.value("B2"), sheet.value("B3")] == [50, 5]


def test_a_rule_added_in_the_session_is_judged() -> None:
    got: list[xlcraft.Notice] = []
    with xlcraft.new(on_notice=got.append) as book:
        sheet = book["Sheet1"]
        sheet.enter("A1", "50")  # no rule yet
        sheet.add_data_validation("A2:A3", dv.WholeNumber("less_than", 10))
        with pytest.raises(xlcraft.RefusedError):
            sheet.enter("A2", "50")
        sheet.add_data_validation("A3", dv.Decimal("less_than", 10, error_style="warning"))
        sheet.enter("A3", "50")
        assert sheet.value("A3") == 50
        assert [(n.code, n.outcome, n.cells) for n in got] == [
            ("validation.warning", "kept", ("A3",))
        ]
        sheet.clear_data_validation("A2")
        sheet.enter("A2", "50")  # the rule is gone


def test_a_rule_over_a_whole_column_is_judged_at_its_cell() -> None:
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.add_data_validation("A:A", dv.Custom("=COUNTIF($A:$A,A1)=1"))
        sheet.enter("A1048576", "x")
        with pytest.raises(xlcraft.RefusedError):
            sheet.enter("A1", "x")  # a second x in the column
