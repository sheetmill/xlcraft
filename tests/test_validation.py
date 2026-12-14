"""A typed value judged by the cell's data validation, as Excel's typing judges it."""

from __future__ import annotations

from pathlib import Path

import pytest
from capture import enter_validation as ev
from capture.enter_validation import BASE

import xlcraft
from xlcraft import dv

CAPTURES = Path(__file__).parent / "captures"
PARTS = ("", "_probe", "_more")
PARTS_CASES = {part: ev.PARTS[part][1] for part in PARTS}
# a rule over two areas: Excel's reading of its relative references is not settled yet
UNCHECKED = ("two_areas",)
# Excel's typing completes the text to a list's item: the text is judged as given here, and refused
COMPLETED = {
    "list_inline_2", "list_range_2", "list_range_4", "list_range_9",  # A, A, 2, b
    "_probe list_full_4", "_probe list_full_5", "_probe list_words_2", "_probe list_words_3",
    "_probe list_blank_4",  # 2026: completed on Windows, refused on the Mac
}  # fmt: skip
# passed by both, Excel storing the completed item, here the text as typed (" b")
KEPT_AS_TYPED = {"list_spaces_1", "_probe list_inline_2"}


def recording(part: str, platform: str) -> Path:
    if platform == "windows":
        return CAPTURES / "windows" / f"enter_validation{part}.tsv"
    return CAPTURES / f"enter_validation{part}_mac.tsv"


def recorded(part: str, platform: str) -> dict[str, tuple[bool, str]]:
    """Each case: whether Excel showed a box, and the cell afterwards."""
    out: dict[str, tuple[bool, str]] = {}
    boxed: dict[str, bool] = {}
    for line in recording(part, platform).read_text(encoding="utf-8").splitlines()[1:]:
        case, k, said = line.split("\t", 2)
        if k:
            boxed[case] = "\tbox " in f"\t{said}"
        else:
            out[case] = (boxed[case], said)
    return out


@pytest.mark.parametrize(
    ("part", "platform", "case"),
    [(part, p, c) for part in PARTS for p in ("windows", "mac") for c in PARTS_CASES[part]],
)
def test_as_excel(part: str, platform: str, case: str) -> None:
    boxed, after = recorded(part, platform)[case]
    kind, ref, text = PARTS_CASES[part][case][0]
    sheet_name, _, cell = ref.partition("!")
    got: list[xlcraft.Notice] = []
    refused = None
    base = ev._base(part)
    with xlcraft.open(base, platform=platform, on_notice=got.append) as book:  # type: ignore[arg-type]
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
    named = f"{part} {case}".strip()
    if case.startswith(UNCHECKED):
        assert (refused, codes) == (None, ["validation.unchecked"])
        return
    style = {"warning_1": "validation.warning", "information_1": "validation.information"}
    if case in style and not part:
        assert (boxed, refused, codes) == (True, None, [style[case]])
        return
    if named in COMPLETED:
        assert refused == "validation.stop"
        return
    assert (refused == "validation.stop") == boxed, (refused, codes)
    assert codes == []
    if not boxed and named not in KEPT_AS_TYPED:  # what Excel's typing stored
        assert f"{value!r}" + (f" ={formula.lstrip('=')}" if formula else "") == after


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
