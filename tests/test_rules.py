"""Validation rules in xlio's form, and the refusals of add_data_validation."""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path

import pytest

import xlcraft
from xlcraft import cf, dv
from xlcraft._rules import validation


def test_bounds_take_the_file_form():
    made = validation(
        dv.Date("between", dt.date(2026, 1, 1), dt.date(2026, 12, 31)), date1904=False
    )
    assert (made.type, made.operator, made.formula1, made.formula2) == (
        "date", "between", "46023", "46387"
    )  # fmt: skip
    made = validation(dv.Time("greater_than", dt.time(12)), date1904=False)
    assert (made.operator, made.formula1, made.formula2) == ("greaterThan", "0.5", None)
    made = validation(dv.Decimal("less_than_or_equal", "=$B$1"), date1904=False)
    assert (made.type, made.operator, made.formula1) == ("decimal", "lessThanOrEqual", "$B$1")
    assert validation(dv.TextLength("equal", 3), date1904=False).type == "textLength"


def test_lists_and_custom_formulas():
    made = validation(dv.List(["Open", 'Say "hi"'], in_cell_dropdown=False), date1904=False)
    assert (made.formula1, made.show_drop_down) == ('"Open,Say ""hi"""', True)
    assert validation(dv.List("=$A$1:$A$5"), date1904=False).formula1 == "$A$1:$A$5"
    made = validation(dv.Custom("=Other!A1>0"), date1904=False)
    assert (made.type, made.formula1, made.extension) == ("custom", "Other!A1>0", True)
    assert not validation(dv.Custom('=A1<>"x!"'), date1904=False).extension


@pytest.mark.parametrize(
    "rule",
    [
        dv.WholeNumber("between", 1),
        dv.WholeNumber("greater_than", 1, 2),
        dv.WholeNumber("equal", 1.5),
        dv.WholeNumber("equal", "A1"),
        dv.Decimal("equal", True),
        dv.Decimal("equal", float("nan")),
        dv.Date("equal", dt.time(1)),
        dv.List(["a,b"]),
        dv.List([]),
        dv.List(["x" * 256]),
        dv.Custom("A1>0"),
        dv.Custom("=A1>0", input_title="t" * 33),
        dv.Custom("=A1>0", error_message="m" * 226),
    ],
)
def test_what_the_dialog_refuses_is_refused(rule):
    with pytest.raises(ValueError):  # noqa: PT011 (one message per refusal)
        validation(rule, date1904=False)


def test_a_rule_added_in_the_same_edit_is_cut_too(tmp_path):
    book = xlcraft.new()
    sheet = book["Sheet1"]
    sheet.add_data_validation("B2:B5", dv.WholeNumber("between", 1, 5))
    sheet.add_data_validation("A5:C5", dv.Custom("=A5>0"))
    with pytest.raises(TypeError):
        sheet.add_data_validation("D1", "whole")  # type: ignore[arg-type]
    out = tmp_path / "dv.xlsx"
    book.save(out)
    with zipfile.ZipFile(out) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    assert re.findall(r"<dataValidation [^>]*sqref=\"([^\"]+)\"", xml) == ["B2:B4", "A5:C5"]


# The dialog's cases of capture cf_dv_dialogs (Windows), each on A1:A6, with xlcraft's rule
CF_CASES = {
    "cf_color_scale_2": cf.ColorScale.two(),
    "cf_color_scale_3": cf.ColorScale.three(),
    "cf_data_bar": cf.DataBar(),
    "cf_icon_set": cf.IconSet(),
    "cf_cell_between": cf.CellIs("between", 2, 4),
    "cf_text": cf.Text("contains", "abc"),
    "cf_dates": cf.DateOccurring("yesterday"),
    "cf_blanks": cf.Blanks(),
    "cf_no_blanks": cf.NoBlanks(),
    "cf_errors": cf.Errors(),
    "cf_no_errors": cf.NoErrors(),
    "cf_top10": cf.Top10(),
    "cf_above_average": cf.AboveAverage(),
    "cf_duplicate": cf.Duplicate(),
    "cf_formula": cf.Formula("=A1>3"),
}
DV_CASES = {
    "dv_whole": dv.WholeNumber("between", 1, 5),
    "dv_decimal": dv.Decimal("between", 1.5, 5.5),
    "dv_list": dv.List(["a", "b", "c"]),
    "dv_date": dv.Date("between", dt.date(2026, 1, 1), dt.date(2026, 12, 31)),
    "dv_time": dv.Time("between", dt.time(9), dt.time(17)),
    "dv_text_length": dv.TextLength("between", 1, 10),
    "dv_custom": dv.Custom("=A1>0"),
}
_ID = re.compile(r"\{[0-9A-F-]{36}\}")


def _dialog_records(platform: str = "windows") -> dict[str, dict[str, str]]:
    out: dict[str, dict[str, str]] = {}
    folder = Path(__file__).parent / "captures"
    path = folder / "windows" / "cf_dv_dialogs.tsv" if platform == "windows" else (
        folder / "cf_dv_dialogs_mac.tsv")  # fmt: skip
    for line in path.read_text("utf-8").splitlines():
        if not line.startswith("#"):
            case, key, *value = line.split("\t")
            if key != "missing":
                out.setdefault(case, {})[key] = _ID.sub("{ID}", value[0])
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", sorted(CF_CASES) + sorted(DV_CASES))
def test_rules_are_the_dialogs(tmp_path, case, platform):
    from capture.cf_dv_dialogs import rules

    records = _dialog_records(platform)
    book = xlcraft.new(platform=platform)
    if case not in records:
        pytest.skip("not saved by the Mac's capture")
    book["Sheet1"].set_values("A1", [[n] for n in range(1, 7)])
    if case in CF_CASES:
        book["Sheet1"].add_conditional_format("A1:A6", CF_CASES[case])
    else:
        book["Sheet1"].add_data_validation("A1:A6", DV_CASES[case])
    out = tmp_path / "cf.xlsx"
    book.save(out)
    ours = {}
    for line in rules(out):
        key, value = line.split("\t")
        ours[key] = _ID.sub("{ID}", value)
    assert ours == records[case]


def test_a_rules_own_format_is_written_as_its_dxf(tmp_path):
    book = xlcraft.new()
    rule = cf.CellIs("greater_than", 3, fill="#FFFF00", font=xlcraft.Font(bold=True))
    book["Sheet1"].add_conditional_format("A1:A6", rule)
    out = tmp_path / "cf.xlsx"
    book.save(out)
    with zipfile.ZipFile(out) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        styles = z.read("xl/styles.xml").decode()
    assert 'dxfId="0"' in sheet
    dxf = re.search(r"<dxfs\b.*?</dxfs>", styles, re.S).group(0)  # type: ignore[union-attr]
    assert "<b/>" in dxf
    assert 'bgColor rgb="FFFFFF00"' in dxf  # a solid fill as Format Cells writes a rule's


_OV_CELLS = {"same_range": "A1:A6", "inside": "A2:A3", "partly_no": "A5:A8", "partly": "A5:A8",
             "two_rules": "A6:C6"}  # fmt: skip


def _overlap_records(platform: str) -> dict[str, list[str]]:
    folder = Path(__file__).parent / "captures"
    path = folder / ("windows/dv_overlap.tsv" if platform == "windows" else "dv_overlap_mac.tsv")
    out = {}
    for line in path.read_text("utf-8").splitlines()[1:]:
        case, *rest = line.split("\t")
        text = rest[-1]
        if (
            case in _OV_CELLS
            and text.startswith("<dataValidations")
            and (platform == "windows" or rest[0] == "saved")
        ):
            out[case] = re.findall(r"<dataValidation .*?</dataValidation>", text)
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_validation_over_validated_cells_is_the_dialogs(tmp_path, platform):
    excel = _overlap_records(platform)
    base = Path(__file__).parent / "captures" / "windows" / "dv_overlap_base.xlsx"
    checked = 0
    for case, rules in excel.items():
        if platform == "windows" and case == "two_rules":
            continue  # the keys never reached the dialog after its question (CAPTURING.md)
        out = tmp_path / f"{case}.xlsx"
        with xlcraft.open(base, platform=platform) as book:
            book["Sheet1"].add_data_validation(_OV_CELLS[case], dv.Decimal("between", 1.5, 5.5))
            book.save(out)
        with zipfile.ZipFile(out) as z:
            xml = z.read("xl/worksheets/sheet1.xml").decode()
        ours = [re.sub(r' xr:uid="[^"]*"', "", r)
                for r in re.findall(r"<dataValidation .*?</dataValidation>", xml)]  # fmt: skip
        if case == "same_range":  # Excel keeps the rule's place; xlcraft writes it last
            assert sorted(ours) == sorted(rules), case
        else:
            assert ours == rules, case
        checked += 1
    assert checked == (3 if platform == "windows" else 4)


def test_clear_data_validation_cuts_every_rule(tmp_path):
    base = Path(__file__).parent / "captures" / "windows" / "dv_overlap_base.xlsx"
    out = tmp_path / "cleared.xlsx"
    with xlcraft.open(base) as book:
        book["Sheet1"].clear_data_validation("A6:C6")
        book.save(out)
    with zipfile.ZipFile(out) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    found = re.findall(r'<dataValidation [^>]*sqref="([^"]+)"', xml)
    assert found == ["A1:A5", "C1:C5"]  # as the Mac's OK cuts them


# xlio's capture sparkline_add (Insert > Sparklines, both platforms), copied: case -> its groups
SPARKLINE_CASES = {
    "line": [("line", "G2:G5", "B2:D5")],
    "column": [("column", "G2:G5", "B2:D5")],
    "win loss": [("win_loss", "G2:G5", "B2:D5")],
    "second group": [("line", "G2:G5", "B2:D5"), ("column", "H2:H5", "B2:D5")],
    "one cell": [("line", "G2", "B2:D2")],
    "other sheet": [("line", "G2:G5", "'Sales data'!B2:D5")],
    "row of locations": [("line", "B7:D7", "B2:D5")],
}
_GROUPS = re.compile(r"<x14:sparklineGroups\b.*?</x14:sparklineGroups>", re.S)
_UID = re.compile(r' xr2:uid="[^"]*"')


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", sorted(SPARKLINE_CASES))
def test_sparklines_are_the_dialogs(tmp_path, case, platform):
    folder = Path(__file__).parent / "captures"
    path = folder / (
        "windows/sparkline_add.tsv" if platform == "windows" else "sparkline_add_mac.tsv"
    )
    excel = next(
        line.split("\t")[3] for line in path.read_text("utf-8").splitlines()
        if line.startswith(f"{case}\tsheet\textLst\t")
    )  # fmt: skip
    book = xlcraft.new(platform=platform)
    book.rename_sheet(book.sheets[0].name, "Data")
    book.create_sheet("Sales data", activate=False)
    for kind, location, data in SPARKLINE_CASES[case]:
        book["Data"].add_sparklines(location, data, kind=kind)
    out = tmp_path / "s.xlsx"
    book.save(out)
    with zipfile.ZipFile(out) as z:
        ours = z.read("xl/worksheets/sheet1.xml").decode()
    want = _UID.sub("", _GROUPS.search(excel).group(0))  # type: ignore[union-attr]
    got = _UID.sub("", _GROUPS.search(ours).group(0))  # type: ignore[union-attr]
    assert got == want


def test_sparklines_refuse_what_the_dialog_refuses():
    sheet = xlcraft.new()["Sheet1"]
    for location, data in (("G2:H5", "B2:D5"), ("G2:G4", "B2:D5"), ("G2", "B2:D5")):
        with pytest.raises(ValueError):  # noqa: PT011 (one message per refusal)
            sheet.add_sparklines(location, data)
    with pytest.raises(ValueError, match="kind"):
        sheet.add_sparklines("G2", "B2:D2", kind="area")  # type: ignore[arg-type]
