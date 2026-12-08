"""Replace All and Find All against Excel's (captures ``replace_all`` and ``replace_more``).

Each case's cells are made as the capture made them, Replace All runs with the case's options
over A1:A10, and every cell is compared as saved: its type, formula, value and quote prefix.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from capture import find_look_in as fl
from capture import replace_all as ra
from capture import replace_more as rm

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
SOURCES = {
    ("all", "windows"): CAPTURES / "windows" / "replace_all.tsv",
    ("all", "mac"): CAPTURES / "replace_all_mac.tsv",
    ("more", "windows"): CAPTURES / "windows" / "replace_more.tsv",
    ("more", "mac"): CAPTURES / "replace_more_mac.tsv",
}


def _captured(kind: str, platform: str) -> dict[str, dict[str, list[str]]]:
    out: dict[str, dict[str, list[str]]] = {}
    for line in SOURCES[kind, platform].read_text(encoding="utf-8").splitlines():
        if line.startswith(("#", "case\t")):
            continue
        case, cell, *rest = line.split("\t")
        out.setdefault(case, {})[cell] = rest
    return out


def _same(kind: str | None) -> str | None:
    return "s" if kind in ("s", "inlineStr") else kind


ALL_CASES = [n for n in ra.CASES if n != "keys_low"]  # keys_low is om_low by keys


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", ALL_CASES)
def test_replace_all_capture(tmp_path: Path, case: str, platform: str) -> None:
    captured = _captured("all", platform).get(case)
    if captured is None:
        pytest.skip(f"not captured on {platform}")
    options = ra.CASES[case]
    out = tmp_path / "out.xlsx"
    with xlcraft.new(platform=platform) as book:
        sheet = book["Sheet1"]
        for ref, text in ra.CELLS:
            sheet.enter(ref, text)
        count = sheet.replace_all(
            options["what"], options["replacement"], range="A1:A10",
            match_case=options["match_case"], match_entire_cell=options["look_at"] == "whole",
        )  # fmt: skip
        book.save(out)
    if platform == "windows":
        assert str(count) == captured["status"][2]
    for line in ra.cells(out)["Sheet1"]:
        ref, kind, formula, value, prefix = line.split("\t")
        want = captured[ref]
        assert (_same(kind), formula, value, prefix) == (_same(want[0]), *want[1:4]), ref


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(rm.CASES))
def test_replace_more_capture(tmp_path: Path, case: str, platform: str) -> None:
    captured = _captured("more", platform)[case]
    options = rm.CASES[case]
    base = tmp_path / "base.xlsx"
    rm.base(base)
    out = tmp_path / "out.xlsx"
    with xlcraft.open(base, platform=platform) as book:
        count = book[case].replace_all(
            options["what"], options["replacement"], range="A1:A10",
            match_entire_cell=options["look_at"] == "whole",
        )  # fmt: skip
        book.save(out)
    assert captured["status"][0] == f"ok {count}" or platform == "mac"
    for line in rm.cells(out)[case]:
        ref, kind, formula, value, _, prefix = line.split("\t")
        want = captured[ref]
        assert (_same(kind), formula, value, prefix) == (
            _same(want[0]), want[1], want[2], want[4]
        ), ref  # fmt: skip


def test_find_all_lists_what_replace_changes(tmp_path: Path) -> None:
    base = tmp_path / "base.xlsx"
    rm.base(base)
    with xlcraft.open(base) as book:
        assert book["question"].find_all("L?w") == ["A2", "A8"]
        assert book["greedy"].find_all("a*b", range="A1:A10") == ["A1"]
        assert book["comma"].find_all(",") == []
        assert book["comma"].find_all("3/5/2025", match_entire_cell=True) == ["A5"]
        assert book["comma"].find_all("low", match_case=True) == []
        assert book.find_all("~*")[:2] == [("greedy", "A3"), ("question", "A3")]
        with pytest.raises(ValueError, match="empty"):
            book["comma"].find_all("")


def test_refusals_change_nothing(tmp_path: Path) -> None:
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.enter("A1", "=SUM(1,2)")
        sheet.enter("A2", "SUM")
        sheet.set_array_formula("B1:B2", "=A1:A2")
        with pytest.raises(xlcraft.RefusedError) as raised:
            sheet.replace_all("SUM(", "SUM((")
        assert raised.value.code == "replace.formula"
        assert sheet.formula("A1") == "=SUM(1,2)"
        with pytest.raises(xlcraft.RefusedError) as raised:
            sheet.replace_all("A1", "A3", range="B1:B2")
        assert raised.value.code == "replace.array"


def test_workbook_replace_all_counts_every_sheet(tmp_path: Path) -> None:
    base = tmp_path / "base.xlsx"
    rm.base(base)
    with xlcraft.open(base) as book:
        assert book.replace_all("Low", "High", match_entire_cell=True) == len(rm.CASES)
        assert book["boolean"].value("A8") == "High"


def _find_captured(platform: str) -> dict[str, list[str]]:
    path = CAPTURES / (
        "windows/find_look_in.tsv" if platform == "windows" else "find_look_in_mac.tsv"
    )
    out: dict[str, list[str]] = {}
    for line in path.read_text(encoding="utf-8").splitlines()[2:]:
        search, _, found = line.split("\t")
        out.setdefault(search, []).append(found)
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("search", list(fl.SEARCHES))
def test_find_look_in_capture(tmp_path: Path, search: str, platform: str) -> None:
    what, look_in, _ = fl.SEARCHES[search]
    presses = _find_captured(platform)[search]
    base = tmp_path / "find.xlsx"
    fl.base(base)
    with xlcraft.open(base, platform=platform) as book:
        found = book["Find"].find_all(what, look_in=look_in)  # type: ignore[arg-type]
    if presses[0] in ("A1", "none") or presses[0].startswith("error"):
        assert found == []  # nothing found: the selection stays on A1, or the Mac's find errs
    else:
        cycle = (
            presses[: presses.index(presses[0], 1)] if presses.count(presses[0]) > 1 else presses
        )
        assert found == cycle


def test_a_protected_sheet_refuses_locked_cells(tmp_path: Path) -> None:
    with xlcraft.new() as book:
        sheet = book["Sheet1"]
        sheet.enter("A1", "Low")
        sheet.protect()
        with pytest.raises(xlcraft.RefusedError) as raised:
            sheet.replace_all("Low", "High")
        assert raised.value.code == "protection.locked"
        assert sheet.value("A1") == "Low"
        assert sheet.find_all("Low") == ["A1"]
