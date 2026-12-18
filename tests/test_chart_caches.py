"""Charts' caches at a save: written again where an edit reaches them, kept everywhere else."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import xlcraft

# Excel's save of a workbook with charts on S, Other and a chart sheet, every cache Excel's own
BASE = Path(__file__).parent / "captures" / "windows" / "chart_structure_excel.xlsx"


def _parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist() if n.startswith("xl/charts/")}


def _values(path: Path, part: str) -> list[list[str]]:
    data = _parts(path)[part].decode()
    caches = re.findall(r"<c:val>.*?</c:val>", data, re.S)
    return [re.findall(r"<c:v>([^<]*)</c:v>", c) for c in caches]


def test_an_edit_of_a_cell_a_series_reads_writes_its_cache_again(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE) as book:
        book["S"].set("B3", 99)
        book.save(out)
    before, after = _values(BASE, "xl/charts/chart1.xml"), _values(out, "xl/charts/chart1.xml")
    assert before[0][1] == "2"
    assert after[0] == [before[0][0], "99", *before[0][2:]]
    assert after[1] == before[1]  # the other series reads column C


def test_an_edit_no_series_reads_keeps_every_chart_part(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE) as book:
        book["S"].set("Z99", 1)
        book.save(out)
    assert _parts(out) == _parts(BASE)


def test_a_series_read_through_a_defined_name_keeps_its_cache(tmp_path):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    with zipfile.ZipFile(BASE) as z:
        parts = {i.filename: z.read(i) for i in z.infolist()}
    chart = parts["xl/charts/chart1.xml"].decode()
    assert chart.count("<c:f>S!$B$2:$B$10</c:f>") == 1
    parts["xl/charts/chart1.xml"] = chart.replace(
        "<c:f>S!$B$2:$B$10</c:f>", "<c:f>Book!North</c:f>"
    ).encode()
    workbook = parts["xl/workbook.xml"].decode()
    named = '<definedNames><definedName name="North">S!$B$2:$B$10</definedName></definedNames>'
    if "<definedNames>" in workbook:
        workbook = workbook.replace("<definedNames>", named.removesuffix("</definedNames>"))
    else:
        workbook = workbook.replace("</sheets>", "</sheets>" + named)
    parts["xl/workbook.xml"] = workbook.encode()
    with zipfile.ZipFile(base, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    said: list[xlcraft.Notice] = []
    with xlcraft.open(base, on_notice=said.append) as book:
        book["S"].set("B3", 99)
        book.save(out)
    assert _values(out, "xl/charts/chart1.xml")[0] == _values(base, "xl/charts/chart1.xml")[0]
    kept = [n for n in said if n.code == "chart.cache_kept"]
    assert len(kept) == 1
    assert kept[0].sheet == "S"
    assert kept[0].outcome == "kept"
    assert "Chart 1" in kept[0].message


def test_a_pivot_charts_caches_are_left_to_its_table(tmp_path):
    """A refresh changes the cells it reads; Excel writes its caches without the grand total row
    and names it Total (capture pivot_chart_refresh), which xlcraft does not write yet."""
    base = Path(__file__).parent / "captures" / "windows" / "pivot_chart_refresh_excel.xlsx"
    out = tmp_path / "out.xlsx"
    with xlcraft.open(base, on_notice="ignore") as book:
        book["Data"].set("A2", "Central")
        book.refresh_pivots()
        book.save(out)
    assert _parts(out) == _parts(base)
