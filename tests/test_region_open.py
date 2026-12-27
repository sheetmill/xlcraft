"""Files edited under Germany's, Spain's and Mexico's settings, as Excel opens and shows them.

Captures ``region_open_de``, ``region_open_en``, ``region_open_es`` and ``region_open_mx``.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest
import xlio
from capture.region_open import NAMES, NOW, REGIONS, SUITES, Opened
from xlformat import RegionalSettings

import xlcraft
from xlcraft import _chart_caches
from xlcraft._viewer import Viewer

CAPTURES = Path(__file__).parent / "captures"
PLATFORMS = ("windows", "mac")
REFERENCES = {  # what each chart of the base reads (capture/region_edits.py)
    f"xl/charts/chart{k}.xml": {"cat": f"Data!${c}$2:${c}$6", "val": f"Data!${v}$2:${v}$6"}
    for k, (c, v) in enumerate(("AC", "BD", "EC", "FD", "CC", "DC"), 1)
}
# each recording: the files' suite, and the region Excel opened them in
OPENED = {suite.recording(r): (suite, r) for suite in SUITES.values() for r in suite.retyped}


def settings(region: str) -> RegionalSettings | None:
    tag = REGIONS[region]
    return RegionalSettings(tag) if tag else None


def recorded(platform: str, recording: str) -> list[list[str]]:
    path = (
        CAPTURES / "windows" / f"{recording}.tsv"
        if platform == "windows"
        else CAPTURES / f"{recording}_mac.tsv"
    )
    lines = path.read_text(encoding="utf-8").split("\n")
    return [line.split("\t") for line in lines if line.split("\t")[0] in NAMES]


@pytest.mark.parametrize("recording", OPENED)
@pytest.mark.parametrize("platform", PLATFORMS)
def test_excel_opens_every_file(platform: str, recording: str) -> None:
    """Windows with repairs refused: a file it would repair fails the step."""
    steps = {r[0]: r[3] for r in recorded(platform, recording) if r[1:3] == ["step", "open"]}
    assert steps.keys() == set(NAMES)
    assert not [s for s in steps.values() if s.startswith("error") or s == "refused"]


@pytest.mark.parametrize("name", NAMES)
@pytest.mark.parametrize("recording", OPENED)
@pytest.mark.parametrize("platform", PLATFORMS)
def test_a_cell_shows_what_excel_shows(platform: str, recording: str, name: str) -> None:
    suite, region = OPENED[recording]
    rows = [r for r in recorded(platform, recording) if r[0] == name and r[1] == "text"]
    assert rows
    wrong = []
    with xlcraft.open(
        suite.path(name), platform=platform, regional_settings=settings(region), now=NOW
    ) as book:
        for _, _, where, found in rows:
            text = ast.literal_eval(found)
            if set(text) == {"#"}:  # wider than its column: what a cell shows there, not its text
                continue
            sheet, _, cell = where.partition("!")
            view = book[sheet].cells(cell)[0][0]
            ours = view.text
            if "* " in view.format.number_format:  # Excel fills the column with spaces there
                ours, text = ours.replace(" ", ""), text.replace(" ", "")
            if ours.strip() != text.strip():
                wrong.append((where, ours, text))
    assert wrong == []


# the first chart's labels, dates and a text, in Windows and on the Mac
LABELS = {
    "region_open": ("05.0{m}.2026", "05.0{m}.26", "Mai"),
    "region_open_es": ("05/0{m}/2026", "5/{m}/26", "mayo"),
    "region_open_mx": ("05/0{m}/2026", "05/0{m}/26", "mayo"),
}


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("name", SUITES)
def test_chart_caches_hold_what_excel_s_do(name: str, platform: str) -> None:
    """Every cache Excel writes under the region's settings, dates as labels among them."""
    suite: Opened = SUITES[name]
    region = next(iter(suite.retyped))
    sources: dict[tuple[str, str], dict[str, list[str]]] = {}
    for row in recorded(platform, suite.recording(region)):
        if row[0] == platform and row[1] == "chart" and row[5] in ("cat", "val"):
            sources.setdefault((row[2], row[5]), {})[row[6]] = row[7:]
    assert len(sources) == 12
    cells = _chart_caches.Cells(
        suite.path(platform).read_bytes(), None, Viewer.of(platform, settings(region))
    )
    labels = {}
    for (part, where), found in sources.items():
        kind = "strRef" if "strCache" in found else "numRef"
        data = xlio.ChartData("", kind)
        made = _chart_caches.compute(data, REFERENCES[part][where], cells, visible_only=True)
        assert isinstance(made, xlio.NumCache | xlio.StrCache)
        assert " ".join(f"{p.idx}={p.text}" for p in made.points) == found["pts"][0]
        if isinstance(made, xlio.NumCache):
            assert f"formatCode={made.format_code}" == found["numCache"][0]
        else:
            labels[part] = [p.text for p in made.points]
    date = LABELS[name][platform == "mac"]
    first = [date.format(m=m) for m in range(1, 5)] + [LABELS[name][2]]
    assert labels["xl/charts/chart1.xml"] == first


@pytest.mark.parametrize("recording", OPENED)
@pytest.mark.parametrize("platform", PLATFORMS)
def test_details_of_times_take_excel_s_format(
    platform: str, recording: str, tmp_path: Path
) -> None:
    suite, region = OPENED[recording]
    rows = [r for r in recorded(platform, recording) if r[0] == platform]
    cells = {r[2]: (r[3], r[4]) for r in rows if r[1] == "detail"}
    (column,) = [r[3] for r in rows if r[1] == "detail column" and r[2] == "Start"]
    path = tmp_path / "details.xlsx"
    with xlcraft.open(
        suite.path(platform), platform=platform, regional_settings=settings(region), now=NOW
    ) as book:
        sheet = book[book["Clock"].show_details("F5")]
        views = {f"{c}{r}": sheet.cells(f"{c}{r}")[0][0] for c in "AB" for r in range(1, 5)}
        assert {
            ref: (repr(v.value), str(v.format.number_format_id)) for ref, v in views.items()
        } == cells
        book.save(path)
    with xlio.open(path) as read:
        table = next(t for s in read.sheets for t in s.tables)
        dxf = read.styles.differential_formats[table.columns[1].data_dxf_id or 0]
    assert f"{dxf.number_format_id}:{dxf.number_format}" == column
