"""``Sheet.apply_style`` against Excel's Home > Cell Styles (xlio's captures ``cell_styles``).

Each case of the capture that applies only named styles is made on the capture's base through
``apply_style``, on the capture's platform, and compared with the workbook Excel saved: each
cell's format resolved to its records (font, fill, border, number format, apply flags) with its
style's name and the style's format resolved the same way, the names of ``cellStyles`` in order,
and the number format records a format in use names. Indexes are not compared: Excel orders
added records at its save. The capture's cases that add links or borders are ``set_hyperlink``'s
and ``format``'s.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
BASE = CAPTURES / "style_base.xlsx"
PATHS = {
    "windows": CAPTURES / "windows" / "cell_styles.tsv",
    "mac": CAPTURES / "cell_styles_mac.tsv",
}
LISTS = {"numFmts": "numFmt", "fonts": "font", "fills": "fill", "borders": "border",
         "cellStyleXfs": "xf", "cellXfs": "xf", "cellStyles": "cellStyle"}  # fmt: skip
REFS = [f"{c}{r}" for r in range(1, 5) for c in "ABC"]
# the capture's cases made of styles only: case -> (cell, style) in order
CASES: dict[str, list[tuple[str, str]]] = {
    "good": [("B2", "Good")],
    "note": [("B2", "Note")],
    "heading 1": [("B2", "Heading 1")],
    "title": [("B2", "Title")],
    "accent1 20": [("B2", "20% - Accent1")],
    "comma 0": [("B2", "Comma [0]")],
    "currency": [("B2", "Currency")],
    "percent": [("B2", "Percent")],
    "good on bold": [("A2", "Good")],
    "good on fill": [("A3", "Good")],
    "heading 1 on fill": [("A3", "Heading 1")],
    "currency on number format": [("A1", "Currency")],
    "two styles": [("B2", "Good"), ("C2", "Title")],
    "normal on bold": [("A2", "Normal")],
}
_ATTR = re.compile(r'(\w+)="([^"]*)"')


def _one(text: str) -> str:
    return re.sub(r">\s+<", "><", re.sub(r"\s+", " ", text)).strip()


def _records(data: bytes) -> list[tuple[str, str, str]]:
    """As the capture's ``records``: every record of ``styles.xml`` and the ``s`` of A1:C4."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    out = []
    for name, tag in LISTS.items():
        m = re.search(rf"<{name}\b([^>]*?)(/>|>(.*?)</{name}>)", styles, re.S)
        if m is None:
            continue
        found = re.findall(rf"<{tag}\b[^>]*?/>|<{tag}\b[^>]*?>.*?</{tag}>", m[3] or "", re.S)
        out += [(tag, f"{name} {k}", _one(xml)) for k, xml in enumerate(found)]
    for ref in REFS:
        c = re.search(rf'<c r="{ref}"([^>]*)', sheet)
        s = re.search(r'\bs="(\d+)"', c[1]) if c else None
        out.append(("cell", ref, s[1] if s else ("" if c else "absent")))
    return out


def _captured(path: Path, case: str) -> list[tuple[str, str, str]]:
    rows = []
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith(("#", "case\t")):
            continue
        name, kind, index, xml = line.split("\t")
        if name == case:
            rows.append((kind, index, xml))
    return rows


def _resolved(rows: list[tuple[str, str, str]]) -> dict[str, Any]:
    lists: dict[str, dict[int, str]] = {}
    cells = {}
    for kind, index, xml in rows:
        if " " in index:
            name, k = index.split(" ")
            lists.setdefault(name, {})[int(k)] = xml
        elif kind == "cell" and xml.isdigit():
            cells[index] = int(xml)
    styles = {}
    for record in lists.get("cellStyles", {}).values():
        attrs = dict(_ATTR.findall(record))
        styles[int(attrs["xfId"])] = attrs["name"]

    def parts(xf: str) -> tuple[str, ...]:
        a = dict(_ATTR.findall(xf))
        flags = tuple(sorted(f"{k}={v}" for k, v in a.items() if k.startswith("apply")))
        return (
            lists["fonts"][int(a.get("fontId", "0"))],
            lists["fills"][int(a.get("fillId", "0"))],
            lists["borders"][int(a.get("borderId", "0"))],
            a.get("numFmtId", "0"),
            re.sub(r"<xf\b[^>]*?/?>|</xf>", "", xf),
            *flags,
        )

    out: dict[str, Any] = {}
    for ref, s in cells.items():
        xf = lists["cellXfs"][s]
        style = int(dict(_ATTR.findall(xf)).get("xfId", "0"))
        out[ref] = (parts(xf), styles.get(style), parts(lists["cellStyleXfs"][style]))
    out["cellStyles"] = [
        dict(_ATTR.findall(r))["name"] for _, r in sorted(lists.get("cellStyles", {}).items())
    ]
    used = {dict(_ATTR.findall(lists["cellXfs"][s])).get("numFmtId", "0") for s in cells.values()}
    used |= {dict(_ATTR.findall(xf)).get("numFmtId", "0") for xf in lists["cellStyleXfs"].values()}
    out["numFmts"] = sorted(
        r for r in lists.get("numFmts", {}).values() if dict(_ATTR.findall(r))["numFmtId"] in used
    )
    return out


@pytest.mark.parametrize("platform", list(PATHS))
@pytest.mark.parametrize("case", list(CASES))
def test_apply_style_is_excel_s(tmp_path, case, platform):
    excel = _captured(PATHS[platform], case)
    if any(kind == "refused" for kind, _, _ in excel):
        pytest.skip(f"not captured on {platform}: {case}")
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE, platform=platform) as book:
        for ref, name in CASES[case]:
            book["Data"].apply_style(ref, name)
        book.save(out, recalculate="off")
    assert _resolved(_records(out.read_bytes())) == _resolved(excel)


def test_apply_style_covers_a_range_and_refuses_unknown_names(tmp_path):
    out = tmp_path / "out.xlsx"
    with xlcraft.open(BASE) as book:
        sheet = book["Data"]
        sheet.apply_style("B2:C3", "Good")
        assert {sheet.cell_format(r).fill.color for r in ("B2", "C3")} == {"#C6EFCE"}
        with pytest.raises(KeyError):
            sheet.apply_style("A1", "No such style")
        assert sheet.cell_format("A1").number_format == "#,##0.0"  # unchanged
        with pytest.raises(xlcraft.UnsupportedError) as caught:
            sheet.apply_style("A:XFD", "Good")  # whole columns and rows: test_style_lines
        assert caught.value.code == "format.whole_lines"
        book.save(out, recalculate="off")
