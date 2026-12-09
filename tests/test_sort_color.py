"""``sort_range`` by cell color, font color and icon against Excel's (capture ``sort_color``).

Each case sorts the capture's own list through xlcraft, on a workbook built as the capture's,
and the rows, the sheet's sort state and the formats its color keys refer to are compared with
Excel's, both platforms. A key's ``ref`` is left aside, as in ``test_sort_moves`` (Excel writes
the cell given; xlcraft the column's first sorted cell). A color key's ``dxfId`` is compared by
the format it names (Excel numbers its dxfs at the save, from the last sheet back); a font
color's format by its color (xlio writes a font's flags only when set: see CAPTURING.md).
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture import sort_color

import xlcraft

CAPTURES = Path(__file__).parent / "captures"
PATHS = {"windows": CAPTURES / "windows" / "sort_color.tsv", "mac": CAPTURES / "sort_color_mac.tsv"}


def _key(cell: str, on: str, what: object, descending: bool) -> xlcraft.SortKey:
    column = re.sub(r"\d", "", cell)
    if on == "values":
        return xlcraft.SortKey(column, descending=descending)
    if on == "icon":
        assert isinstance(what, tuple)
        return xlcraft.SortKey(column, by="icon", icon=what, descending=descending)
    assert what == sort_color.RED
    return xlcraft.SortKey(column, by=on, color="#FF0000", descending=descending)  # type: ignore[arg-type]


def _dxfs(text: str) -> list[str]:
    return re.findall(r"<dxf>.*?</dxf>|<dxf/>", text)


def _resolved(lines: list[str], dxfs: list[str]) -> list[str]:
    out = []
    for line in lines:
        line = re.sub(r' xmlns:xlrd2="[^"]*"', "", line)
        line = re.sub(r'(<sortCondition\b[^>]*?) ref="[^"]*"', r"\1", line)

        def named(m: re.Match[str]) -> str:
            dxf = dxfs[int(m[1])]
            font = re.search(r"<font>.*?(<color [^>]*/>).*?</font>", dxf)
            return f' dxf="{font[1] if font else dxf}"'

        out.append(re.sub(r' dxfId="(\d+)"', named, line))
    return out


def _excel(platform: str) -> tuple[dict[str, list[str]], list[str]]:
    cases: dict[str, list[str]] = {}
    dxfs: list[str] = []
    for line in PATHS[platform].read_text(encoding="utf-8").splitlines():
        name, _, rest = line.partition("\t")
        if name == "book":
            dxfs = _dxfs(rest)
        elif name in sort_color.CASES and not rest.startswith("status"):
            cases.setdefault(name, []).append(rest)
    return cases, dxfs


@pytest.mark.parametrize("platform", list(PATHS))
def test_sorts_by_color_and_icon_are_excel_s(tmp_path, platform):
    base = tmp_path / "base.xlsx"
    sort_color.base(base)
    with xlcraft.open(base, platform=platform) as book:
        for name, keys in sort_color.CASES.items():
            book[name].sort_range("A1:C7", [_key(*k) for k in keys], header=True)
        book.save(tmp_path / "out.xlsx")
    ours = sort_color.states(tmp_path / "out.xlsx")
    our_dxfs = _dxfs(sort_color.dxfs(tmp_path / "out.xlsx"))
    excel, excel_dxfs = _excel(platform)
    for name in sort_color.CASES:
        assert _resolved(ours[name], our_dxfs) == _resolved(excel[name], excel_dxfs), name
    assert len(our_dxfs) == len(excel_dxfs)  # one per color key, none shared


def test_key_arguments_are_checked():
    for kwargs, match in (
        ({"by": "cell_color"}, "takes a color"),
        ({"by": "cell_color", "color": "red"}, "not a color"),
        ({"by": "icon", "icon": ("3Arrows", 4)}, "icons 1 to 3"),
        ({"by": "icon", "icon": ("NoSuchSet", 1)}, "not an icon set"),
        ({"color": "#FF0000"}, "no color or icon"),
        ({"by": "font_color", "color": "#FF0000", "custom_list": ["a"]}, "custom list"),
    ):
        with pytest.raises(ValueError, match=match):
            xlcraft.SortKey("B", **kwargs)  # type: ignore[arg-type]


def test_uncaptured_color_keys_are_refused_before_any_change(tmp_path):
    base = tmp_path / "base.xlsx"
    sort_color.base(base)
    with xlcraft.open(base) as book:
        sheet = book["cell_top"]
        for keys, kwargs in (
            ([xlcraft.SortKey(2, by="cell_color", color="#FF0000")], {"by_columns": True}),
            ([xlcraft.SortKey("B", by="cell_color", color=xlcraft.ThemeColor(4))], {}),
        ):
            with pytest.raises(xlcraft.UnsupportedError) as caught:
                sheet.sort_range("A1:C7", keys, header=True, **kwargs)
            assert caught.value.code == "sort.color_key"
        book.save(tmp_path / "out.xlsx")
    assert sort_color.states(tmp_path / "out.xlsx") == sort_color.states(base)
