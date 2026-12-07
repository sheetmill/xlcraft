"""OLE objects and form controls under structural edits: the recorder for ``structure_controls``.

The capture is xlrecalc's (``capture/structure_controls_probe.py`` there, both platforms): on
sheet ``S`` an embedded workbook over B12:D16, a check box over F3:G4 linked to ``$H$3`` and a list
box over F8:G12 listing ``T!$A$1:$A$4``, linked to ``$H$8``; each edit made in Excel on a copy of
the base and recorded by :func:`items`. Its bases (Excel's unedited saves, stripped), records and
the Windows job are copied here unchanged: ``tests/captures/structure_controls_base.xlsx`` and
``structure_controls.tsv`` (Excel for Mac), the same under ``tests/captures/windows/`` with
``structure_controls.job.json``. This module drives no Excel: it reads the records and records
xlcraft's own saves the same way, for ``tests/test_captures.py``.
"""

from __future__ import annotations

import re
import zipfile
from collections import defaultdict
from pathlib import Path, PurePosixPath

_ATTR = re.compile(r'([\w:]+)="([^"]*)"')
_ANCHOR = re.compile(
    r"<(?:\w+:)?(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b([^>]*)>(.*?)</(?:\w+:)?\1>", re.S
)
_MARK = re.compile(
    r"<(?:\w+:)?(from|to)>\s*<(?:\w+:)?col>(\d+)</(?:\w+:)?col>\s*<(?:\w+:)?colOff>(-?\d+)<"
    r".*?<(?:\w+:)?row>(\d+)</(?:\w+:)?row>\s*<(?:\w+:)?rowOff>(-?\d+)<",
    re.S,
)
# Each edit: (id, operation, sheet, range or new name), as the records list them.
EDITS = [
    ("ins_rows_above", "insert_down", "S", "1:1"),
    ("ins_row_ole", "insert_down", "S", "14:14"),
    ("del_row_ole", "delete_up", "S", "14:14"),
    ("del_rows_ole", "delete_up", "S", "11:18"),
    ("ins_col_before", "insert_right", "S", "A:A"),
    ("del_col_ctrl", "delete_left", "S", "F:F"),
    ("ins_col_ctrl", "insert_right", "S", "G:G"),
    ("ins_cells_down", "insert_down", "S", "F2:G2"),
    ("del_link_row", "delete_up", "S", "3:3"),
    ("del_link_col", "delete_left", "S", "H:H"),
    ("ins_list_rows", "insert_down", "T", "2:2"),
    ("rename_t", "rename", "T", "Items"),
    ("delete_t", "delete_sheet", "T", "-"),
]


def _unescape(text: str) -> str:
    for entity, char in (("&quot;", '"'), ("&apos;", "'"), ("&lt;", "<"), ("&gt;", ">")):
        text = text.replace(entity, char)
    return text.replace("&amp;", "&")


def _attrs(text: str) -> dict[str, str]:
    return {k.split(":")[-1]: _unescape(v) for k, v in _ATTR.findall(text)}


def _rels(parts: dict[str, bytes], part: str) -> dict[str, str]:
    p = PurePosixPath(part)
    data = parts.get(str(p.parent / "_rels" / (p.name + ".rels")))
    out: dict[str, str] = {}
    for m in re.finditer(r"<Relationship\b([^>]*)/?>", (data or b"").decode()):
        a = _attrs(m.group(1))
        if a.get("TargetMode") == "External":
            continue
        target = a["Target"]
        path = PurePosixPath(target[1:]) if target.startswith("/") else p.parent / target
        resolved: list[str] = []
        for seg in path.parts:
            if seg == "..":
                resolved.pop()
            elif seg != ".":
                resolved.append(seg)
        out[a["Id"]] = "/".join(resolved)
    return out


def _marks(text: str) -> str:
    return " ".join(f"{m[1]}:{m[2]},{m[3]},{m[4]},{m[5]}" for m in _MARK.finditer(text))


def _anchored(kind: str, name: str, key: str, body: str) -> tuple[str, str, str, str]:
    anchor = re.search(r"<(?:\w+:)?anchor\b([^>]*)>", body)
    mode = ",".join(f"{k}={v}" for k, v in _attrs(anchor.group(1) if anchor else "").items())
    return kind, name, key, f"{mode}|{_marks(body)}"


def items(path: Path) -> list[tuple[str, str, str, str]]:
    """Every object's and control's places: (kind, sheet, key, value), as xlrecalc records them."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    rels = _rels(parts, "xl/workbook.xml")
    sheets = [
        _attrs(m[1]) for m in re.finditer(r"<sheet\b([^>]*)/>", parts["xl/workbook.xml"].decode())
    ]
    out = [("sheets", "-", "order", ",".join(a["name"] for a in sheets))]
    for a in sheets:
        name, part = a["name"], rels[a["id"]]
        xml = parts[part].decode()
        sheet_rels = _rels(parts, part)
        for m in re.finditer(r"<(?:\w+:)?oleObject\b([^>]*)>(.*?)</(?:\w+:)?oleObject>", xml, re.S):
            out.append(_anchored("ole", name, _attrs(m[1]).get("progId", ""), m[2]))
        for m in re.finditer(r"<(?:\w+:)?control\b([^>]*)>(.*?)</(?:\w+:)?control>", xml, re.S):
            ca = _attrs(m[1])
            out.append(_anchored("control", name, ca.get("name", ""), m[2]))
            target = sheet_rels.get(ca.get("id", ""))
            if target in parts:
                found = re.search(r"<formControlPr\b([^>]*)/?>", parts[target].decode())
                pa = _attrs(found[1] if found else "")
                links = ",".join(f"{k}={pa[k]}" for k in ("fmlaLink", "fmlaRange") if k in pa)
                out.append(("control_pr", name, ca.get("name", ""), links))
        for m in re.finditer(r'<(?:\w+:)?drawing\b[^>]*\br:id="([^"]*)"', xml):
            drawing = parts[sheet_rels[m[1]]].decode()
            for k, a2 in enumerate(_ANCHOR.finditer(drawing), 1):
                mode = _attrs(a2[2]).get("editAs", "")
                out.append(("anchor", name, f"{k}:{a2[1]}:{mode}", _marks(a2[3])))
        for m in re.finditer(r'<(?:\w+:)?legacyDrawing\b[^>]*\br:id="([^"]*)"', xml):
            vml = parts[sheet_rels[m[1]]].decode()
            for shape in re.finditer(r"<v:shape\b.*?</v:shape>", vml, re.S):
                kind = re.search(r'ObjectType="(\w+)"', shape[0])
                box = re.search(r"<x:Anchor>\s*(.*?)\s*</x:Anchor>", shape[0], re.S)
                links = [
                    f"{k}={_unescape(v[1])}"
                    for k in ("FmlaLink", "FmlaRange")
                    if (v := re.search(rf"<x:{k}>(.*?)</x:{k}>", shape[0], re.S))
                ]
                value = f"{box[1] if box else ''}|{','.join(links)}"
                out.append(("shape", name, kind[1] if kind else "?", value))
    return out


def records(path: Path) -> dict[str, set[tuple[str, ...]]]:
    """Excel's records, by edit (``none``: the unedited save), without the result lines."""
    out: dict[str, set[tuple[str, ...]]] = defaultdict(set)
    for line in path.read_text("utf-8").splitlines():
        if line and not line.startswith("#"):
            edit, *rest = line.split("\t")
            if rest[0] != "result":
                out[edit].add(tuple(rest))
    return out
