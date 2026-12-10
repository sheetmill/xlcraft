"""What a pivot table left as one ``#SPILL!`` cell needed: its extent, as the cell holds it.

Excel draws no table that would cover a filled cell: it shows the error in the table's first cell,
whose rich value says how many rows and columns the table wanted (xlio's capture ``pivot_spill``,
both platforms).
"""

from __future__ import annotations

import io
import re
import zipfile

__all__ = ["extent"]


def _attribute(tag: str, name: str) -> int | None:
    found = re.search(rf'\s{name}="(\d+)"', tag)
    return int(found[1]) if found else None


def extent(data: bytes, part: str, cell: str) -> tuple[int, int] | None:
    """The rows and columns the table blocked at ``cell`` needs; ``None`` where none is said.

    ``part``: the sheet's, in the package ``data``.
    """
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = set(z.namelist())

        def text(name: str) -> str:
            return z.read(name).decode("utf-8") if name in names else ""

        sheet, metadata = text(part.lstrip("/")), text("xl/metadata.xml")
        values = text("xl/richData/rdrichvalue.xml")
        structures = text("xl/richData/rdrichvaluestructure.xml")
    found = re.search(rf'<c\b[^>]*\sr="{cell}"[^>]*>', sheet)
    mark = None if found is None else _attribute(found[0], "vm")
    if not mark:
        return None
    marks = re.search(r"<valueMetadata\b.*?</valueMetadata>", metadata, re.S)
    blocks = re.findall(r"<bk>.*?</bk>", marks[0], re.S) if marks else []
    place = _attribute(blocks[mark - 1], "v") if mark <= len(blocks) else None
    held = [int(i) for i in re.findall(r'<(?:\w+:)?rvb\s+i="(\d+)"', metadata)]
    rich = re.findall(r"<rv\b([^>]*)>(.*?)</rv>", values, re.S)
    if place is None or place >= len(held) or held[place] >= len(rich):
        return None
    head, body = rich[held[place]]
    kinds = re.findall(r"<s\b[^>]*>(.*?)</s>", structures, re.S)
    kind = _attribute(head, "s")
    if kind is None or kind >= len(kinds):
        return None
    keys = re.findall(r'<k\b[^>]*\sn="([^"]*)"', kinds[kind])
    said = dict(zip(keys, re.findall(r"<v>([^<]*)</v>", body), strict=False))
    if "rwOffset" not in said or "colOffset" not in said:
        return None
    return int(said["rwOffset"]) + 1, int(said["colOffset"]) + 1
