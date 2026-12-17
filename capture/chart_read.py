"""What a saved workbook's charts hold, as rows of text: a helper of the chart captures.

``rows(path)`` gives, for each chart part (in the order of the part names), its sheet and drawing
object, a digest of the part, and for each series each data source: its kind (``numRef``,
``strRef``, ``multiLvlStrRef``, ``numLit``, ``strLit``), the reference text, the cache's
``formatCode`` and ``ptCount``, and every point written (index, its own ``formatCode`` if any, its
value), level by level for a multi-level cache; then the chart's ``plotVisOnly``,
``dispBlanksAs`` and ``c:pivotSource``, titles read from cells, and the extensions a series or
the chart carries, by their ``uri``. Read with the standard library only (zip, ElementTree),
nothing of the package under test.
"""

from __future__ import annotations

import hashlib
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
_SOURCES = ("tx", "cat", "val", "xVal", "yVal", "bubbleSize")
_KINDS = ("numRef", "strRef", "multiLvlStrRef", "numLit", "strLit")


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _points(cache: ET.Element) -> list[str]:
    out = []
    for pt in cache.iter():
        if _local(pt.tag) != "pt":
            continue
        v = next((e.text or "" for e in pt if _local(e.tag) == "v"), "")
        fmt = pt.get("formatCode")
        out.append(f"{pt.get('idx')}{'' if fmt is None else '|' + fmt}={v}")
    return out


def _source(element: ET.Element) -> list[str]:
    kind = next((e for e in element if _local(e.tag) in _KINDS), None)
    if kind is None:  # a name typed as text: c:tx/c:v
        v = next((e.text or "" for e in element if _local(e.tag) == "v"), None)
        return [f"text\t{v}"] if v is not None else ["none"]
    name = _local(kind.tag)
    f = next((e.text or "" for e in kind if _local(e.tag) == "f"), "")
    out = [f"{name}\tf\t{f}"]
    if name in ("numLit", "strLit"):
        holder, label = kind, name
    else:
        holder = next((e for e in kind if _local(e.tag).endswith("Cache")), None)
        if holder is None:
            return [*out, "no cache"]
        label = _local(holder.tag)
    fmt = next((e.text or "" for e in holder if _local(e.tag) == "formatCode"), None)
    count = next((e.get("val") for e in holder if _local(e.tag) == "ptCount"), None)
    out.append(f"{label}\tformatCode={fmt}\tptCount={count}")
    levels = [e for e in holder if _local(e.tag) == "lvl"]
    if levels:
        out += [f"lvl{k}\t" + " ".join(_points(lvl)) for k, lvl in enumerate(levels)]
    else:
        out.append("pts\t" + " ".join(_points(holder)))
    return out


def _targets(z: zipfile.ZipFile, rels: str, folder: str) -> dict[str, str]:
    """A part's relationships to ``folder`` (``drawings``, ``charts``): id to target's file name."""
    out = {}
    for rel in re.findall(rb"<Relationship\b[^>]*>", z.read(rels)):
        rid = re.search(rb'\bId="([^"]+)"', rel)
        target = re.search(rb'\bTarget="(?:\.\./|/xl/)' + folder.encode() + rb'/([^"]+)"', rel)
        if rid and target:
            out[rid.group(1).decode()] = target.group(1).decode()
    return out


def _owners(z: zipfile.ZipFile) -> dict[str, str]:
    """Each chart part's sheet part and drawing object name."""
    names = set(z.namelist())
    holder = {}
    for sheet in sorted(
        n for n in names if re.fullmatch(r"xl/(worksheets|chartsheets)/\w+\.xml", n)
    ):
        rels = sheet.replace("sheets/", "sheets/_rels/") + ".rels"
        if rels in names:
            for target in _targets(z, rels, "drawings").values():
                holder["xl/drawings/" + target] = sheet.removeprefix("xl/")
    out: dict[str, str] = {}
    for drawing, sheet in holder.items():
        rels = drawing.replace("drawings/", "drawings/_rels/") + ".rels"
        if rels not in names:
            continue
        charts = _targets(z, rels, "charts")
        xml = z.read(drawing).decode("utf-8")
        for frame in re.findall(r"<(?:\w+:)?graphicFrame\b.*?</(?:\w+:)?graphicFrame>", xml, re.S):
            name = re.search(r'<(?:\w+:)?cNvPr [^>]*name="([^"]*)"', frame)
            rid = re.search(r'<(?:\w+:)?chart [^>]*r:id="([^"]+)"', frame)
            if name and rid and rid.group(1) in charts:
                out["xl/charts/" + charts[rid.group(1)]] = f"{sheet}:{name.group(1)}"
    return out


def rows(path: Path) -> list[str]:
    out = []
    with zipfile.ZipFile(path) as z:
        owners = _owners(z)
        for part in sorted(n for n in z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n)):
            data = z.read(part)
            root = ET.fromstring(data)
            head = f"{part}\t{owners.get(part, '')}"
            out.append(f"{head}\tsha256\t{hashlib.sha256(data).hexdigest()[:16]}")
            for e in root.iter():
                tag = _local(e.tag)
                if tag in ("plotVisOnly", "dispBlanksAs"):
                    out.append(f"{head}\t{tag}\t{e.get('val')}")
                if tag == "pivotSource":
                    name = next((x.text for x in e if _local(x.tag) == "name"), "")
                    out.append(f"{head}\tpivotSource\t{name}")
            for k, title in enumerate(root.iter(f"{C}title")):
                tx = next((e for e in title if _local(e.tag) == "tx"), None)
                if tx is not None and any(_local(e.tag) == "strRef" for e in tx):
                    out += [f"{head}\ttitle{k}\ttx\t{line}" for line in _source(tx)]
            for k, ser in enumerate(root.iter(f"{C}ser")):
                for element in ser:
                    tag = _local(element.tag)
                    if tag in _SOURCES:
                        for line in _source(element):
                            out.append(f"{head}\tser{k}\t{tag}\t{line}")
                    if tag == "extLst":
                        for ext in element:
                            out.append(
                                f"{head}\tser{k}\text\t{ext.get('uri')}\t"
                                + re.sub(r"\s+", " ", ET.tostring(ext, encoding="unicode"))[:400]
                            )
            for ext in (
                e
                for e in root.iter()
                if _local(e.tag) == "ext" and e.get("uri", "").startswith("{02D57815")
            ):
                out.append(
                    f"{head}\tchart-ext\t{ext.get('uri')}\t"
                    + re.sub(r"\s+", " ", ET.tostring(ext, encoding="unicode"))[:600]
                )
        out += [f"part\t{n}" for n in sorted(z.namelist())]
    return out
