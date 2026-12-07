"""What Excel writes for a hyperlink it adds to a cell: ``link_accept``.

    uv run python -m capture.link_accept job OUT_DIR       # the Windows job's folder
    uv run python -m capture.link_accept record RESULTS    # tests/captures/windows/link_accept.tsv

Non-interactive; Excel is driven only by the job. A new workbook with a second sheet and a text
and a number in some cells; links added by the object model (the job format's
``add_hyperlink``: ``Hyperlinks.Add``, then ``ScreenTip`` and ``TextToDisplay``) on an empty
cell, a text and a number, with and without a text to display, to a place in the workbook, with
a tooltip; and by a person's keys (Ctrl+K, an e-mail address typed, Enter) on an empty cell and
on a text. Recorded per case: the cell as saved, its text, its ``<hyperlink>`` (its revision id
aside),
the relationship's target, and the cell's format with the named style it uses.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

URL = "https://example.com/"
MAIL = "mailto:someone@example.com"
# case -> (cell, op's fields, or None for the keys' route with the address)
CASES: dict[str, tuple[str, dict[str, str]]] = {
    "url_empty": ("B2", {"address": URL}),
    "url_text": ("B3", {"address": URL, "text_to_display": "Site"}),
    "url_on_text": ("B4", {"address": URL}),
    "url_on_number": ("B5", {"address": URL}),
    "text_over_text": ("B9", {"address": URL, "text_to_display": "new"}),
    "place_empty": ("B6", {"sub_address": "Sheet2!A1"}),
    "tip": ("B7", {"address": URL, "screen_tip": "Go there", "text_to_display": "Tip"}),
    "keys_empty": ("B10", {"keys": MAIL}),
    "keys_on_text": ("B11", {"keys": MAIL}),
}
VALUES = {"B4": "keep", "B5": "42", "B9": "old", "B11": "mine"}


def job(stamp: str) -> dict[str, Any]:
    steps: list[dict[str, Any]] = [
        {"op": "new_workbook"},
        {"op": "add_sheet", "name": "Sheet2", "after": "Sheet1"},
    ]
    steps += [{"op": "set_text", "range": f"Sheet1!{c}", "text": [[v]]} for c, v in VALUES.items()]
    for name, (cell, fields) in CASES.items():
        if "keys" in fields:
            keys: list[Any] = [{"chord": ["ctrl", "k"]}, {"wait": 2}, fields["keys"], {"wait": 1},
                               {"key": "enter"}, {"wait": 2}]  # fmt: skip
            steps.append({"op": "press_keys", "id": name, "sheet": "Sheet1",
                          "select": f"Sheet1!{cell}", "keys": keys})  # fmt: skip
        else:
            steps.append({"op": "add_hyperlink", "id": name, "range": f"Sheet1!{cell}", **fields})
    steps.append({"op": "save_as", "name": "links.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-links",
        "package": "xlcraft",
        "purpose": "xlcraft hyperlinks: what Excel writes for a link it adds, by both routes",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


def _one(text: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r' xr:uid="[^"]*"', "", text)).strip()


def _text_of(cell: str, strings: list[str]) -> str:
    value = re.search(r"<v>(.*?)</v>", cell)
    if value is None:
        return "-"
    return strings[int(value.group(1))] if ' t="s"' in cell else value.group(1)


def links(path: Path) -> dict[str, list[str]]:
    """Each case's records: its cell, link, target, format and style, in the saved workbook."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n).decode("utf-8", "replace") for n in z.namelist() if n.endswith(
            (".xml", ".rels"))}  # fmt: skip
    sheet = parts["xl/worksheets/sheet1.xml"]
    rels = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"',
                           parts.get("xl/worksheets/_rels/sheet1.xml.rels", "")))  # fmt: skip
    styles = parts["xl/styles.xml"]
    strings = [re.sub(r"<[^>]+>", "", si) for si in re.findall(
        r"<si>(.*?)</si>", parts.get("xl/sharedStrings.xml", ""), re.S)]  # fmt: skip
    xfs = re.findall(
        r"<xf\b[^>]*?(?:/>|>.*?</xf>)",
        re.search(r"<cellXfs\b.*?</cellXfs>", styles, re.S).group(0),
        re.S,
    )  # type: ignore[union-attr]
    named = {m[1]: m[0] for m in re.findall(r'<cellStyle name="([^"]+)" xfId="(\d+)"', styles)}
    out: dict[str, list[str]] = {}
    for name, (cell, _) in CASES.items():
        c = re.search(rf'<c r="{cell}"[^>]*?(?:/>|>.*?</c>)', sheet, re.S)
        link = re.search(rf'<hyperlink ref="{cell}"[^>]*/>', sheet)
        rid = re.search(r'r:id="([^"]+)"', link.group(0)) if link else None
        s = re.search(r' s="(\d+)"', c.group(0)) if c else None
        xf = xfs[int(s.group(1))] if s else xfs[0]
        style = named.get(re.search(r'xfId="(\d+)"', xf).group(1) if "xfId" in xf else "0", "?")  # type: ignore[union-attr]
        out[name] = [
            f"cell\t{_one(c.group(0)) if c else '-'}",
            f"text\t{_text_of(c.group(0), strings) if c else '-'}",
            f"link\t{_one(link.group(0)) if link else '-'}",
            f"target\t{rels.get(rid.group(1), '-') if rid else '-'}",
            f"format\t{_one(xf)}",
            f"style\t{style}",
        ]
    return out


def record(results: Path) -> Path:
    from capture.excel import ROOT

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/link_accept.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    path = results / "artifacts" / "links.xlsx"
    for name, rows in links(path).items():
        lines += [f"{name}\t{row}" for row in rows]
    target = ROOT / "tests" / "captures" / "windows" / "link_accept.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac_record(build: Path) -> Path:
    """The Mac twin's records (``capture/cf_dv_mac.py links``, the Mac's object model)."""
    from capture.excel import ROOT

    lines = ["# capture/cf_dv_mac.py links; Excel for Mac 16.115, make new hyperlink"]
    for name, rows in links(build / "links_mac.xlsx").items():
        lines += [f"{name}\t{row}" for row in rows]
    target = ROOT / "tests" / "captures" / "link_accept_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record", "mac-record"])
    parser.add_argument("path")
    args = parser.parse_args()
    if args.action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(write_job(Path(args.path), job(stamp), []))
    elif args.action == "mac-record":
        print(mac_record(Path(args.path)))
    else:
        print(record(Path(args.path)))


if __name__ == "__main__":
    main()
