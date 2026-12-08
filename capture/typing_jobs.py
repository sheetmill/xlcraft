"""Text entered into cells by three routes, as job manifests for Excel for Windows.

    uv run python -m capture.typing_jobs cases                  # list the inputs, touching nothing
    uv run python -m capture.typing_jobs jobs DIR --route paste # write a job directory under DIR
    uv run python -m capture.typing_jobs record RESULTS --route keys  # windows/typing_keys.tsv

Routes: ``keys`` types each input into its cell by keystrokes, in edit mode (a line break by
Alt+Enter, a tab pasted while editing); ``script`` sets it through the object model, as
``Range.Formula2`` does; ``paste`` pastes it at the cell outside edit mode, where tabs and line
breaks spread it over cells. The inputs are ``entry_probe``'s, plus texts that only edit mode can
hold. Each input has a row of its own with two empty rows below it, in a column for its target
format with an empty column beside it, so a paste that spreads cannot reach another input. Each
job saves a copy of its workbook, read for what the cells store.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
from dataclasses import dataclass
from pathlib import Path

import xlio

from capture.entry_probe import FORMATTED, GENERAL
from capture.excel import ROOT, escape

# target -> (column, number format or None)
TARGETS = {
    "general": ("A", None),
    "text": ("C", "@"),
    "fixed2": ("E", "0.00"),
    "date": ("G", "m/d/yyyy"),
    "percent": ("I", "0%"),
}
# Texts that only edit mode can hold, or that differ between typing and pasting. In ``text``, a
# line feed is a line break typed in the cell and a tab is a tab pasted while editing it.
EXTRA = [
    '"abc"', "'007", "=A1:A3", 'say "hi"', '"x', "abc\n", "a\n\nb", '"a\tb"',
]  # fmt: skip
EXTRA_FORMATTED = {"fixed2": ["12/25/2026"], "date": ["12/25/2026 13:45"]}
ROUTES = ("keys", "script", "paste")
# Not typed: Excel may answer these with its formula-error message box, which holds a typing job
# until a person closes it.
NOT_TYPED = {"=", "+", "-", "@abc"}


@dataclass(frozen=True)
class Input:
    key: str
    target: str
    text: str
    ref: str


def inputs() -> list[Input]:
    pairs = [("general", t) for t in [*GENERAL, *EXTRA]]
    for target, texts in FORMATTED.items():
        pairs += [(target, t) for t in [*texts, *EXTRA_FORMATTED.get(target, [])]]
    out = []
    for index, (target, text) in enumerate(pairs):
        row = 2 + 3 * index
        out.append(Input(f"i{index:03d}", target, text, f"{TARGETS[target][0]}{row}"))
    return out


def key_items(text: str) -> list[object]:
    """``text`` as typed in edit mode: a line feed by Alt+Enter, a tab pasted, then Enter."""
    items: list[object] = []
    for part in re.split(r"(\n|\t)", text):
        if part == "\n":
            items.append({"key": "alt_enter"})
        elif part == "\t":
            items.append({"paste": "\t"})
        elif part:
            items.append(part)
    items.append({"key": "enter"})
    return items


def job(route: str, stamp: str, only: set[str] | None = None) -> dict[str, object]:
    """The manifest for one route; ``only`` keeps the inputs with those keys."""
    steps: list[dict[str, object]] = [{"op": "new_workbook"}]
    for column, code in TARGETS.values():
        if code is not None:
            steps.append({"op": "format", "range": f"{column}:{column}", "number_format": code})
    for item in inputs():
        if (only is not None and item.key not in only) or (
            route == "keys" and item.text in NOT_TYPED
        ):
            continue
        if route == "keys":
            steps.append({"op": "type_keys", "id": item.key, "range": item.ref,
                          "text": key_items(item.text)})  # fmt: skip
        elif route == "script":
            steps.append(
                {"op": "set_text", "id": item.key, "range": item.ref, "text": [[item.text]]}
            )
        else:
            steps.append({"op": "paste_text", "id": item.key, "range": item.ref, "text": item.text})
    steps.append({"op": "save_as", "name": f"typing_{route}.xlsx", "format": "xlsx"})
    return {
        "schema": 1,
        "job_id": f"xlcraft-{stamp}-typing-{route}",
        "package": "xlcraft",
        "purpose": f"xlcraft typing capture, route {route}: entry inputs entered cell by cell",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": [{"steps": steps}],
    }


FIELDS = ("formula2", "value", "number_format", "prefix", "type", "quote_prefix", "wrap", "spread")


def read(result_dir: Path) -> list[str]:
    """A route's capture lines from a job's result: per input, what Excel stored."""
    result = json.loads((result_dir / "result.json").read_text(encoding="utf-8"))
    steps = {s.get("id"): s for s in result["workbooks"][0]["steps"]}
    copy = next((result_dir / "artifacts").glob("*.xlsx"))
    build = result["environment"]["excel"]["build"]
    lines = [f"# capture/typing_jobs.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {build}"]  # fmt: skip
    lines.append("key\ttarget\tinput\t" + "\t".join(FIELDS))
    with xlio.open(copy) as book:
        styles = book.styles
        cells = {(c.row, c.column): c for c in book.sheet(0).cells()}
        for item in inputs():
            step = steps.get(item.key)
            if step is None or step.get("status") != "ok":
                status = "absent" if step is None else str(step.get("status"))
                lines.append("\t".join([item.key, item.target, escape(item.text), status]))
                continue
            grid = step["result"]["cells"]
            first = grid[0][0]
            spread = sum(1 for row in grid for c in row if c["value2"].get("t") != "empty")
            col = ord(item.ref[0]) - ord("A") + 1
            cell = cells.get((int(item.ref[1:]), col))
            fmt = styles.cell_formats[cell.style] if cell is not None else None
            value = first["value2"]
            stored = value.get("v", value.get("repr", ""))  # a number's is its repr
            fields = [
                escape(first["formula2"]),
                escape(f"{value.get('t')}:{stored}"),
                escape(first["number_format"]), first["prefix"],
                "blank" if cell is None else str(cell.type),
                "" if fmt is None else str(int(fmt.quote_prefix)),
                "" if fmt is None or fmt.alignment is None else str(int(fmt.alignment.wrap_text)),
                str(spread),
            ]  # fmt: skip
            lines.append("\t".join([item.key, item.target, escape(item.text), *fields]))
    return lines


def compare(paths: list[Path]) -> None:
    """Print, per input, every field where the routes' captures differ from the first."""
    tables = []
    for path in paths:
        rows = [ln.split("\t") for ln in path.read_text(encoding="utf-8").splitlines()]
        head = rows[1]
        tables.append({r[0]: dict(zip(head, r, strict=False)) for r in rows[2:]})
    base, names = tables[0], [p.stem for p in paths]
    count = 0
    for key, row in base.items():
        for name, other in zip(names[1:], tables[1:], strict=True):
            theirs = other.get(key, {})
            diff = [f"{f}: {row.get(f, '')!r} / {theirs.get(f, '')!r}" for f in FIELDS
                    if row.get(f, "") != theirs.get(f, "")]  # fmt: skip
            if diff:
                count += 1
                print(
                    f"{key} {row['target']} {row['input']!r} [{names[0]} / {name}] "
                    + "; ".join(diff)
                )
    print(f"{count} differences")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["cases", "jobs", "record", "compare"])
    parser.add_argument("dir", nargs="*", type=Path)
    parser.add_argument("--route", choices=ROUTES)
    parser.add_argument("--only", help="comma-separated input keys (a rerun of some inputs)")
    args = parser.parse_args()
    if args.action == "cases":
        for item in inputs():
            print(item.key, item.target, item.ref, json.dumps(item.text), sep="\t")
        print(f"{len(inputs())} inputs")
        return
    if args.action == "record":
        if len(args.dir) != 1 or args.route is None:
            parser.error("record needs one result DIR and --route")
        out = ROOT / "tests" / "captures" / "windows" / f"typing_{args.route}.tsv"
        out.write_text("\n".join(read(args.dir[0])) + "\n", encoding="utf-8")
        print(out.relative_to(ROOT))
        return
    if args.action == "compare":
        compare(args.dir)
        return
    if len(args.dir) != 1 or args.route is None:
        parser.error("jobs needs DIR and --route")
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    manifest = job(args.route, stamp, set(args.only.split(",")) if args.only else None)
    out = args.dir[0] / str(manifest["job_id"])
    (out / "files").mkdir(parents=True)  # the job's input files: none, the workbook is new
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    print(out)


if __name__ == "__main__":
    main()
