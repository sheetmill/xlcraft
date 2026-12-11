"""Calculated items' solve order, and what else names a calculated field or item:
``pivot_solve_order``.

    uv run python -m capture.pivot_solve_order job OUT_DIR         # the Windows job's folder
    uv run python -m capture.pivot_solve_order record RESULTS      # windows/<suite>.tsv

Excel is driven only by the job. Each case starts from a workbook xlio's capture
``pivot_calc_edits`` kept (``tests/captures/xlio/files/pivot_calc_edits/``: a pivot table ``PT`` of
the sum of Amount at ``Pivot!A3``), makes its edits in a person's dialogs by key presses
(``press_keys``: Calculated Field and Calculated Item, each opened by its name in the search box,
Alt+Q, and Calculated Item Solve Order, by its key tips, Alt, J, T, J, S), and saves a copy, not
refreshed. Each series of keys ends with Escape twice, which closes a dialog Excel keeps open after
a message. Operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
Windows only: Excel for Mac's AppleScript reaches none of the three dialogs.

Recorded per case: each step's status and the titles of the windows that opened, then what
``pivot_import``'s ``driven_records`` reads of the copy (the pivot and slicer parts, the cells).
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
from pathlib import Path
from typing import Any

from capture import archives
from capture.pivot_import import driven_records

ROOT = Path(__file__).resolve().parents[1]
SUITE = "pivot_solve_order"
FILES = archives.folder(ROOT / "tests" / "captures" / "xlio" / "files" / "pivot_calc_edits")
_ESCAPE = [{"key": "escape"}, {"wait": 1}, {"key": "escape"}, {"wait": 1}]


def _open(command: str) -> list[Any]:
    """The dialog ``command`` opens, by its name in the search box."""
    return [
        {"wait": 2}, {"chord": ["alt", "q"]}, {"wait": 3}, command, {"wait": 4}, {"key": "down"},
        {"key": "down"}, {"key": "enter"}, {"wait": 3},
    ]  # fmt: skip


def _edit(command: str, cell: str, name: str, formula: str | None, button: str | None) -> Any:
    """A name and a formula typed in a Calculated Field or Item dialog, and its button pressed."""
    keys = [*_open(command), name, {"wait": 1}]
    if formula is not None:
        keys += [{"key": "tab"}, {"chord": ["ctrl", "a"]}, formula, {"wait": 1}]
    keys += [{"key": "enter"} if button is None else {"chord": ["alt", button]}, {"wait": 2},
             {"key": "enter"}, {"wait": 2}, *_ESCAPE]  # fmt: skip
    return {"op": "press_keys", "sheet": "Pivot", "select": f"Pivot!{cell}", "keys": keys}


def _field(name: str, formula: str | None, button: str | None = None, cell: str = "A4") -> Any:
    return _edit("Calculated Field", cell, name, formula, button)


def _item(name: str, formula: str | None, button: str | None = None, cell: str = "A4") -> Any:
    return _edit("Calculated Item", cell, name, formula, button)


def _order(down: int, button: str, cell: str = "A4") -> Any:
    """The Solve Order dialog: the item ``down`` places below the first moved, and closed."""
    opened = [{"wait": 2}, {"key": "alt"}, {"wait": 1}, "JT", {"wait": 2}, "J", {"wait": 2}, "S",
              {"wait": 3}]  # fmt: skip
    keys = [*opened, {"key": "home"}, *[{"key": "down"}] * down, {"wait": 1},
            {"chord": ["alt", button]}, {"wait": 1}, *_ESCAPE]  # fmt: skip
    return {"op": "press_keys", "sheet": "Pivot", "select": f"Pivot!{cell}", "keys": keys}


# case: the workbook it starts from, its edits
CASES: dict[str, tuple[str, list[Any]]] = {
    # Region's EW, then Half: Half first
    "order_up": ("item_delete_first", [_order(1, "u")]),
    "order_down": ("item_delete_first", [_order(0, "d")]),
    # Region's EW on the columns and Product's AB on the rows, which meet in a cell
    "corner": ("item_add_columns", [_item("EW", "=East*West", cell="B4"),
                                    _item("AB", "=apple+cherry", cell="A5")]),
    "corner_up": ("item_add_columns", [_item("EW", "=East*West", cell="B4"),
                                       _item("AB", "=apple+cherry", cell="A5"),
                                       _order(1, "u", cell="A5")]),
    # a name no field or item has
    "field_unknown": ("field_add", [_field("Twice", "=Nothing*2")]),
    "item_unknown": ("item_add", [_item("EW", "=Nothing+West")]),
    # a field or an item another one's formula names, deleted
    "field_named": ("field_change", [_field("More", "=Twice+1"), _field("Twice", None, "d")]),
    "item_named": ("item_change", [_item("More", "=EW+1"), _item("EW", None, "d")]),
    # a formula changed to name a later one, and itself
    "item_itself": ("item_change", [_item("EW", "=EW+1", "m")]),
    "field_itself": ("field_change", [_field("Twice", "=Twice+1", "m")]),
    # an item a slicer leaves out, added then deleted
    "item_sliced": ("item_add_sliced", [_item("EW", "=East+West"), _item("EW", None, "d")]),
}  # fmt: skip


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-solve-order"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for case, (start, edits) in CASES.items():
        shutil.copyfile(FILES / f"{start}.xlsx", out / "files" / f"{case}.xlsx")
        steps: list[dict[str, Any]] = [{"op": "open"}]
        steps += [{**edit, "id": f"{case}__{k}"} for k, edit in enumerate(edits, start=1)]
        steps += [
            {"op": "save_as", "name": f"{case}.win.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": f"{case}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: calculated items' solve order, and formulas' names gone",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def record(results: Path) -> Path:
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}"
    ]
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for case, (_, edits) in CASES.items():
        for k in range(1, len(edits) + 1):
            step = steps.get(f"{case}__{k}", {})
            titles = [w.get("title") for w in (step.get("result") or {}).get("windows") or ()]
            lines.append(f"{case}\tstep\t{k}\t{step.get('status', 'absent')}\t{titles}")
        saved = results / "artifacts" / f"{case}.win.xlsx"
        found = driven_records(saved.read_bytes()) if saved.exists() else ["absent"]
        lines += [f"{case}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record"])
    parser.add_argument("path")
    args = parser.parse_args()
    if args.action == "job":
        print(job(Path(args.path), dt.datetime.now().strftime("%Y%m%d-%H%M%S")))
    else:
        print(record(Path(args.path)))


if __name__ == "__main__":
    main()
