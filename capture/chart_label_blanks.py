"""Insert > Chart's data rule over labels and names with blank cells among them, both platforms.

    uv run python -m capture.chart_label_blanks base        # the two bases, into tests/captures/
    uv run python -m capture.chart_label_blanks job DIR     # Windows job: every case
    uv run python -m capture.chart_label_blanks mac         # drive Excel for Mac
    uv run python -m capture.chart_label_blanks record PLATFORM RESULTS
    (``base-more``, ``job-more`` and so on: the second suite, ``MORE``; ``-corners``: the third)

The base (built with xlcraft): sheet ``Data`` holds one block a range (``BLOCKS``): two series of
four rows under a row of names, beside a column of labels, with one or more of those cells blank,
a formula giving an empty text, a number, a date, a logical or an error; some blocks along rows.
Each range is selected and given to Insert > Chart as a column chart and as a scatter chart, as
``capture/chart_data_rule.py`` gives its own (the ribbon's key tips on Windows, the Insert menu on
the Mac). The second base holds a column chart of a full block on a sheet of its own, ``Held``:
the ``data_`` cases give it another range, by Select Data on Windows (typed into its field) and
by the object model's ``set source data`` on the Mac, as ``capture/chart_change.py`` does.
The second suite (``MORE``, ``chart_label_blanks_more``) asks what the first left open: two columns
of labels and two rows of names, a blank corner that reaches further, which cells decide, what a
scatter chart takes as its x values, and whether the direction follows the range or the cells
left of it; its charts held run down columns (``data_``) and along rows (``data_rows_``).
The third (``CORNERS``) has a blank corner in every range.
``capture.chart_read`` records every chart part as saved. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture.chart_data_rule import KINDS

EMPTY = '=""'
_L = ["North", "South", "East", "West"]
_DAYS = [dt.datetime(2026, 1, k) for k in (1, 2, 3, 4)]
_SIZES = [10, 20, 30, 40]


def _tall(labels: list[Any], corner: Any = "Region", names: tuple[Any, ...] = ("Q1", "Q2")) -> Any:
    """Labels down the first column, names along the first row, numbers in the rest."""
    return [[corner, *names]] + [
        [label, *(10 * c + r for c in range(1, len(names) + 1))]
        for r, label in enumerate(labels, start=1)
    ]


def _wide(block: Any) -> Any:
    return [list(row) for row in zip(*block, strict=True)]


BLOCKS: dict[str, Any] = {
    "full": _tall(_L),
    # blanks among texts
    "label_first": _tall([None, *_L[1:]]),
    "label_middle": _tall(["North", None, "East", "West"]),
    "label_last": _tall([*_L[:3], None]),
    "label_two": _tall(["North", None, None, "West"]),
    "label_three_first_left": _tall(["North", None, None, None]),
    "label_three_last_left": _tall([None, None, None, "West"]),
    "label_none_left": _tall([None] * 4),
    "label_middle_one_series": _tall(["North", None, "East", "West"], names=("Q1",)),
    # blanks in the row of names
    "name_first": _tall(_L, names=(None, "Q2")),
    "name_last": _tall(_L, names=("Q1", None)),
    "name_middle": _wide(_tall(["Q1", None, "Q3"], names=tuple("wxyz"))),
    "name_none_left": _tall(_L, names=(None, None)),
    "name_first_label_first": _tall([None, *_L[1:]], names=(None, "Q2")),
    # with a blank corner
    "corner_label_first": _tall([None, *_L[1:]], None),
    "corner_label_middle": _tall(["North", None, "East", "West"], None),
    "corner_label_none_left": _tall([None] * 4, None),
    "corner_name_first": _tall(_L, None, (None, "Q2")),
    "corner_name_none_left": _tall(_L, None, (None, None)),
    # numbers and dates down the first column
    "numbers_first": _tall([None, *_SIZES[1:]], "Size"),
    "numbers_middle": _tall([10, None, 30, 40], "Size"),
    "numbers_last": _tall([*_SIZES[:3], None], "Size"),
    "numbers_corner_middle": _tall([10, None, 30, 40], None),
    "dates_first": _tall([None, *_DAYS[1:]], "Day"),
    "dates_middle": _tall([_DAYS[0], None, *_DAYS[2:]], "Day"),
    "dates_last": _tall([*_DAYS[:3], None], "Day"),
    # a formula that gives an empty text
    "empty_label_first": _tall([EMPTY, *_L[1:]]),
    "empty_label_middle": _tall(["North", EMPTY, "East", "West"]),
    "empty_labels": _tall([EMPTY] * 4),
    "empty_corner": _tall(_L, EMPTY),
    "empty_corner_numbers": _tall(_SIZES, EMPTY),
    "empty_name_first": _tall(_L, names=(EMPTY, "Q2")),
    "empty_among_numbers": _tall([10, EMPTY, 30, 40], "Size"),
    "empty_among_dates": _tall([_DAYS[0], EMPTY, *_DAYS[2:]], "Day"),
    # which cells decide: kinds mixed, with a blank and without
    "mixed_number_first": _tall([10, "South", "East", "West"]),
    "mixed_number_middle": _tall(["North", 20, "East", "West"]),
    "mixed_number_last": _tall([*_L[:3], 40]),
    "mixed_text_last": _tall([10, 20, 30, "West"]),
    "mixed_text_first": _tall(["North", 20, 30, 40]),
    "mixed_blank_then_number": _tall(["North", None, 30, "West"]),
    "mixed_date_last": _tall([*_L[:3], _DAYS[3]]),
    "mixed_number_after_dates": _tall([*_DAYS[:3], 40], "Day"),
    "logical_labels": _tall([True, False, True, False]),
    "error_label": _tall(["North", "=NA()", "East", "West"]),
    "name_number_last": _tall(_L, names=("Q1", 2025)),
    "name_number_first": _tall(_L, names=(2024, "Q2")),
    "name_blank_number": _tall(_L, names=(None, 2025)),
    # along rows
    "wide_label_middle": _wide(_tall(["North", None, "East", "West"])),
    "wide_label_first": _wide(_tall([None, *_L[1:]])),
    "wide_name_first": _wide(_tall(_L, names=(None, "Q2"))),
    "wide_numbers_middle": _wide(_tall([10, None, 30, 40], "Size")),
}
_A, _B = ["North", "North", "South", "South"], ["a", "b", "c", "d"]


def _two(outer: list[Any], inner: list[Any], head: list[Any]) -> Any:
    """Two columns of labels, then numbers under the rest of ``head``."""
    return [head] + [
        [a, b, *(10 * c + r for c in range(1, len(head) - 1))]
        for r, (a, b) in enumerate(zip(outer, inner, strict=True), start=1)
    ]


def _with(block: Any, **cells: Any) -> Any:
    """``block`` with the cells named (``B5``) given another value."""
    for at, value in cells.items():
        block[int(at[1:]) - 1]["ABCDE".index(at[0])] = value
    return block


MORE: dict[str, Any] = {
    "full": _tall(_L),
    "wide_full": _wide(_tall(_L)),
    "square": _tall(_L[:2]),
    # two columns of labels, two rows of names
    "two_labels": _two(_A, _B, ["Region", "City", "Q1"]),
    "two_labels_two_series": _two(_A, _B, ["Region", "City", "Q1", "Q2"]),
    "two_labels_grouped": _two(["North", None, "South", None], _B, ["Region", "City", "Q1"]),
    "two_labels_second_last": _two(_A, [*_B[:3], None], ["Region", "City", "Q1"]),
    "two_names": _wide(_two(_A, _B, ["Region", "City", "Q1"])),
    "two_names_tall": _with(_tall([None, *_L], "Region"), A2="City", B2="Jan", C2="Feb"),
    "two_names_grouped": _with(_tall([None, *_L], "Region", ("Q1", None)), A2="City", B2="Jan",
                               C2="Feb"),
    # cells of the values
    "value_text_last": _with(_tall(_L), B5="n/a"),
    "value_text_corner": _with(_tall(_L), C5="n/a"),
    "value_blank_last": _with(_tall(_L), B5=None),
    "value_blank_corner": _with(_tall(_L), C5=None),
    "value_blank_first": _with(_tall(_L), B2=None),
    "all_text": [["a", "b", "c"], ["d", "e", "f"], ["g", "h", "i"], ["j", "k", "l"]],
    # the last label and the last name
    "label_error_last": _tall([*_L[:3], "=NA()"]),
    "label_logical_last": _tall([*_L[:3], True]),
    "label_empty_last": _tall([*_L[:3], EMPTY]),
    "label_date_after_numbers": _tall([10, 20, 30, _DAYS[3]], "Size"),
    "name_error_last": _tall(_L, names=("Q1", "=NA()")),
    "name_logical_last": _tall(_L, names=("Q1", True)),
    "name_date_last": _tall(_L, names=("Q1", _DAYS[0])),
    "name_empty_last": _tall(_L, names=("Q1", EMPTY)),
    # the first label: what a scatter chart takes as x
    "ends_number": _tall([10, "South", "East", 40]),
    "ends_blank": _tall([None, "South", "East", None]),
    "ends_blank_date": _tall([None, *_DAYS[1:3], None]),
    "first_error": _tall(["=NA()", *_L[1:]]),
    "first_logical": _tall([True, *_L[1:]]),
    "label_first_one_series": _tall([None, *_L[1:]], names=("Q1",)),
    "numbers_one_series": _tall(_SIZES, "Size", ("Q1",)),
    "labels_one_series": _tall(_L, names=("Q1",)),
    # a blank corner that reaches further
    "corner_both": _tall([None, *_L[1:]], None, (None, "Q2", "Q3")),
    "corner_deep": _tall([None, None, *_L[2:]], None),
    "corner_wide": _tall(_L, None, (None, None, "Q3", "Q4")),
    "corner_two_labels": _two(_A, _B, [None, "City", "Q1", "Q2"]),
    "corner_two_labels_blank": _two(_A, _B, [None, None, "Q1", "Q2"]),
    "corner_two_labels_grouped": _two(["North", None, "South", None], _B, [None, None, "Q1", "Q2"]),
    "corner_empty_label_first": _tall([EMPTY, *_L[1:]], None),
    "corner_numbers_first": _tall([None, *_SIZES[1:]], None),
    "corner_names_numbers": _tall(_L, None, (None, 2025)),
    "corner_one_series": _tall([None, *_L[1:]], None, ("Q1",)),
    # the direction: the range's shape, or that of the cells left
    "way_labels_only": [[name, 10 + k, 20 + k, 30 + k] for k, name in enumerate(_L)],
    "way_names_only": [["Q1", "Q2", "Q3", "Q4"], *([k, 2 * k, 3 * k, 4 * k] for k in range(1, 5))],
    "way_two_labels": _two(_A[1:], _B[1:], ["Region", "City", "Q1", "Q2"]),
    "way_two_names": _with(_tall([None, *_L[1:]], "Region", ("Q1", "Q2", "Q3")), A2="City",
                           B2="Jan", C2="Feb", D2="Mar"),
    "way_corner": _tall([None, *_L[1:]], None, ("Q1", "Q2", "Q3")),
    # one line
    "one_row_named": [["Sales", 1, 2, 3, 4]],
    "one_row_blank_name": [[None, 1, 2, 3, 4]],
    "one_row_blank_last": [["Sales", 1, 2, 3, None]],
    "one_column_named": [["Q1"], [1], [2], [3]],
    "one_column_blank_name": [[None], [1], [2], [3]],
    "one_column_blank_last": [["Q1"], [1], [2], [None]],
}  # fmt: skip
_NONE: list[Any] = [None, None]
# a blank corner: the direction, where the range's shape and the cells left of it differ
CORNERS: dict[str, Any] = {
    "full": _tall(_L, None),
    "wide_full": _wide(_tall(_L, None)),
    "square": _tall(_L[:2], None),
    "square_four": _tall(_L[:3], None, ("Q1", "Q2", "Q3")),
    "wide_label_first": _wide(_tall([None, *_L[1:]], None)),
    "wide_name_first": _wide(_tall(_L, None, (None, "Q2"))),
    "four_by_five_down": _tall([None, *_L[1:3]], None, ("Q1", "Q2", "Q3", "Q4")),
    "four_by_four_down": _tall([None, *_L[1:3]], None, ("Q1", "Q2", "Q3")),
    "four_by_four_across": _tall(_L[:3], None, (None, "Q2", "Q3")),
    "four_by_five_across": _tall(_L[:3], None, (None, "Q2", "Q3", "Q4")),
    "four_by_five_across_three": _tall(_L[:3], None, (None, None, "Q3", "Q4")),
    "block": _with(_two(_A, _B, [*_NONE, "Q1", "Q2"]), A2=None, B2=None, C2="Jan", D2="Feb"),
    "block_square": _with(_two(_A, _B, [*_NONE, "Q1", "Q2", "Q3"]), A2=None, B2=None, C2="Jan",
                          D2="Feb", E2="Mar"),
    "block_wide": _with(_two(_A[1:], _B[1:], [*_NONE, "Q1", "Q2", "Q3"]), A2=None, B2=None,
                        C2="Jan", D2="Feb", E2="Mar"),
}  # fmt: skip
# the ranges given to the chart held
DATA = ("full", "label_first", "label_middle", "label_last", "name_first", "name_last",
        "corner_label_middle", "numbers_middle", "dates_middle", "empty_label_middle",
        "mixed_number_middle", "wide_label_middle")  # fmt: skip
DATA_MORE = ("full", "wide_full", "square", "two_labels_two_series", "corner_both",
             "way_labels_only", "way_two_names")  # fmt: skip
DATA_CORNERS = ("full", "wide_full", "square", "wide_label_first", "block")
STEP = 8  # rows from one block to the next


@dataclass(frozen=True)
class Suite:
    name: str
    blocks: dict[str, Any]
    held: dict[str, str]
    """The bases with a chart held, each case's prefix to the block its chart was made of."""
    data: tuple[str, ...]

    @property
    def short(self) -> str:
        return self.name.removeprefix("chart_label_")

    @property
    def base(self) -> str:
        return f"{self.name}_base.xlsx"

    def held_base(self, prefix: str) -> str:
        return f"{self.name}_held{prefix.removeprefix('data')}_base.xlsx"

    def ranges(self) -> dict[str, str]:
        """Each block's range on ``Data``."""
        return {
            name: f"A{1 + STEP * k}:{'ABCDE'[len(block[0]) - 1]}{STEP * k + len(block)}"
            for k, (name, block) in enumerate(self.blocks.items())
        }

    def cases(self) -> dict[str, tuple[str, str]]:
        """Each inserted chart's range and kind."""
        return {f"{k}_{name}": (cells, k) for k in KINDS for name, cells in self.ranges().items()}

    def given(self) -> dict[str, tuple[str, str]]:
        """Each case of a chart held given another range: its base and the range."""
        return {
            f"{prefix}_{name}": (self.held_base(prefix), self.ranges()[name])
            for prefix in self.held for name in self.data
        }  # fmt: skip


FIRST = Suite("chart_label_blanks", BLOCKS, {"data": "full"}, DATA)
SECOND = Suite("chart_label_blanks_more", MORE, {"data": "full", "data_rows": "wide_full"},
               DATA_MORE)  # fmt: skip
THIRD = Suite("chart_label_blanks_corners", CORNERS, {"data": "full", "data_rows": "wide_full"},
              DATA_CORNERS)  # fmt: skip
SUITES = {"": FIRST, "-more": SECOND, "-corners": THIRD}


def base(path: Path, suite: Suite, held: str | None = None) -> None:
    import xlcraft

    with xlcraft.new(now=dt.datetime(2026, 12, 20, 9, 0)) as book:
        book.rename_sheet("Sheet1", "Data")
        sheet = book["Data"]
        for k, block in enumerate(suite.blocks.values()):
            for r, row in enumerate(block, start=1 + STEP * k):
                for column, value in zip("ABCDE", row, strict=False):
                    if isinstance(value, str) and value.startswith("="):
                        sheet.set_formula(f"{column}{r}", value)
                    elif value is not None:
                        sheet.set_values(f"{column}{r}", [[value]])
        if held is not None:
            on = book.create_sheet("Held")
            on.add_chart("B2", "column", f"Data!{suite.ranges()[held]}", name="Chart")
        book.save(path)


def _absolute(cells: str) -> str:
    return ":".join(f"${c[0]}${c[1:]}" for c in cells.split(":"))


def job(stamp: str, suite: Suite) -> dict[str, Any]:
    from capture.chart_caches import _job
    from capture.chart_change import _select_data

    made = _job(stamp, suite.name.replace("_", "-"), suite.base, {
        case: [{
            "op": "press_keys", "sheet": "Data", "select": cells,
            "keys": [{"key": "alt"}, "N", *KINDS[kind][0], {"wait": 1}, {"key": "enter"},
                     {"wait": 1}],
        }]
        for case, (cells, kind) in suite.cases().items()
    })  # fmt: skip
    for case, (source, cells) in suite.given().items():
        steps = _select_data(
            "Columns", {"chord": ["alt", "d"]}, {"wait": 1}, f"=Data!{_absolute(cells)}",
            {"key": "tab"}, {"wait": 1},
        )  # fmt: skip
        made["workbooks"] += _job(
            stamp, "", source, {case: [{**step, "sheet": "Held"} for step in steps]}
        )["workbooks"]
    made["purpose"] = "xlcraft charts: Insert > Chart's data rule where labels or names are blank"
    return made


def mac(suite: Suite) -> None:
    from capture.excel import BUILD, CONTAINER, ROOT, note_run
    from capture.keys_probe import osascript

    note_run(suite.name)
    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    folder = ROOT / "tests" / "captures"
    top = 'menu "Insert" of menu bar item "Insert" of menu bar 1'
    excel = 'tell application "Microsoft Excel"'
    log: dict[str, list[str]] = {}

    def run(case: str, script: str) -> str:
        r = osascript(script)
        log.setdefault(case, []).append(f"{r.returncode} {(r.stdout + r.stderr).strip()[:160]}")
        return r.stdout.strip()

    def opened(case: str, source: str, then: str) -> Path:
        path = CONTAINER / f"{suite.short}_{case}_mac.xlsx"
        shutil.copy(folder / source, path)
        run(case, f"{excel}\nset display alerts to false\nactivate\n"
                  f'open workbook workbook file name "{path}" update links do not update links\n'
                  f"delay 1\n{then}\nend tell\ndelay 0.5")  # fmt: skip
        return path

    def closed(path: Path) -> None:
        osascript(
            'tell application "System Events" to key code 53\n'  # Escape: a menu left open
            f"{excel}\nsave active workbook\nclose active workbook saving no\n"
            "set display alerts to true\nend tell"
        )
        shutil.copy(path, BUILD / path.name)

    for case, (cells, kind) in suite.cases().items():
        path = opened(
            case, suite.base, f'select range "{cells}" of worksheet "Data" of active workbook'
        )
        run(case, 'tell application "System Events" to tell process "Microsoft Excel"\n'
                  f'click menu item "{KINDS[kind][1]}" of menu "Chart" of menu item "Chart" of '
                  f"{top}\nend tell\ndelay 1.5")  # fmt: skip
        count = run(case, f"{excel} to get count of chart objects of active sheet")
        if count in ("", "0"):  # a gallery: its first item
            run(case, 'tell application "System Events" to key code 36\ndelay 1.5')
        closed(path)
    for case, (source, cells) in suite.given().items():
        path = opened(
            case, source,
            'set c to chart of chart object 1 of worksheet "Held" of active workbook\n'
            f'set source data c source range "{cells}" of worksheet "Data" of active '
            "workbook",
        )  # fmt: skip
        closed(path)
    (BUILD / f"{suite.name}_mac_log.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps(log, indent=1)[:4000])


def record(platform: str, results: Path, suite: Suite) -> Path:
    from capture.chart_read import rows
    from capture.excel import ROOT, headed, mac_head

    folder = ROOT / "tests" / "captures"
    names = [*suite.cases(), *suite.given()]
    if platform == "windows":
        result = json.loads((results / "result.json").read_text(encoding="utf-8"))
        files = {c: results / "artifacts" / f"{c}.xlsx" for c in names}
        head = (
            f"# capture/chart_label_blanks.py job {result['job_id']} (manifest_sha256 "
            f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}"
        )
        target = folder / "windows" / f"{suite.name}.tsv"
    else:
        files = {c: results / f"{suite.short}_{c}_mac.xlsx" for c in names}
        head = mac_head("chart_label_blanks.py mac", results, suite.name)
        target = folder / f"{suite.name}_mac.tsv"
    lines = [head] + [
        f"{c}\t{line}" for c, path in files.items()
        for line in (rows(path) if path.exists() else ["not saved"])
    ]  # fmt: skip
    target.write_text(headed("case\tpart\twhere\tfield\tvalues", lines), encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    actions = ("base", "job", "mac", "record")
    parser.add_argument("action", choices=[a + s for s in SUITES for a in actions])
    parser.add_argument("paths", nargs="*")
    args = parser.parse_args()
    from capture.excel import ROOT

    folder = ROOT / "tests" / "captures"
    action, dash, which = args.action.partition("-")
    suite = SUITES[dash + which]
    held = {suite.held_base(prefix): block for prefix, block in suite.held.items()}
    if action == "base":
        base(folder / suite.base, suite)
        for name, block in held.items():
            base(folder / name, suite, block)
        print("\n".join(str(folder / name) for name in (suite.base, *held)))
    elif action == "job":
        from capture.accept import write_job

        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        inputs = [folder / name for name in (suite.base, *held)]
        print(write_job(Path(args.paths[0]), job(stamp, suite), inputs))
    elif action == "mac":
        mac(suite)
    else:
        print(record(args.paths[0], Path(args.paths[1]), suite))


if __name__ == "__main__":
    main()
