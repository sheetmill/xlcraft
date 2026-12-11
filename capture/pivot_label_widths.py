"""The widths Excel fits a pivot table's columns to, by what its labels are: ``pivot_label_widths``.

    uv run python -m capture.pivot_label_widths job OUT_DIR         # the Windows job's folder
    uv run python -m capture.pivot_label_widths record RESULTS      # windows/<suite>.tsv and the
                                                                    # workbooks Excel saved
    uv run python -m capture.pivot_label_widths mac                 # Excel for Mac: drives it
    uv run python -m capture.pivot_label_widths mac-record BUILD    # <suite>_mac.tsv

Excel is driven only by the job and the ``mac`` action. One workbook per Normal font
(:data:`FONTS`), made by :func:`base`: every case of :data:`CASES` has its own source on ``Data``
(two records, so one label of a field is long and one short) and its own table on ``Pivot``,
:data:`ACROSS` columns from the next, so each column is fitted to one table. The job builds the
tables (the job format's ``pivot_table``), applies each case's settings through the object model
(``pivot_settings``), saves a copy (``built``), changes one value of each source (``write``),
refreshes every table (``refresh_pivot``), saves another (``refreshed``), then sets every column
:data:`WIDE` wide, changes and refreshes again and saves a third (``widened``): a column the
refresh does not fit keeps that width there. Sheet ``Next`` holds the numbers of the ``g_`` cases
as cells of their own, fitted by AutoFit (``autofit``), the control. Operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
The refreshed copies are kept, without names and paths, as
``tests/captures/windows/pivot_label_widths/<font>.xlsx``; on the Mac each is opened and taken
through the ``widened`` steps by AppleScript, the ``Next`` columns fitted. Recorded per case: each
step's refusal, and the width of each column from the table's first, as stored (``default``: no
width of its own).
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
import zipfile
from pathlib import Path
from typing import Any

from capture import archives

ROOT = Path(__file__).resolve().parents[1]
SUITE = "pivot_label_widths"
EMPTY = archives.workbook(ROOT / "tests/captures/xlio/files/pivot_build_options/style.base.xlsx")
KEPT = ROOT / "tests/captures/windows" / SUITE
ACROSS = 8  # columns from one table's first to the next's
FONTS: dict[str, tuple[str, int]] = {
    "calibri11": ("Calibri", 11),
    "arial10": ("Arial", 10),
    "calibri14": ("Calibri", 14),
    "aptos11": ("Aptos Narrow", 11),
    "aptos12": ("Aptos Narrow", 12),
    "arial12": ("Arial", 12),
    "times11": ("Times New Roman", 11),
    "verdana10": ("Verdana", 10),
}
WIDE = 60
COPIES = ("built", "refreshed", "widened")
TABULAR: list[dict[str, Any]] = [{"row_axis_layout": "tabular"}]
OUTLINE: list[dict[str, Any]] = [{"row_axis_layout": "outline"}]
N20, N28, N36 = "n" * 20, "n" * 28, "n" * 36
A, B, C, E = "A", "B", "C", "E"  # the fields' short names


def _case(
    rows: list[tuple[str, str]], settings: list[dict[str, Any]] | None = None, value: float = 5,
    function: str = "sum", columns: list[tuple[str, str]] | None = None, third: bool = False,
) -> dict[str, Any]:  # fmt: skip
    """``rows``, ``columns``: each field's name and its long label (its other label is ``a``);
    ``third``: a third record, of labels ``c``."""
    return {"rows": rows, "columns": columns or [], "settings": settings or [], "value": value,
            "function": function, "third": third}  # fmt: skip


_STYLE = {"style": ""}
CASES: dict[str, dict[str, Any]] = {
    # compact: the longest label at each depth, of one to four row fields
    "c1_20": _case([(A, N20)]),
    "c1_28": _case([(A, N28)]),
    "c2_outer": _case([(A, N28), (B, "b")]),
    "c2_inner_20": _case([(A, "a1"), (B, N20)]),
    "c2_inner_28": _case([(A, "a1"), (B, N28)]),
    "c2_inner_36": _case([(A, "a1"), (B, N36)]),
    "c3_middle": _case([(A, "a1"), (B, N28), (C, "c")]),
    "c3_inner": _case([(A, "a1"), (B, "b1"), (C, N28)]),
    "c4_third": _case([(A, "a1"), (B, "b1"), (C, N28), (E, "e")]),
    "c4_inner": _case([(A, "a1"), (B, "b1"), (C, "c1"), (E, N28)]),
    "c2_outer_plain": _case([(A, N28), (B, "b")], [_STYLE]),
    "c2_inner_plain": _case([(A, "a1"), (B, N28)], [_STYLE]),
    # outline and tabular: a long header, outer, middle or inner label, with subtotals and without
    "o2_headers": _case([(N20, "a1"), ("m" * 12, "b1")], OUTLINE),
    "o2_outer": _case([(A, N28), (B, "b")], OUTLINE),
    "o2_inner": _case([(A, "a1"), (B, N28)], OUTLINE),
    "o3_middle": _case([(A, "a1"), (B, N28), (C, "c")], OUTLINE),
    "t2_headers": _case([(N20, "a1"), ("m" * 12, "b1")], TABULAR),
    "t2_outer": _case([(A, N28), (B, "b")], TABULAR),
    "t2_outer_bare": _case([(A, N28), (B, "b")], [*TABULAR, {"field": A, "subtotals": []}]),
    "t2_inner": _case([(A, "a1"), (B, N28)], TABULAR),
    "t3_middle": _case([(A, "a1"), (B, N28), (C, "c")], TABULAR),
    "t2_short": _case([(A, "a1"), (B, "b1")], TABULAR),
    "t2_headers_plain": _case([(N20, "a1"), ("m" * 12, "b1")], [*TABULAR, _STYLE]),
    "t2_outer_plain": _case([(A, N28), (B, "b")], [*TABULAR, _STYLE]),
    "t1_columns": _case([(A, "a1")], TABULAR, columns=[(N20, "b1")]),
    # column fields: headers with their buttons, and labels with theirs
    "o1_columns": _case([(A, "a1")], OUTLINE, columns=[(N20, "b1")]),
    "c1_columns": _case([(A, "a1")], columns=[(N20, "b1")]),
    "t1_columns_two": _case([(A, "a1")], TABULAR, columns=[(N20, "b1"), (C, "c1")]),
    "t1_columns_second": _case([(A, "a1")], TABULAR, columns=[(B, "b1"), (N20, "c1")]),
    "t1_columns_outer": _case([(A, "a1")], TABULAR, columns=[(B, N20), (C, "c1")]),
    "t1_columns_inner": _case([(A, "a1")], TABULAR, columns=[(B, "b1"), (C, N20)]),
    "c1_columns_outer": _case([(A, "a1")], columns=[(B, N20), (C, "c1")]),
    "t1_columns_three": _case([(A, "a1")], TABULAR, columns=[(N20, "b1")], third=True),
    "m1_columns": _case([(A, "a1")], [*TABULAR, {"merge_labels": True}],
                        columns=[(B, "b1"), (N20, "c1")]),
    "c2_merged": _case([(A, N20), (B, "b")], [{"merge_labels": True}]),
    "c2_bottom": _case([(A, N20), (B, "b")], [{"field": A, "subtotal_location": "bottom"}]),
    "c3_bottom": _case([(A, "a1"), (B, N20), (C, "c")],
                       [{"field": B, "subtotal_location": "bottom"}]),
    "m2_headers": _case([(N20, "a1"), ("m" * 12, "b1")], [*TABULAR, {"merge_labels": True}]),
    "m2_outer": _case([(A, N28), (B, "b")], [*TABULAR, {"merge_labels": True}]),
    "m2_outer_bare": _case([(A, N28), (B, "b")], [*TABULAR, {"merge_labels": True},
                                                  {"field": A, "subtotals": []}]),
    "m2_inner": _case([(A, "a1"), (B, N28)], [*TABULAR, {"merge_labels": True}]),
    # long General numbers as values, the value field named "S"
    "g_third": _case([(A, "a1")], value=1 / 3),
    "g_tens": _case([(A, "a1")], value=100 / 3),
    "g_hundreds": _case([(A, "a1")], value=2000 / 3),
    "g_negative": _case([(A, "a1")], value=-100 / 3),
    "g_ten_digits": _case([(A, "a1")], value=1234567890),
    "g_eleven_digits": _case([(A, "a1")], value=12345678901),
    "g_twelve_digits": _case([(A, "a1")], value=123456789012),
    "g_power": _case([(A, "a1")], value=1.2345678e25),
    "g_short_decimals": _case([(A, "a1")], value=1234.5678),
}  # fmt: skip
PLAIN = [c for c in CASES if c.startswith("g_")]


def column(n: int) -> str:
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def first(case: str) -> int:
    """The first column of a case's table on ``Pivot`` (from 1)."""
    return 1 + list(CASES).index(case) * ACROSS


def source(case: str) -> str:
    c, k = CASES[case], list(CASES).index(case)
    fields = len(c["rows"]) + len(c["columns"])
    return f"Data!A{1 + 4 * k}:{column(fields + 1)}{3 + c['third'] + 4 * k}"


def changed(case: str) -> str:
    """The value cell of the source's second record, changed before a refresh."""
    c, k = CASES[case], list(CASES).index(case)
    return f"{column(len(c['rows']) + len(c['columns']) + 1)}{3 + 4 * k}"


def spread(case: str) -> str:
    """The first seven columns from the table's first, as whole columns."""
    return f"{column(first(case))}:{column(first(case) + 6)}"


def base(path: Path, font: str) -> None:
    """The workbook: every case's source on ``Data``, the numbers on ``Next``."""
    import xlcraft

    with zipfile.ZipFile(EMPTY) as z, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as made:
        for info in z.infolist():
            body = z.read(info)
            if info.filename == "xl/styles.xml":
                name, size = FONTS[font]
                body = body.replace(b'<sz val="11"/>', b'<sz val="%d"/>' % size)
                body = body.replace(b'<name val="Calibri"/>', b'<name val="%s"/>' % name.encode())
                if name != "Calibri":
                    body = body.replace(b'<scheme val="minor"/>', b"")
            made.writestr(info, body)
    with xlcraft.open(path) as book:
        data = book["Data"]
        data.clear("A1:E13")
        for k, c in enumerate(CASES.values()):
            fields = [*c["rows"], *c["columns"]]
            data.set_values(
                f"A{4 * k + 1}",
                [
                    [*(n for n, _ in fields), "V"],
                    [*(label for _, label in fields), c["value"]],
                    [*("a" for _ in fields), 0],
                    *([[*("c" for _ in fields), 7]] if c["third"] else []),
                ],
            )
        book["Next"].clear("A1:E13")
        book["Next"].set_values("A1", [[CASES[case]["value"] for case in PLAIN]])
        book.save(path, recalculate="off")


def job(root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-pivot-label-widths"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    workbooks = []
    for font in FONTS:
        base(out / "files" / f"{font}.xlsx", font)
        steps: list[dict[str, Any]] = [{"op": "open"}]
        for case, c in CASES.items():
            table: dict[str, Any] = {
                "op": "pivot_table", "source": source(case), "name": case,
                "destination": f"Pivot!{column(first(case))}3", "rows": [n for n, _ in c["rows"]],
                "values": [{"field": "V", "function": c["function"]}],
            }  # fmt: skip
            if c["columns"]:
                table["columns"] = [n for n, _ in c["columns"]]
            settings = [*c["settings"], {"data_field": "Sum of V", "caption": "S"}]
            steps += [table, {"op": "pivot_settings", "id": case, "pivot": case,
                              "settings": settings}]  # fmt: skip
        steps.append({"op": "autofit", "id": "plain", "columns": f"Next!A:{column(len(PLAIN))}"})
        steps.append({"op": "save_as", "name": f"{font}.built.xlsx", "format": "xlsx"})
        for copy, value in (("refreshed", 1), ("widened", 2)):
            if copy == "widened":
                steps += [
                    {"op": "set_size", "columns": f"Pivot!{spread(case)}", "width": WIDE}
                    for case in CASES
                ]
            steps += [
                {"op": "write", "range": f"Data!{changed(case)}", "values": [[value]]}
                for case in CASES
            ]
            steps += [{"op": "refresh_pivot", "pivot": case} for case in CASES]
            steps.append({"op": "save_as", "name": f"{font}.{copy}.xlsx", "format": "xlsx"})
        steps.append({"op": "close", "save": False})
        workbooks.append({"file": f"{font}.xlsx", "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlcraft",
        "purpose": "xlcraft pivot tables: the widths Excel fits labels and numbers to",
        "requires": {"edition": "Microsoft 365"},
        "workbooks": workbooks,
    }
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def widths(path: Path) -> dict[str, list[str]]:
    """Each case's columns' widths, by where they are in its table; ``plain``'s on ``Next``."""
    import xlio

    with xlio.open(path) as book:
        stored = {
            sheet: {c: w.raw_width for w in book[sheet].columns for c in range(w.min, w.max + 1)}
            for sheet in ("Pivot", "Next")
        }
    out = {}
    for case in CASES:
        at = first(case)
        out[case] = [f"{k + 1}\t{stored['Pivot'].get(at + k) or 'default'}" for k in range(7)]
    for k, case in enumerate(PLAIN):
        out[f"{case}"].append(f"plain\t{stored['Next'].get(k + 1) or 'default'}")
    return out


def record(results: Path) -> Path:
    from capture.enter_accept import scrubbed

    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    build = result["environment"]["excel"]["build"]
    lines = [
        f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
        f"{result['manifest_sha256']}); Excel {build}",
        "# font, copy, case, the table's column (plain: the number's own), width as stored",
    ]
    for workbook, font in zip(result["workbooks"], FONTS, strict=True):
        for step in workbook["steps"]:
            if step["status"] != "ok":
                why = " ".join(str((step.get("error") or {}).get("message")).split())[:160]
                lines.append(f"{font}\tstep\t{step.get('id')}\t{step['status']}\t{why}")
        for copy in COPIES:
            saved = results / "artifacts" / f"{font}.{copy}.xlsx"
            for case, found in widths(saved).items():
                lines += [f"{font}\t{copy}\t{case}\t{line}" for line in found]
        KEPT.mkdir(parents=True, exist_ok=True)
        scrubbed(results / "artifacts" / f"{font}.refreshed.xlsx", KEPT / f"{font}.xlsx")
    archives.pack(KEPT)
    target = ROOT / "tests" / "captures" / "windows" / f"{SUITE}.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def mac() -> None:
    """Each kept workbook refreshed; the copies and the log in ``capture/build``."""
    from capture.excel import BUILD, CONTAINER, excel_version
    from capture.keys_probe import osascript

    CONTAINER.mkdir(parents=True, exist_ok=True)
    BUILD.mkdir(parents=True, exist_ok=True)
    log: dict[str, Any] = {"excel": excel_version(), "steps": {}}

    def tell(*lines: str) -> str:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        return "ok" if r.returncode == 0 else f"error {' '.join(r.stderr.split())[:160]}"

    tell("activate", "set display alerts to false")
    for font in FONTS:
        src, saved = CONTAINER / f"{SUITE}_{font}.xlsx", CONTAINER / f"{SUITE}_{font}.mac.xlsx"
        for p in (src, saved):
            p.unlink(missing_ok=True)
        shutil.copyfile(archives.workbook(KEPT / f"{font}.xlsx"), src)
        steps = log["steps"][font] = {}
        steps["open"] = tell(
            f'open workbook workbook file name "{src}" update links do not update links'
        )
        book = f'workbook "{src.name}"'
        for case in CASES:
            across = f"{column(first(case))}1:{column(first(case) + 6)}1"
            wide = (f'column width of (entire column of range "{across}" of worksheet "Pivot" of '
                    f"{book})")  # fmt: skip
            steps[f"{case} wide"] = tell(f"set {wide} to {WIDE}")
            steps[f"{case} wide read"] = tell(f'if ({wide}) is not {WIDE} then error "not set"')
            cell = f'value of range "{changed(case)}" of worksheet "Data" of {book}'
            steps[f"{case} value"] = tell(f"set {cell} to 3")
            steps[f"{case} value read"] = tell(f'if ({cell}) is not 3 then error "not set"')
            steps[case] = tell(
                f'refresh table (pivot table "{case}" of worksheet "Pivot" of {book})'
            )
        last = column(len(PLAIN))
        steps["plain"] = tell(f'autofit (entire column of range "A1:{last}1" of worksheet "Next" '
                              f"of {book})")  # fmt: skip
        steps["save"] = tell(
            f'save workbook as {book} filename "{saved}" file format workbook normal file format'
        )
        steps["close"] = tell(f'close workbook "{saved.name}" saving no')
        if saved.exists():
            shutil.copyfile(saved, BUILD / saved.name)
    tell("set display alerts to true")
    (BUILD / f"{SUITE}_mac.json").write_text(json.dumps(log, indent=1) + "\n")
    print(json.dumps({f: {k: v for k, v in s.items() if v != "ok"}
                      for f, s in log["steps"].items()}))  # fmt: skip


def mac_record(build: Path) -> Path:
    log = json.loads((build / f"{SUITE}_mac.json").read_text(encoding="utf-8"))
    lines = [
        f"# capture/{SUITE}.py mac; Excel for Mac {log['excel']}, each table's columns set "
        f"wide, a value changed and the table refreshed (windows/{SUITE}/), AppleScript",
        "# font, copy, case, the table's column (plain: the number's own), width as stored",
    ]
    for font in FONTS:
        steps = log["steps"].get(font, {})
        lines += [f"{font}\tstep\t{k}\t{v}" for k, v in steps.items() if v != "ok"]
        for case, found in widths(build / f"{SUITE}_{font}.mac.xlsx").items():
            lines += [f"{font}\twidened\t{case}\t{line}" for line in found]
    target = ROOT / "tests" / "captures" / f"{SUITE}_mac.tsv"
    target.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["job", "record", "mac", "mac-record"])
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "job":
        print(job(Path(args.path), dt.datetime.now().strftime("%Y%m%d-%H%M%S")))
    elif args.action == "record":
        print(record(Path(args.path)))
    elif args.action == "mac":
        mac()
    else:
        print(mac_record(Path(args.path)))


if __name__ == "__main__":
    main()
