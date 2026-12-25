"""What xlcraft saves under Germany's regional settings, opened by Excel: ``region_open``.

    uv run python -m capture.region_open base                      # files/region_open_<name>.xlsx
    uv run python -m capture.region_open job REGION OUT_DIR        # the Windows job: de or en
    uv run python -m capture.region_open record REGION RESULTS     # windows/<suite>_<region>.tsv
    uv run python -m capture.region_open mac REGION                # Excel for Mac: drives it
    uv run python -m capture.region_open mac-record REGION BUILD   # <suite>_<region>_mac.tsv

Excel is driven only by the job and the ``mac`` action. The files are xlcraft's: ``windows`` and
``mac``, each platform's, ``region_edits``' base with every kind of edit made under Germany's
settings (:func:`edited`); and ``mixed``, amounts typed and saved in en-US, then under Germany's
settings twice, then in en-US again. Excel opens each under Germany's settings (``de``) or en-US's
(``en``), Windows with repairs refused and saving by Ctrl+S, since a job's own save writes texts
and currency formats in en-US's form; the texts its cells show are read; in ``windows`` and
``mac`` it shows the details of the pivot table of times; and it saves a copy, whose charts' caches
and details are recorded.
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
from pathlib import Path
from typing import Any

from capture.excel import BUILD, CONTAINER, ROOT, headed, mac_head, note_run

SUITE = "region_open"
CAPTURES = ROOT / "tests" / "captures"
NAMES = ("windows", "mac", "mixed")
REGIONS = {"de": "de-DE", "en": None}
NOW = dt.datetime(2026, 12, 25, 9)
# what is read of each file
READ = {
    "windows": ("Typed!A2:I9", "Fit!A2:N2", "List!A2:E7", "Pivot!A3:B20", "Months!A3:B16",
                "New!A3:B20", "Clock!A1:B7", "Clock!E1:F6", "Bar!A1:A6"),
    "mixed": ("Sheet1!A1:D4",),
}  # fmt: skip
READ["mac"] = READ["windows"]
# between the texts of a row, as the Mac gives them (``tab`` is a word of Excel's there)
_BETWEEN = "|~|"
# cells the charts read, typed again by keys, so that Excel draws and caches them for the person
RETYPED = {
    "de": {"A5": "5.4.2026", "D3": "3000", "F3": "5.2.2026"},
    "en": {"A5": "4/5/2026", "D3": "3000", "F3": "2/5/2026"},
}
COLUMNS = "file\twhat\twhere\tfound"


def path_of(name: str) -> Path:
    return CAPTURES / "files" / f"{SUITE}_{name}.xlsx"


def edited(platform: str, path: Path) -> None:
    """``region_edits``' base, edited in every way under Germany's settings and saved."""
    from xlformat import RegionalSettings

    import xlcraft
    from capture import region_edits as cases
    from xlcraft import PivotGroup, filters

    with xlcraft.open(
        cases.BASE, platform=platform, regional_settings=RegionalSettings("de-DE"), now=NOW
    ) as book:
        for kind, ref, text in cases.CASES["typed"]:
            assert kind == "type"
            sheet, _, cell = ref.partition("!")
            book[sheet].enter(cell, text)
        for column, text in zip("ABCDE", cases.WIDE, strict=True):
            book["Fit"].enter(f"{column}2", text)
        book["Fit"].autofit_columns("G:N")
        listed = f"A1:E{len(cases.LIST) + 1}"
        book["List"].sort_range(listed, ["B"], header=True)
        book["List"].add_autofilter(listed)
        book["List"].filter_column("C", filters.Compare("greater_than", "1,5"))
        book["Bar"].replace_all("2026", "2025", range="A1:A6")
        book["Data"].set("C3", 7.5)
        book["Data"].enter("A6", "Mai")  # the labels of the first chart: dates, and a text
        book["Data"].enter("D4", "1.234,50 €")
        book["Pivot"].refresh_pivot("PT")
        book["Months"].refresh_pivot("Old")
        clock = book.create_sheet("Clock")
        clock.set_values("A1", [["Name", "Start"], ["a", dt.time(6, 30)], ["b", dt.time(18, 5, 7)],
                                ["a", dt.time(9, 0)]])  # fmt: skip
        clock.add_pivot_table("Clock!A1:B4", "E1", rows=["Start"], name="Times",
                              values=[("Name", "count")])  # fmt: skip
        new = book.create_sheet("New")
        new.add_pivot_table(
            "Data!C1:G13", "A3", name="Made", values=[("Euro", "sum")],
            rows=[xlcraft.PivotField("Time", group=PivotGroup(("quarters", "months")))],
        )  # fmt: skip
        book.save(path)


def mixed(path: Path) -> None:
    """One file saved in en-US, under Germany's settings twice, and in en-US again."""
    from xlformat import RegionalSettings

    import xlcraft

    german = RegionalSettings("de-DE")
    with xlcraft.new(now=NOW) as book:
        book["Sheet1"].enter_values("A1", [["$5", "$1,234.50", "3/1/2026", '=B1&""']])
        book.save(path)
    with xlcraft.open(path, regional_settings=german, now=NOW) as book:
        book["Sheet1"].enter_values("A2", [["5 €", "1.234,50 €", "3.1.2026", '=B2&""']])
        book.save(path)
        book["Sheet1"].enter("A3", "7 €")
        book.save(path)
    with xlcraft.open(path, now=NOW) as book:
        book["Sheet1"].enter_values("A4", [["$5", "$1,234.50", "=A2&A1"]])
        book.save(path)


def job(region: str, root: Path, stamp: str) -> Path:
    job_id = f"xlcraft-{stamp}-region-open-{region}"
    out = root / job_id
    (out / "files").mkdir(parents=True)
    books = []
    for name in NAMES:
        shutil.copyfile(path_of(name), out / "files" / path_of(name).name)
        steps: list[dict[str, Any]] = [
            {"op": "open", "id": f"{name}__open", "repair": "refuse"},
            {"op": "save_as", "name": f"{name}.win.xlsx", "format": "xlsx"},
        ]
        steps += [
            {"op": "read", "id": f"{name}__{k}", "range": ref, "props": ["text"]}
            for k, ref in enumerate(READ[name])
        ]
        if name != "mixed":
            steps.append({"op": "drill_down", "id": f"{name}__drill", "range": "Clock!F5"})
            steps += [
                {"op": "type_keys", "id": f"{name}__{cell.lower()}", "range": f"Data!{cell}",
                 "text": [text, {"key": "enter"}]}
                for cell, text in RETYPED[region].items()
            ]  # fmt: skip
        steps += [
            {"op": "press_keys", "id": f"{name}__save",
             "keys": [{"chord": ["ctrl", "s"]}, {"wait": 3}]},
            {"op": "close", "save": False},
        ]  # fmt: skip
        books.append({"file": path_of(name).name, "steps": steps})
    manifest: dict[str, Any] = {
        "schema": 1, "job_id": job_id, "package": "xlcraft",
        "purpose": "xlcraft: files edited under Germany's regional settings opened, read and saved",
        "requires": {"edition": "Microsoft 365"}, "workbooks": books,
    }  # fmt: skip
    if REGIONS[region]:
        manifest["region"] = REGIONS[region]
    (out / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return out


def _held(name: str, path: Path) -> list[str]:
    """The saved copy's chart caches, and the sheet of details."""
    import xlio

    from capture.chart_read import rows

    if not path.exists():
        return [f"{name}\tnot saved"]
    out = [f"{name}\tchart\t{x}" for x in rows(path) if "\tpts\t" in x or "Cache\t" in x]
    known = {ref.partition("!")[0] for ref in READ[name]}
    with xlio.open(path_of(name)) as book:
        known |= {s.name for s in book.sheets}
    with xlio.open(path) as book:
        formats = book.styles.cell_formats
        for sheet in book.sheets:
            if sheet.name in known:
                continue
            for c in sheet.cells():
                out.append(f"{name}\tdetail\t{chr(64 + c.column)}{c.row}\t{c.value!r}\t"
                           f"{formats[c.style].number_format_id}")  # fmt: skip
            for table in sheet.tables:
                for column in table.columns:
                    k = column.data_dxf_id
                    dxf = book.styles.differential_formats[k] if k is not None else None
                    code = f"{dxf.number_format_id}:{dxf.number_format}" if dxf else ""
                    out.append(f"{name}\tdetail column\t{column.name}\t{code}")
    return out


def _texts(name: str, ref: str, grid: list[list[Any]]) -> list[str]:
    from xlcraft._refs import address, area

    sheet, _, cells = ref.partition("!")
    r1, c1, _, _ = area(cells)
    return [
        f"{name}\ttext\t{sheet}!{address(r1 + r, c1 + c)}\t{str(text)!r}"
        for r, row in enumerate(grid)
        for c, text in enumerate(row)
    ]


def record(region: str, results: Path) -> Path:
    result = json.loads((results / "result.json").read_text(encoding="utf-8"))
    lines = [f"# capture/{SUITE}.py job {result['job_id']} (manifest_sha256 "
             f"{result['manifest_sha256']}); Excel {result['environment']['excel']['build']}, "
             f"{REGIONS[region] or 'en-US'}"]  # fmt: skip
    steps = {s["id"]: s for w in result["workbooks"] for s in w["steps"] if s.get("id")}
    for name in NAMES:
        for what in ("open", "drill"):
            if f"{name}__{what}" in steps:
                lines.append(f"{name}\tstep\t{what}\t{steps[f'{name}__{what}']['status']}")
        for k, ref in enumerate(READ[name]):
            grid = steps[f"{name}__{k}"]["result"]["text"]
            lines += _texts(name, ref, [[_plain(v) for v in row] for row in grid])
        lines += _held(name, results / "artifacts" / f"{name}.win.xlsx")
    target = CAPTURES / "windows" / f"{SUITE}_{region}.tsv"
    target.write_text(headed(COLUMNS, lines), encoding="utf-8")
    return target


def _plain(value: Any) -> str:
    """A text of a ``read`` step's grid, typed (``{"t": ..., "v": ...}``) or plain."""
    if isinstance(value, dict):
        value = value.get("v")
    return "" if value is None else str(value)


def mac(region: str) -> None:
    """Open, read, show details and save each file in Excel for Mac."""
    from capture.keys_probe import osascript
    from xlcraft._refs import address, area

    CONTAINER.mkdir(parents=True, exist_ok=True)
    note_run(f"{SUITE}_{region}")
    log: dict[str, Any] = {}

    def tell(*lines: str) -> str:
        r = osascript('tell application "Microsoft Excel"\n' + "\n".join(lines) + "\nend tell")
        return r.stdout.rstrip("\n") if r.returncode == 0 else f"error {r.stderr.strip()[-160:]}"

    for name in NAMES:
        src, saved = (CONTAINER / f"{SUITE}_{name}{end}.xlsx" for end in ("", ".mac"))
        saved.unlink(missing_ok=True)
        shutil.copyfile(path_of(name), src)
        held = log[name] = {"open": tell(
            "activate", "set display alerts to false",
            f'open workbook workbook file name "{src}" update links do not update links',
            "delay 1", "return name of active workbook",
        ), "texts": []}  # fmt: skip
        for ref in READ[name]:
            sheet, _, cells = ref.partition("!")
            r1, c1, r2, c2 = area(cells)
            grid = []
            for r in range(r1, r2 + 1):
                refs = ", ".join(f'"{address(r, c)}"' for c in range(c1, c2 + 1))
                said = tell(
                    "set out to {}", f"repeat with a in {{{refs}}}",
                    f'set end of out to string value of range (a as text) of worksheet "{sheet}" '
                    "of active workbook", "end repeat",
                    f'set AppleScript\'s text item delimiters to "{_BETWEEN}"',
                    "return out as text",
                )  # fmt: skip
                grid.append((said.split(_BETWEEN) + [""] * (c2 - c1 + 1))[: c2 - c1 + 1])
            held["texts"].append(grid)
        if name != "mixed":
            held["drill"] = tell(
                'set show detail of range "F5" of worksheet "Clock" of active workbook to true'
            )
        held["save"] = tell(
            f'save workbook as active workbook filename "{saved}" file format workbook normal file '
            "format", "close active workbook saving no",
        )  # fmt: skip
        if saved.exists():
            shutil.copyfile(saved, BUILD / f"{SUITE}_{region}_{name}.mac.xlsx")
    tell("set display alerts to true")
    text = json.dumps(log, indent=1, ensure_ascii=False)
    (BUILD / f"{SUITE}_{region}_mac.json").write_text(text + "\n", encoding="utf-8")


def mac_record(region: str, build: Path) -> Path:
    log = json.loads((build / f"{SUITE}_{region}_mac.json").read_text(encoding="utf-8"))
    note = f", Excel run under {(REGIONS[region] or 'en-US').replace('-', '_')}"
    lines = [mac_head(f"{SUITE}.py mac {region}", build, f"{SUITE}_{region}", note)]
    for name in NAMES:
        held = log[name]
        lines.append(f"{name}\tstep\topen\t{held['open']}")
        if "drill" in held:
            lines.append(f"{name}\tstep\tdrill\t{held['drill'] or 'ok'}")
        for ref, grid in zip(READ[name], held["texts"], strict=True):
            lines += _texts(name, ref, grid)
        lines += _held(name, build / f"{SUITE}_{region}_{name}.mac.xlsx")
    target = CAPTURES / f"{SUITE}_{region}_mac.tsv"
    target.write_text(headed(COLUMNS, lines), encoding="utf-8")
    return target


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("action", choices=["base", "job", "record", "mac", "mac-record"])
    parser.add_argument("region", nargs="?", choices=[*REGIONS], default="de")
    parser.add_argument("path", nargs="?", default="")
    args = parser.parse_args()
    if args.action == "base":
        for name in ("windows", "mac"):
            edited(name, path_of(name))
        mixed(path_of("mixed"))
    elif args.action == "job":
        stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
        print(job(args.region, Path(args.path), stamp))
    elif args.action == "record":
        print(record(args.region, Path(args.path)))
    elif args.action == "mac":
        mac(args.region)
    else:
        print(mac_record(args.region, Path(args.path)))


if __name__ == "__main__":
    main()
