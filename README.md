# xlcraft

Edit existing xlsx files through Python calls, as Excel makes the same edits, keeping what each
edit does not concern, with formula results recomputed.

```
pip install xlcraft
```

Python 3.11 or later. Documentation: https://xlcraft.readthedocs.io

**Status: alpha.** Values, formulas, formats, sizes, merges, sheets and
names; rows, columns and cells inserted, deleted, copied and moved; notes, hyperlinks, tables,
conditional formats, data validation, pictures and sparklines; data frames; and the reads all
work. Named cell styles (`apply_style`) raise `NotImplementedError`. An edit that would have to
change a part xlcraft does not rewrite yet is refused (`UnsupportedError`) before anything
changes.

What it is meant to promise, in this order:

1. **An edit does what Excel does** when a person makes the same edit: references move as Excel
   moves them, and formats and other records are added and reused as Excel adds them. Each
   behavior rests on a capture of Excel making that edit (`CAPTURING.md`).
2. **What an edit does not concern is kept:** every part of the file outside the edit stays as
   it was, byte for byte where possible. What cannot be kept is refused before anything is written, never dropped.
3. **Values are right after an edit:** formulas the edit affects are recomputed. A formula that
   cannot be computed here keeps its value and is marked for Excel to recompute when it opens
   the file.

```python
import xlcraft
from xlcraft import Font

with xlcraft.open("q3-sales.xlsx") as workbook:
    data = workbook["Data"]
    data.insert_rows(8)                                # references move as in Excel
    data.set_values("A8", [["West", 1200, 1350, 1410]])
    data.set_formula("E8", "=SUM(B8:D8)")
    data.format("A1:E1", font=Font(bold=True))         # the rest of each cell's format kept
    workbook.rename_sheet("Data", "Sales data")        # formulas that name it follow
    workbook.save("q3-sales-final.xlsx")               # values recomputed; written atomically
```

xlcraft is pure Python, built on [xlio](https://github.com/sheetmill/xlio), which reads and
writes the file's parts, [xlrecalc](https://github.com/sheetmill/xlrecalc), which parses and
recomputes formulas, and [xlformat](https://github.com/sheetmill/xlformat), which formats values
and measures text for widths and heights. It is part of the [sheetmill](https://github.com/sheetmill) project.

## Which Excel, and which way

**Platform.** Excel for Windows and Excel for Mac write some things differently: column widths
and row heights, a new workbook's defaults, a picture's size, a dialog's default colors. A
workbook follows one of them, chosen with `platform=` on `xlcraft.open` and `xlcraft.new`:
`"windows"` (the default) or `"mac"`. Each such difference rests on captures from both.

**Route.** Excel can make the same edit more than one way, and the ways can differ: a value typed
into a cell is read as a person's entry (`=` starts a formula, `1/2` may become a date), while a
script's assignment stores it as given. Each method follows one way and its documentation
names it: `Sheet.set` is a script's assignment, `Sheet.enter` is typing, `Sheet.write_text` is
pasting, `Sheet.add_conditional_format` is the New Formatting Rule dialog, and so on.

## What an edit keeps

Every part of the file an edit does not change is copied as stored, compressed bytes included:
charts, pivot tables, controls, embedded objects, extensions and parts xlcraft knows nothing
about. A part an edit changes is patched: in a sheet, only the edited cells change, and every
other element and attribute stays as written. Saving writes the modified time, and recalculation
writes the values of the formulas it recomputes. Edits that move or rename (rows, sheets,
tables) change every part that refers to what moved, as Excel does. The full statement, its
known deviations and its test:
[What an edit keeps](https://github.com/sheetmill/xlcraft/blob/main/docs/keeping.md).

## Files from strangers

Open them with `limits=xlrecalc.ReadLimits.UNTRUSTED`, which bounds what reading and recomputing
one may cost. To report a security problem, see
[`SECURITY.md`](https://github.com/sheetmill/xlcraft/blob/main/SECURITY.md).

## Development

`uv sync --group docs` then `uv run pytest`;
[`CONTRIBUTING.md`](https://github.com/sheetmill/xlcraft/blob/main/CONTRIBUTING.md)
has the pip route, the full set of checks and the commit conventions.

Most of the code is written with Claude Code, reviewed before each commit and tested against
results captured from Excel; see
[`CONTRIBUTING.md`](https://github.com/sheetmill/xlcraft/blob/main/CONTRIBUTING.md).

## License

MIT ([`LICENSE`](https://github.com/sheetmill/xlcraft/blob/main/LICENSE)).
