# xlcraft

Edit existing xlsx files from Python as Excel makes the same edits: charts, pivot tables and
slicers, formulas recomputed, references that follow, and everything an edit does not concern kept.

```
pip install xlcraft
```

Python 3.11 or later. Documentation: https://xlcraft.readthedocs.io

It makes **pivot tables**, and changes and refreshes the ones a file has: fields, groups, filters,
calculated fields and items, Show Values As, every layout and option, with their slicers and
timelines. The tests compare them, figure by figure, with tables Excel built and refreshed itself.
The saved file opens showing its results, with nothing to refresh first.

And the rest of a day's work in a workbook:

- values, formulas and formats; whole rows and columns; named styles; sizes and merges;
- rows, columns, cells and sheets inserted, deleted, copied, moved and renamed, with every
  reference following;
- tables, sorting, filters, find and replace, conditional formats, data validation;
- charts made, read, changed and copied: series, axes, labels, trendlines and error bars;
- notes and threaded comments, hyperlinks, pictures, sparklines;
- protection, outlines, freeze panes, print setup;
- data frames, in and out.

**Status: alpha.** Names may still change. An edit that would have to write what xlcraft does not
write yet (a PivotChart's settings, say) is refused, with `UnsupportedError`, before anything changes.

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
import datetime as dt

import xlcraft
from xlcraft import PivotField, PivotGroup

with xlcraft.open("q3-sales.xlsx") as workbook:
    sales = workbook["Sales"]                          # Date, Region, Product, Amount
    sales.insert_rows(8)                               # references move as in Excel
    sales.set_values("A8", [[dt.date(2026, 7, 31), "West", "Pears", 1410]])

    report = workbook.create_sheet("Report")
    name = report.add_pivot_table(
        "Sales!A1:D14",
        "A3",
        rows=["Region", "Product"],
        columns=[PivotField("Date", group=PivotGroup("months"))],
        values=[("Amount", "sum")],
    )
    report.add_slicer(name, "Product", "H3")
    workbook.select_slicer_items("Product", ["Pears"])

    workbook.save("q3-report.xlsx")                    # values recomputed; written atomically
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

**Region.** Excel reads what is typed, and shows numbers, dates and money, by the computer's regional
settings. xlcraft follows the United States' unless `regional_settings=` gives others:
`xlcraft.open(path, regional_settings=xlformat.RegionalSettings("de-DE"))` edits as a person in Germany
does. [Working under another region's settings](https://xlcraft.readthedocs.io/en/latest/regions.html)
says what follows them, and what to look out for.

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
