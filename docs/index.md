# xlcraft

xlcraft edits existing xlsx files through Python calls, as Excel makes the same edits: references
move as Excel moves them, formats are added and reused as Excel adds them, everything an edit
does not concern stays as it was, and formula results are recomputed.

It makes pivot tables, and changes and refreshes the ones a file has, with their groups, filters,
calculated fields, slicers and timelines: the file opens showing their results, as a refresh in
Excel leaves them. It makes {doc}`charts <charts>` too, and reads, changes and copies those a file has.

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

Where to look:

- {doc}`api`: every method, the way of working in Excel it follows, and what it refuses.
- {doc}`keeping`: what an edit keeps of the file.
- {doc}`differs`: where xlcraft differs from Excel on purpose.
- {doc}`oddities`: results that look wrong and are Excel's own.
- {doc}`regions`: working under another region's settings, such as Germany's: what is typed, shown
  and saved.

xlcraft is pure Python, built on [xlio](https://github.com/sheetmill/xlio) (the file's parts),
[xlrecalc](https://github.com/sheetmill/xlrecalc) (formulas and recalculation) and
[xlformat](https://github.com/sheetmill/xlformat) (formatted values, widths and heights).

**Status: alpha.** Names may still change.

```{toctree}
:maxdepth: 2

api
keeping
differs
oddities
regions
frames
pictures
charts
changelog
```
