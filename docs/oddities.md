# Excel's own oddities, kept

Some results look wrong, and are Excel's. xlcraft gives them too, for two reasons: a file it edits should
hold what Excel would have left in it, and where it held anything else, Excel would put its own figures
back the next time it refreshed or recalculated. This page is for the moment when a number surprises you
and you want to know whose it is. Where xlcraft can give the figure you would expect, the switch is named;
such a figure lasts until Excel next refreshes the table.

Where xlcraft differs from Excel on purpose is the other list: {doc}`differs`.

## Pivot tables: figures

### A total that is empty, or leaves rows out, beside a Max, a Min or a Product

Count the customers and take the largest sale, by region and year:

| | 2025: customers | largest | 2026: customers | largest | Total customers | Total largest |
|---|---|---|---|---|---|---|
| East | 2 | 120 | 1 | 200 | 3 | 200 |
| West | 1 | 50 | 1 | 90 | 2 | 90 |
| Grand Total | 3 | 120 | 2 | 200 | *(empty)* | 200 |

There are five customers. With a Sum in the place of the Max, Excel says 5. The totals that stand in both
a total row and a total column leave out the rows where the value field holds no number.

**Switch:** `xlcraft.open(path, quirks=Quirks(pivot_incomplete_totals=False))` counts every row. **Capture:**
xlrecalc's `pivot_count_totals`, both platforms; the rule is in its
[`QUIRKS.md`](https://github.com/sheetmill/xlrecalc/blob/main/QUIRKS.md).

### Subtotals by function that show 0 or `#DIV/0!`

Give Region the subtotals Average and Min, put the Sum of Amount and the Max of Qty on the rows above it
(Σ Values first), and the years on the columns:

| | 2025 | 2026 | Grand Total |
|---|---|---|---|
| East Average | 20 | 50 | `#DIV/0!` |
| East Min | 10 | 50 | 0 |

Each year is right, and the Grand Total column is not: it should say 30 and 10.

**Switch:** `Quirks(pivot_wrong_subtotals=False)`. **Capture:** xlrecalc's `pivot_values_first`, both platforms;
which functions go wrong beside which is in its
[`QUIRKS.md`](https://github.com/sheetmill/xlrecalc/blob/main/QUIRKS.md).

### Show Details on a filtered table lists more than the cell adds up

A value filter keeps the products whose Sum of Amount is above 4, so East shows 10: product A's 10, without
product B's 1. {meth}`xlcraft.Sheet.show_details` on that cell lists both records, 11 in all. A value filter
or a Top 10 hides items and leaves their records in Show Details; a label filter, a date filter and a
timeline leave them out.

**No switch. Capture:** `pivot_drill`, both platforms.

## Pivot tables: what a refresh does

### A blank date removes the grouping

Dates are grouped by months. One date is then cleared, and the table refreshed: the grouping goes, and the
month labels with it, since the table showed Date only through them. A text among the dates does the same.
Excel says nothing; xlcraft reports it (notice `pivot.ungrouped`). Fill the cell, refresh, and group again
with {meth}`xlcraft.Sheet.change_pivot_field`.

**No switch. Capture:** xlio's `pivot_group_changes` and xlrecalc's `pivot_group_kinds`, both platforms.

### A report filter moves on to another item

The report filter shows North, and no row of the source is North's any more. The refreshed table shows
West: the next item that has records, with its figures. Excel says nothing; xlcraft names the item gone
and the one shown (notice `pivot.lost`).

**No switch. Capture:** xlrecalc's `pivot_gone`, Windows.

### `(blank)` in a table over whole columns, and new items below it

A pivot table over `Data!A:B` keeps one empty row below the data, which shows as `(blank)`. A region added
later is a new item, and new items go last: East, West, (blank), North. Sort the field
(`PivotField("Region", sort="ascending")`) and `(blank)` stays last.

**No switch. Capture:** `pivot_whole_columns`, both platforms. A table as the source (`add_table`) grows with its
data and has no empty row.

### A new table whose columns are not fitted

A pivot table built in columns that hold a value anywhere below it keeps the columns' widths, and its
"Autofit column widths on update" is off, so refreshes do not fit them either. A table built with nothing
below it has the setting on.

**No switch. Capture:** xlio's `pivot_build`, Windows; {meth}`xlcraft.Sheet.autofit_columns` fits the columns.

### A color scale that a refresh takes away

Color a pivot table's values and the cells beside them with one rule
({meth}`xlcraft.Sheet.add_conditional_format` over both), then refresh the table: the colors are gone from
the values, and stay on the other cells. Excel tells two kinds of rule apart. One of the table's own, which its
New Formatting Rule dialog makes over cells that are all the table's values, goes where those values go,
through every refresh and change, here too. One of the sheet, over any cell beside, does not belong on a
table's values, and each refresh takes it off them. Excel says nothing; xlcraft reports it (notice
`pivot.lost`).

**No switch. Capture:** xlio's `pivot_conditions`, `pivot_conditions_more` and `pivot_conditions_selected`.
Give the values a rule of their own, apart from the cells beside.

### A rule over a group and its subtotal colors the subtotal alone

Select a group's every item and its subtotal in a pivot table and add a rule: Excel puts it on the subtotal's
cells alone, and the items stay uncolored. With the values on the rows, a rule over a subtotal reaches the
group's lines of its data field too. xlcraft writes the rule where Excel does, and names the cells given and
the cells it applies to (notice `pivot.rule_cells`).

**No switch. Capture:** xlio's `pivot_conditions_selected`. Add a rule over the items and another over the
subtotal.

### Captions covered by merged labels

A table with its labels merged (`merge_labels=True`), its field headers hidden (`show_field_headers=False`)
and two values or more beside a column field: Excel merges the column labels as if the hidden row were still
there, a row too low, and each merge covers the captions of the values below it. The figures are right, and a
reader no longer sees which is the Sum and which the Count. With one value, or no column field, the merges
are right too.

**No switch. Capture:** xlio's `pivot_hidden_merges` and `pivot_display_widths`, both platforms. Show the
field headers, or leave the labels unmerged.

## Tables

### A formula in a table's header becomes `0`

Write `="Am"&"ount"` into the header cell of a table that is there, and Excel keeps the text `0`, the
column's name with it, whatever the formula gives; `0` again in the next column is `02`. A table's header
holds texts alone. xlcraft writes the same, and says so (notice `table.header_formula`). Write the text you
want instead; a table made over a row of formulas ({meth}`xlcraft.Sheet.add_table`) takes the texts they
show.

**No switch. Capture:** `overwrites_2`, both platforms.

## Sorting

### Formulas that look at another row

A column of changes, `=B3-B2`, sorted with its list: each formula moves with its row and keeps its relative
form, so it subtracts whatever row now stands above it. The result can be another number, or `#VALUE!`
where that is the header. Write the results over the formulas before the sort
where they should stay.

**No switch. Capture:** `sort_moves`, both platforms.

## Formulas

February 29, 1900, sums cut to zero by their last digits, and the other quirks of Excel's calculation are
xlrecalc's, each with its switch on {class}`xlcraft.Quirks`:
[`QUIRKS.md`](https://github.com/sheetmill/xlrecalc/blob/main/QUIRKS.md).
