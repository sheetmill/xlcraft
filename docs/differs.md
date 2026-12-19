# Where xlcraft differs from Excel on purpose

xlcraft makes an edit as Excel makes it, unless something below says otherwise. Excel has a person in
front of it, who sees the result, answers a question or presses Undo; a script has none of these. So
xlcraft refuses, or says what happened, where Excel asks or stays silent, and a call's result does
not depend on what is selected or on another object it never named. What it cannot keep as Excel
keeps it is another list, under "Known deviations" in {doc}`keeping`; and what looks wrong in Excel
itself, and is the same here, is in {doc}`oddities`.

## A new pivot table shows what the call asks for

Excel keeps one copy of the source data (a cache) for all the pivot tables built over the same range,
and a grouping belongs to that copy. So in Excel, if one table groups Amount into ranges, a second
table built over the same data shows ranges too. {meth}`xlcraft.Sheet.add_pivot_table` makes a new
table show what its call asks for, whatever other tables have: it shares a copy only where the
groupings agree and the copy holds the source as it is now, and otherwise makes its own. **This
differs from Excel**, whose Insert > PivotTable shares the copy without a word (capture
`pivot_share_cache`, both platforms), an old one too with Auto Refresh off (`pivot_auto_refresh`).
`share_cache=False` always makes a separate copy.

Tables that share a copy are grouped, ungrouped and refreshed together from then on, as in Excel, and
a slicer can connect only tables that share one. To have two tables share after a change of the
source, call {meth}`xlcraft.Workbook.refresh_pivots` first; to regroup both, share, then call
{meth}`xlcraft.Sheet.change_pivot_field` with `group=`.

## A pivot table's change says what it took with it

Removing a value field in Excel also removes the other fields' sorts and filters by it; moving a
field to the report filters removes its own filters; and the item chosen in a report filter is
forgotten when the field moves. Excel says nothing. xlcraft does the same, and reports a notice
(`pivot.lost`) listing everything the change removed that the call did not name. Where filled cells are in the way of a table that grows,
xlcraft does as Excel does: it overwrites nothing and leaves the table as one `#SPILL!` cell; the notice
`pivot.blocked` names the cells to clear before {meth}`xlcraft.Sheet.refresh_pivot`.

## A pivot table is refreshed when you ask

Excel for Windows refreshes a pivot table with Auto Refresh on as soon as a person types into its
source (capture `pivot_auto_refresh`). Here neither {meth}`xlcraft.Sheet.set` nor
{meth}`xlcraft.Sheet.enter` nor {meth}`xlcraft.Workbook.save` refreshes one: a refresh can move and
reshape a table, so the call for it is yours, {meth}`xlcraft.Workbook.refresh_pivots`. Excel does not
refresh the table when it opens the file either, so a save names every table left older than a source
changed here (notice `pivot.stale`). A source whose formulas look up the pivot table itself changes
with each refresh: it can need a second `refresh_pivots()`, and the notice comes back until it has had one.

## Dates are not grouped unless you ask

When a person adds a date field to a pivot table, Excel for Windows groups it by itself, unless that
is turned off in Excel's options: dates from November 2023 to February 2025 became Years, Quarters and
Months (xlio's capture `pivot_autogroup`).
Here, as in Excel's object model, `rows=["Date"]` gives the dates themselves, so the result does not
depend on one person's options. To group them, ask for the periods:

```python
PivotField("Date", group=PivotGroup(("months", "years")))
```

## Formulas that lose their cells are counted

Delete a row, a column or a sheet, and the formulas elsewhere that read only its cells show `#REF!` for
good. In Excel a person sees that and presses Undo; Excel itself says nothing. xlcraft makes the same
edit and the same `#REF!`, and reports it: the notice `references.lost` says how many formulas, names,
charts, rules, sparklines and pivot tables the edit broke, and where the first formulas are. It counts
what this edit broke, not what was broken before. {meth}`xlcraft.Sheet.delete_rows` has the details.

## A chart's lost references take one form

When an edit deletes every cell a chart's series reads, its sheet, or a column of its data, the series
keeps a reference reading `#REF!` (`S!#REF!`, `#REF!` for a deleted sheet). Excel writes the rest in
one of two forms, depending on whether it has drawn the chart since the workbook was opened, which
nothing in the file says: a chart on the sheet the workbook opens on, or one shown later, gets one
point `1` as its values and `#REF!` as its name wherever a reference was lost, and lost categories
are moved into an extension; in a chart Excel has not drawn, a lost reference to an area of a sheet
has no cache (only a deleted sheet's reference, or one of several areas, gets the one point), and lost
categories become a multi-level reference without one (capture `chart_undrawn`, both platforms;
`chart_structure` for the drawn form). Excel for Mac also writes the drawn form for some charts it has
not shown, for a reason nothing in the file or the call gives (`chart_undrawn_rule_mac.tsv`). xlcraft writes the second form for every chart, whichever sheet is shown. **This differs
from Excel** for the charts Excel writes in its drawn form: the drawn form makes up points and a name that a
program reading the caches would show as data. Excel draws such a chart again from its references
when it shows it, so it looks the same either way. Excel also rewrites some of a chart's formatting
when the chart loses references (a legend's overlay, a line's markers): xlcraft keeps the formatting
as stored.

## A new chart carries no style or colors part

Excel's Insert > Chart writes a chart with a style part and a colors part (`chartStyle`,
`chartColorStyle`), which say how the chart's formatting buttons restyle it. A chart xlcraft adds
has neither: they are Microsoft's own authored style definitions, substantial ones, and a chart does
not need them. **This differs from Excel** in those parts only: Excel opens the chart without them, draws it
alike, and does not write them when it saves the workbook (xlio's capture `chart_add`, both platforms).
What is added later to a chart without a style part (a legend, gridlines, a trendline) has no look of its
own, in Excel as here (capture `chart_change`, both platforms); what {meth}`xlcraft.Sheet.add_chart`
makes with the chart has Insert > Chart's.

## A combination on the Mac is the object model's

A line among a column chart's series is written as Insert > Combo makes it, as captured on Windows
(xlio's `chart_features`). With `platform="mac"` it is written as Excel for Mac's object model makes a
series of a column chart a line, with another gap width, overlap and tick marks: what Insert > Combo
writes on the Mac has not been captured, so whether this **differs from Excel** there is not known.

## A new chart is placed at the cell given

Insert > Chart puts a new chart where the window shows it. {meth}`xlcraft.Sheet.add_chart` puts its
top-left corner at the cell the call gives, at Insert > Chart's size.

## A chart's cached values change where an edit reaches them

A chart part keeps the values it last read beside each reference, which programs that do not
compute formulas show. Excel writes them all again from the cells at every save, also a save
without any edit, a stale cache included (capture `chart_caches`, both platforms). xlcraft writes a
series' cache again only where an edit or the recalculation changed the cells it reads, or moved
its reference; a save without edits keeps every chart part as it was. **This differs from Excel**
for caches that disagreed with their cells before the edit: Excel draws the chart from its cells
either way.

A series the file gives no cache at all (as files from other programs do) keeps none, unless an
edit moves its reference, where Excel's save writes one for it. **This differs from Excel**, so that
an edit elsewhere in such a file leaves its charts' parts as they were.

A pivot chart is written from its pivot table where an edit or a refresh changed the table, as
Excel writes it after a refresh (captures `pivot_chart_refresh` and `pivot_chart_shapes`, both
platforms): a series a value or a column item, reading the table's item rows and its grand total
row, its caches holding the items alone. Excel writes that form at any save; xlcraft where an edit
reaches the table. A pivot chart of a table of two row or column fields, or of values on the rows,
keeps its caches, reported as `chart.cache_kept`: no capture shows Excel's form for those yet.

## Refused where Excel would drop or ask

- {meth}`xlcraft.Sheet.move_range` onto cells that hold a value or a formula is refused unless the call
  says `replace=True`. Excel asks when the cells are dragged there ("There's already data here. Do you
  want to replace it?", capture `overwrites`, Excel for Mac) and not at a cut and paste. The moved
  block's own cells don't count, so moving a block down one row needs no `replace`.
- Over part of a pivot table Excel refuses clearing, pasting or deleting, and so does xlcraft, except
  for its labels, which a value written over changes as in Excel ({meth}`xlcraft.Sheet.set`). A
  table the edit takes whole goes, as Excel removes it (captures `overwrites`, `overwrites_4` and
  `pivot_whole`, both platforms), each with the notice `pivot.lost`. A PivotChart of it stays as a
  plain chart that shows its last values, its names, labels and values fixed as Excel fixes them (xlio's
  capture `pivot_chart_unlink`), with the notice `pivot.chart_unlinked`. **This differs from Excel** for
  Mac where the chart is on the table's own sheet: there Excel numbers the series and the labels
  (`Series1`, `1`) instead of naming them, unless the workbook opened on another sheet with a chart of the
  table; xlcraft writes the names, with `platform="mac"` too. A chart whose file holds none of its values,
  which no Excel saved, keeps its references.
- A second label, date or value filter on a pivot field is refused; Excel's menus put it in the first
  one's place.
- A pivot table over filled cells is refused where Excel asks a person whether to replace them.
- Merging cells that hold several values is refused unless the call says `discard=True`; Excel asks.
- {meth}`xlcraft.Sheet.enter` judges a list's value as given. **This differs from Excel**, whose typing
  completes the text to the first item it begins, case aside, and enters that item: `ban` becomes
  `banana`, `A` becomes `a`, `1` becomes `12` (captures `enter_validation` and `enter_validation_probe`,
  both platforms). That is the typing UI changing the caller's text, so here such a text is judged
  as it is: refused by a Stop list it is not an item of (the comparison behind the completion heeds
  case), and kept as typed where it passes (`" b"` against an inline `b`).
- A text over 255 characters for a table's header cell is refused (`table.column_long`): by
  {meth}`xlcraft.Sheet.add_table`, by a value written there, and by a copy or move onto it. **This
  differs from Excel**, which cuts both the column's name and the cell's text to 255 characters, by
  the object model as by typing, without a word (capture `overwrites_7`, both platforms): the caller
  would lose text they did not ask to lose.

Making a table over a header row of formulas is not refused, though Excel asks there too: the formulas
become the texts they show, which loses one call's work at most, and the notice `table.header_formula`
names the cells.

## Not checked yet

{meth}`xlcraft.Sheet.enter` judges a cell's data validation as typing does (capture `enter_validation`),
but for a list given by a formula (`OFFSET`, a spill) and a rule xlrecalc does not compute, whose value
it enters with the notice `validation.unchecked`. {meth}`xlcraft.Sheet.set` stays free of validation, as
Excel's object model is.
