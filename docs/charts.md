# Charts

xlcraft adds a chart to a sheet as Excel's Insert > Chart does, reads the charts a workbook holds,
changes them as Excel changes them, and copies and deletes them. It writes a chart's data into the
file too, so a program that does not recalculate shows the chart as it is.

The examples below run one after another on this workbook:

```python
import xlcraft
from xlcraft import ChartAxis, ChartSeries, DataLabels, ErrorBars, Gradient, Trendline

book = xlcraft.new()
book.rename_sheet("Sheet1", "Data")
sheet = book["Data"]
sheet.set_values("A1", [
    ["Region", "Q1", "Q2", "Q3"],
    ["North", 10, 24, 8],
    ["South", 13, 22, 9],
    ["East", 16, 20, 12],
    ["West", 19, 18, 17],
])
```

## Adding a chart

Give the cell of the chart's top-left corner, its kind and its range. The kinds are `"column"`, `"bar"`,
`"line"`, `"pie"`, `"scatter"`, `"area"`, `"doughnut"`, `"radar"` and `"stock"`, each the first chart of
its gallery in Excel for Windows' Insert > Chart. A stock chart is the high-low-close one: its range
holds three series, the high, low and close prices in that order, and a range that gives another number
of series is refused (`chart.data`). So is a range whose first column holds plain numbers under a header:
Excel and xlcraft alike read that column as a fourth series, not as labels. A radar chart's legend is at the top. A doughnut has Insert > Chart's hole
of 75 percent (`hole_size=` takes 10 to 90); Excel for Mac's menu has no doughnut, and a pie made a
doughnut has a hole of 50 on both platforms. A pie or doughnut of several series colors each one point by
point, as Excel does; a doughnut shows them as rings. The category axis is the one Insert > Chart builds
of the first series' categories: a date axis in the cells' format for dates, a text axis for text and
other numbers, no number format where the range has no labels.

```python
name = sheet.add_chart("F1", "column", "A1:D5")
assert name == "Chart 1"
```

The range is read as Insert > Chart reads it: which way the series run, which cells name them and
which are the categories. A blank among the labels stays a label without a text. The last label and the
last name decide, though: where the last label is blank or a number, Excel plots the column of labels as a
series, and so does xlcraft; give `series=` to say which cells are what. `series_in="rows"` or `"columns"`
overrides the direction. The title and the
legend are Excel's automatic ones unless you give your own; `None` leaves them out.

```python
sheet.add_chart("F17", "line", "A1:D5", name="By quarter", series_in="rows",
                title="Units by quarter", legend="right")
```

To choose each series yourself, give `series=` in place of the range. A title or a name that
starts with `=`, such as `"=Data!B1"`, is read from that cell, its sheet named; anything else is a text. `=`
is written only there, where a value could be either: ranges go without it.

```python
sheet.add_chart("F33", "bar", name="Two quarters", title=None, series=[
    ChartSeries("B2:B5", categories="A2:A5", name="=Data!B1", color="1F77B4"),
    ChartSeries("D2:D5", categories="A2:A5", name="Third quarter"),
])
```

A scatter chart's series take `x_values` in place of `categories`:

```python
sheet.add_chart("F49", "scatter", name="Points", series=[
    ChartSeries("C2:C5", x_values="B2:B5", name="=Data!C1"),
])
```

A line among a column chart's series makes a combination, with `secondary=True` on an axis of its own:

```python
sheet.add_chart("P1", "column", name="Combo", secondary_axis=ChartAxis(min=0, max=40), series=[
    ChartSeries("B2:B5", categories="A2:A5", name="=Data!B1"),
    ChartSeries("C2:C5", categories="A2:A5", name="=Data!C1", kind="line", secondary=True,
                trendlines=[Trendline()]),
])
```

{meth}`xlcraft.Workbook.add_chart_sheet` takes the same arguments and puts the chart on a sheet of its
own. {meth}`xlcraft.Sheet.add_chart` lists every setting.

```python
book.add_chart_sheet("Chart", "pie", "Data!A1:B5")
```

## Reading charts

`Workbook.charts` gives every chart of the workbook, whatever made it, as a {class}`xlcraft.ChartView`:

```python
chart = next(c for c in book.charts if c.name == "Combo")
assert (chart.sheet, chart.kind, chart.modeled) == ("Data", "column", True)
assert chart.secondary_axis.max == 40

columns, line = chart.series
assert (columns.kind, line.kind, line.secondary) == ("column", "line", True)
assert (columns.name, columns.values) == ("=Data!$B$1", "Data!$B$2:$B$5")
assert columns.cached_values == (10, 13, 16, 19)
assert line.trendlines == (Trendline(),)
```

`modeled` says whether xlcraft reads and changes everything the chart holds, and `reasons` what keeps
it out: another kind (a bubble or a 3-D chart), a PivotChart, or a feature such as a data table. Such a
chart is still listed, kept, and follows your edits of the cells.

A series' `color` is its own color, wherever Excel's automatic color would be: the fill of a column or a
bar; the line of a line or scatter series, its markers, or both where it shows both. It is `"RRGGBB"`, a
{class}`xlcraft.ThemeColor` or a {class}`xlcraft.Gradient`, and `None` is Excel's automatic color.

```python
assert line.color == xlcraft.ThemeColor(5)  # accent 2, as Excel gives a second series
```

`"other"` is what these cannot describe: a tint, a pattern, a picture, or a line and markers in
different colors. It is only read: to keep such a color, leave `color` out of a change.

## Changing a chart

Name the chart, or give the view `Workbook.charts` gave, which also tells apart two charts of one name.
What you leave out stays as it is, formatting included.

```python
sheet.change_chart("Chart 1", title="Units", legend="top", gap_width=80,
                   value_axis=ChartAxis(min=0, max=30, number_format="0"),
                   data_labels=DataLabels(value=True, position="outside_end"))
```

This holds inside a {class}`xlcraft.ChartAxis` and a {class}`xlcraft.DataLabels` as well: the axis above keeps
its gridlines. `None` in a field is a reset to Excel's default:

```python
sheet.change_chart("Chart 1", value_axis=ChartAxis(max=None))
axis = next(c for c in book.charts if c.name == "Chart 1").value_axis
assert (axis.min, axis.max, axis.major_gridlines) == (0, None, True)
```

Each series is changed by its place, from 1:

```python
sheet.change_chart_series("Chart 1", 1, color=Gradient(("1F77B4", "FFFFFF")),
                          error_bars=ErrorBars("percent", value=10))
sheet.change_chart_series("By quarter", 2, name="=Data!A3",
                          trendlines=[Trendline("polynomial", order=2, equation=True)])
sheet.change_chart_series("Two quarters", 1, color=None)
sheet.change_chart_series("By quarter", 1, color="D62728")
assert next(c for c in book.charts if c.name == "By quarter").series[0].color == "D62728"
```

A color goes on the line of a line or scatter series and on its markers, whichever it shows, and keeps
the line's width and dashes. `None` gives Excel's automatic color back.

`trendlines=` is the whole list the series has from then on, and `None` removes them all. `error_bars=`
gives what Excel's Error Bars menu gives: bars along the value axis, and on a scatter chart along both
axes; `y_error_bars=` and `x_error_bars=` name one axis.

Series are added and removed, or the whole chart is given another range:

```python
sheet.add_chart_series("Two quarters", ChartSeries("C2:C5", categories="A2:A5", name="=Data!C1"))
sheet.remove_chart_series("Two quarters", 2)
sheet.set_chart_data("Chart 1", "A1:C5")
assert len(next(c for c in book.charts if c.name == "Chart 1").series) == 2
```

## Charts follow the cells

A chart's references move with every edit, as Excel moves them. The values the file keeps for the
chart are written when you save, where an edit reached its cells:

```python
sheet.set("B2", 99)
sheet.insert_rows(1, 2)
first = next(c for c in book.charts if c.name == "Chart 1").series[0]
assert first.values == "Data!$B$4:$B$7"

book.save("charts.xlsx")
with xlcraft.open("charts.xlsx") as saved:
    first = next(c for c in saved.charts if c.name == "Chart 1").series[0]
    assert first.cached_values == (99, 13, 16, 19)
```

## Copying and deleting

A block of cells takes its charts along when it is copied or moved, and a copied sheet its own. The
copy of a block's chart goes on reading the original's cells, as in Excel; a copied sheet's charts read
the copy.

```python
sheet.copy_range("E1:O18", "Z1")
copy = book.copy_sheet("Data", after="Data")
copy.delete_chart("Points")
sheet.delete_chart("Combo")
assert "Points" not in [c.name for c in book.charts if c.sheet == copy.name]
book.save("charts.xlsx")
```

How much of a chart a block has to cover is Excel's rule: the block must reach to within one cell of
each of the chart's edges.

## What is refused

xlcraft writes a setting only where Excel was recorded writing it. The rest is refused before anything
changes, with an {class}`xlcraft.UnsupportedError` whose `code` says why:

| Code | What it means | What to do |
|---|---|---|
| `chart.feature` | no recording shows how Excel writes this yet (the list is below) | leave the setting out, or set it in Excel |
| `chart.not_modeled` | the chart holds something xlcraft does not change; its view's `reasons` say what | change it in Excel; the rest of the workbook can still be edited |
| `chart.name_ambiguous` | two charts of the sheet have the name | give the chart itself, from `Workbook.charts` |
| `copy.drawing` | the block or sheet copied holds a drawing xlcraft does not copy: a slicer, a chart in a group of shapes, one of Excel 2016's newer kinds, or, for a whole sheet, a PivotChart | copy a block without it |

`chart.feature` covers, when adding a chart:

- an axis title read from a cell; a category axis's bounds and units, and its number format (a date
  axis's is given by `change_chart` once the chart is added, as Excel gives it after the insert); a
  logarithmic scale but on a value axis; a scatter chart's axis reversed; a secondary axis's gridlines;
- `vary_colors` but for one series of columns or bars;
- data labels of anything but the values, and a position not recorded for the chart's kind;
- a color for a pie chart's series, a gradient for a line or its markers, and `color="other"`;
- a series that reads several rows and columns;
- for an area, doughnut, radar or stock chart, anything but its title, legend, value axis gridlines and data
  labels at Excel's own place (none on a doughnut), a stacked or percent stacked area chart, and a radar
  chart's axes deleted; a radar chart's markers.

and when changing one, also:

- an axis title changed or removed, a value axis set back in order, a date axis made another kind, a
  text axis's number format (a date axis takes one), a radar chart's axis shown again;
- a title made automatic again, a stacked chart made clustered, a gap width or overlap reset to the default;
- `smooth=False`, a scatter chart's markers shown, `vary_colors=False` where colors vary;
- a series added to a line, pie or scatter chart, a chart's only series removed, and a combination's range,
  categories or labels changed;
- data labels added to a stored pie chart that has none;
- an area, doughnut, radar or stock chart's settings but its title, legend, value axis gridlines and data
  labels, a radar chart's axes deleted and an area or stock chart's date axis's number format, and a stock
  chart's series removed.

It covers a chart sheet moved, copied, hidden or shown, too. One can be renamed, deleted and made the active
sheet like any other sheet.

A setting the kind of chart does not have is a `ValueError`: an axis of a pie chart, a trendline in a
stacked one. A range of several areas, or of blank cells alone, is a {class}`xlcraft.RefusedError`
(`chart.data`).

## Where it differs from Excel

Each is explained in {doc}`differs`:

- a new chart has no style or colors part, so what is added to it later has no look of its own;
- a new chart is placed at the cell you give, not where the window is scrolled to;
- with `platform="mac"`, a combination is the one Excel for Mac's object model makes;
- a chart's stored values change only where an edit reaches them, and series that lose their cells take
  one form.

## Charts other programs wrote

Charts written by openpyxl and XlsxWriter are read, changed and copied like Excel's own. One thing to
know: such files leave some settings out, and Excel then decides by what the file says wrote it
(capture `chart_defaults`, both platforms). So Excel hides the axes of a chart that openpyxl
3.1.5 wrote, unless the script set `chart.x_axis.delete = False`, and shows those of a chart
XlsxWriter wrote.
`ChartAxis.deleted` reads what Excel shows, and `ChartAxis(deleted=False)` brings a hidden axis back.
