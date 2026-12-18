# API reference

`xlcraft.Workbook` is a workbook being edited. It is not `xlrecalc.Workbook`, the formula
engine's workbook, which computes values; xlcraft uses that engine to recompute what an edit
changes.

## Opening, creating and saving

Saving writes the whole file at once, and changes the document properties as Excel's save does:
the modified time, and the last author when the workbook was opened with `author=`.

**Who edited the workbook.** Excel records a name in several places: the creator of a new workbook,
the last author on every save, a new note's author and a new threaded comment's person. It takes
them from two sources that can differ: its "User name" option for a note's author, and the
signed-in account's name for the creator, the last author and a threaded comment's person.
xlcraft takes one name, `author=`, and writes it in all of these places, as Excel does when the two
sources are the same. It never reads a name from the system or an account. With the default, an
empty `author=`, no name is written and the file keeps the names it has.

```{eval-rst}
.. autofunction:: xlcraft.open

.. autofunction:: xlcraft.new

.. autoclass:: xlcraft.Workbook
   :members:

.. autoclass:: xlcraft.SaveReport
   :members:
```

## Sheets

**Text out: `texts` or `read_text`.** Both give each cell's displayed text, as its number
format shows it in full.

| | `texts(range)` | `read_text(range, dialect=...)` |
|---|---|---|
| Gives | rows of texts, one per cell (`list[list[str]]`) | one delimited string, rows ending CR LF |
| Use it for | working with the texts in Python | writing a TSV or CSV file, or text for another program |
| Quoting | none | Python's `csv.writer` for `"excel-tab"` (the default) or `"excel"` |

`read_text` is an export of the range's content, not a copy of Excel's clipboard. It differs from
copying the range in Excel in three ways:
- **Hidden rows and columns are included.** Excel's copy leaves them out.
- **Quoting is Python's.** A field holding the delimiter, a double quote or a line break is quoted,
  with its quotes doubled, as Excel's Save As CSV writes them. Excel's clipboard text quotes only
  a field holding a tab or a line break, and Excel's CSV clipboard format leaves a field holding
  only quotes as it is.
- **Characters are kept as they are.** Excel's CSV clipboard format uses the Windows code page,
  where a character the code page lacks becomes `?`.

**Text in: `enter`, `enter_values` or `write_text`.** `enter` reads text as if it were typed into
one cell. `write_text` spreads tab-separated text over cells, the counterpart of `read_text`, and
follows Excel's paste of text: the whole rectangle is written, so a short line empties
the cells it doesn't reach.

```{eval-rst}
.. autoclass:: xlcraft.Sheet
   :members:

.. autoclass:: xlcraft.CellView
   :members:
```

## Formats

A change to a format: every field defaults to `None`, which leaves that part of each cell's
format as it is. `Sheet.cell_format` returns the cell's whole format as a read-only snapshot.

```{eval-rst}
.. autoclass:: xlcraft.Font
   :members:

.. autoclass:: xlcraft.Fill
   :members:

.. autoclass:: xlcraft.Border
   :members:

.. autoclass:: xlcraft.Side
   :members:

.. autoclass:: xlcraft.Alignment
   :members:

.. autoclass:: xlcraft.Protection
   :members:

.. autoclass:: xlcraft.ThemeColor
   :members:
```

A cell's whole format, as `Sheet.cell_format` and `CellView.format` read it: every part resolved
(no `None`), the values in snake case. Colors read as `"#RRGGBB"`, a `ThemeColor`, an
`IndexedColor` or `"automatic"`.

```{eval-rst}
.. autoclass:: xlcraft.ResolvedFormat
   :members:

.. autoclass:: xlcraft.ResolvedFont
   :members:

.. autoclass:: xlcraft.ResolvedFill
   :members:

.. autoclass:: xlcraft.ResolvedBorder
   :members:

.. autoclass:: xlcraft.ResolvedSide
   :members:

.. autoclass:: xlcraft.ResolvedAlignment
   :members:

.. autoclass:: xlcraft.ResolvedProtection
   :members:

.. autoclass:: xlcraft.IndexedColor
   :members:
```

`xlcraft.BuiltinFormat` is xlformat's `BuiltinFormat`, the built-in number formats by name,
re-exported: `sheet.format("A1", number_format=xlcraft.BuiltinFormat.DECIMAL_2)`.

## Page setup

```{eval-rst}
.. autoclass:: xlcraft.Margins
   :members:

.. autoclass:: xlcraft.HeaderFooter
   :members:
```

## Sorting

```{eval-rst}
.. autoclass:: xlcraft.SortKey
```

## Pivot tables, slicers and timelines

```{eval-rst}
.. autoclass:: xlcraft.PivotField

.. autoclass:: xlcraft.PivotValue

.. autoclass:: xlcraft.PivotSort

.. autoclass:: xlcraft.PivotFilter

.. autoclass:: xlcraft.PivotGroup

.. autoclass:: xlcraft.CalculatedItem

.. autodata:: xlcraft.UNCHANGED
   :no-value:

.. autoclass:: xlcraft.PivotTableView

.. autoclass:: xlcraft.SlicerView

.. autoclass:: xlcraft.TimelineView
```

## Charts

{meth}`xlcraft.Sheet.add_chart` inserts a chart of a range as Insert > Chart does: the series,
their names and categories by Excel's rule for the range's shape, its automatic title and legend,
its size of 5 by 3 inches. {meth}`xlcraft.Sheet.change_chart` changes the settings of a chart the
sheet holds, {meth}`xlcraft.Sheet.set_chart_data` its range, and
{meth}`xlcraft.Sheet.change_chart_series` one series, and
{meth}`xlcraft.Sheet.add_chart_series` adds one; what xlcraft does not write yet is refused as
`chart.feature` before anything changes. `Workbook.charts` reads every chart a sheet shows, a chart sheet's
included. A chart is
*modelled* where xlcraft reads and changes every element it holds: column, bar, line, pie and
scatter charts with the base features (titles, legend, axes and gridlines, number formats, data
labels, markers, smoothing, gap and overlap, varied colors, per-point formatting, and the
formatting Excel stores beside them). Every other chart is kept as stored but for its references
and caches, which edits move and write as Excel does; an edit that reaches one is reported as
`chart.not_modelled`, and `reasons` says what keeps it out.

```{eval-rst}
.. autoclass:: xlcraft.ChartView

.. autoclass:: xlcraft.ChartSeriesView

.. autoclass:: xlcraft.ChartAxis

.. autoclass:: xlcraft.Trendline

.. autoclass:: xlcraft.ErrorBars

.. autoclass:: xlcraft.Gradient

.. autoclass:: xlcraft.DataLabels

.. autoclass:: xlcraft.ChartSeries
```

## Refusals and notices

```{eval-rst}
.. autoexception:: xlcraft.EditError

.. autoexception:: xlcraft.RefusedError

.. autoexception:: xlcraft.UnsupportedError

.. autoclass:: xlcraft.Quirks
   :members:

.. autoclass:: xlcraft.Notice
   :members:

.. autoexception:: xlcraft.EditNoticeWarning

.. autoexception:: xlcraft.UnsavedChangesWarning
```

## Rules

```{eval-rst}
.. automodule:: xlcraft.cf
   :members:

.. automodule:: xlcraft.dv
   :members:
```

## Filters

```{eval-rst}
.. automodule:: xlcraft.filters
   :members:
```
