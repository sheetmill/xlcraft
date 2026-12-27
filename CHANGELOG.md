# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added
- **`regional_settings=` on `xlcraft.open` and `xlcraft.new`**, an `xlformat.RegionalSettings`
  (`RegionalSettings("de-DE")` for Germany): the workbook is edited as Excel edits it on a computer with those
  settings. What `Sheet.enter`, `enter_values` and `write_text` take is read by them, as are the texts given to
  a filter, to `find_all` and to `replace_all`; the texts read, recomputed results, validation, fitted columns,
  the groups of a pivot table's dates and charts' caches follow them (captures `region_edits` and `region_open`,
  both platforms). Formulas, numbers and number formats, those given to the API and those the file stores, stay
  in their en-US form. A currency's format is written with the region's own code, `5 €` as euros, and the other
  currency codes a file holds keep their cells' look. Without the argument a workbook is edited as in the United
  States, as before. The documentation's new page, "Working under another region's settings", says what to look
  out for and where xlcraft still differs from Excel. Germany, Spain and Mexico are captured (`region_edits_es`,
  `region_edits_mx`, `region_open_es`, `region_open_mx` and `region_more` too).
- A pivot table's label filter reads its text as Excel's dialog does in the region: in Excel for Windows, on a
  field of numbers alone, `PivotFilter("label_greater_than", "1,5")` compares with one and a half under
  Germany's settings (capture `region_labels`, both platforms). A number given to a kind that matches a part of
  the text is looked for as the region shows it. The documentation says when a text is compared as a text.
- `Workbook.regional_settings`: the settings an open workbook follows, every field filled in, as
  `Workbook.platform` tells whose Excel it follows.

### Changed
- **Requires the xlio, xlrecalc and xlformat that read a region's settings.** What they read, compute and show
  otherwise than before reaches an edit without `regional_settings=` too: the entries under Fixed on typed texts, and on
  recomputed results and sorts.
- A cell whose number format names a language shows that language's month and day names: `[$-407]mmmm` is
  `März`, where it was `March`. The texts read, fitted widths and charts' cached labels follow (xlformat).
- A binary workbook (`.xlsb`) is refused with a message that says what works: save it as `.xlsx` in Excel first.
  Before, the message named xlio, the package that reads the file. It is an `xlio.PackageError`, as before.

### Fixed
- **`Sheet.show_rows` could silently damage a sheet with form controls or embedded objects; Excel's repair of a file
  whose controls are damaged empties the sheet.** Showing rows just below the sheet's last row took the `<xdr:row>`
  tags out of their places in the sheet, one for each such row, up to two for each control or object, with no error
  or notice. 0.2.0 to 0.5.0 do so; 0.1.0 does not. With a single tag of a control gone, Excel for Windows and Excel
  for Mac find a problem and offer to repair the file: the repaired sheet has none of its cells and none of its
  controls (xlio's captures `control_rows` and `control_rows_repair`, on both platforms). What Excel does with a
  damaged object is not captured. `xlio.check`, from xlio 0.13.0 on, refuses a file whose controls lost a row; for
  objects it does not look: there, `<oleObjects>` in the sheet's part holds fewer `<xdr:row>` than `<xdr:col>`, as
  `<controls>` does. The cells are still in the file, and so is each lost row's number, as loose text, so don't save
  over it with what the repair leaves: in the sheet's XML part inside the package, the tag put back around the number
  gives the place again, `</xdr:colOff>1<xdr:rowOff>` becoming `</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>`.
- **A pivot table filtered by a slicer over months, days or hours could silently lose the choice.** 0.2.0 to 0.5.0
  rename the groups of a file saved in another language's region as they refresh it: of `Jan` and `Mai` chosen, `Mai`
  became `May` and was dropped, with its rows, from the table and the slicer; with no chosen name left (`Mai` alone, the
  hours `03` and `13`, the day `07. Jan`) the table showed every group. Such a refresh is refused now (`pivot.slicer`),
  and nothing is changed. Opened with the settings of the region that saved the file,
  `regional_settings=RegionalSettings("de-DE")` for `Mai`, it is refreshed and keeps the choice. Of months Excel keeps
  the choice (capture `region_more`, both platforms); what it does with days and hours is not captured.
- **A slicer could silently lose blank dates, and the records beyond a grouping's stated bounds,** when a file of the
  other platform's Excel was refreshed, in the United States too. They are in the groups before the first date and after
  the last, named by the short date: `<3/1/25` on the Mac and `<3/1/2025` in Windows. With one month switched off in the
  slicer, both groups are chosen, and both went from the table and its grand total. A file is affected if a slicer
  filters its groups of dates and the source has a blank date, whatever the bounds, or has dates beyond a `start=` or
  `end=` given. 0.2.0 to 0.5.0 do so. The refresh is refused now (`pivot.slicer`); opened with the `platform=` that
  saved the file, it keeps them. Where these groups hold no record, nothing is refused.
- **A refresh of a pivot table grouped by months could hide another month than the one hidden,** where months had been
  moved by hand: with `Aug` moved to the front and `Feb` hidden, `Mar` was left out and `Feb` shown, with no error, in
  the United States too. 0.2.0 to 0.5.0 do so. The months keep their order and stay hidden as in the file (xlrecalc's
  capture `german_kept_groups`, both platforms). A file saved after such a refresh has the wrong month hidden: look at
  the field's filter.
- **`Sheet.enter`, `enter_values` and `write_text` kept as text what Excel reads as a date, a time or an
  amount,** and changed formats Excel keeps, in the United States too. `2 PM`, `5 A`, `Mar/2026`, `5/Mar/2026`,
  `1 May`, `1/5/2024 2 PM` and `5 €` were texts, and are now the time, the date and the amount. A time or a
  percentage entered into a cell with a date's format gave it another; the format now stays where Excel keeps it
  (`13:45` over `yyyy-mm-dd`). In a cell with a percentage's format `$5` was 0.05 and is 5; `13:45` and
  `1/5/2024` were a hundredth of their value and are texts, as Excel's own percent entry leaves them (`13:45%`).
  What a script typed as such a text and read back as a text is a number now; `Sheet.set` stores any text as
  given (xlio's captures `over_keys_en`, `over_paste_en` and `region_keys_times_en`, both platforms).
- Recomputed results and sorts follow Excel where text is read as a number or put in order (xlrecalc): `="2
  PM"*1` was `#VALUE!` and is 0.5833; `UPPER("straße")` was `STRASSE` and is `STRAßE`; `Sheet.sort_range` put
  `łódź` and a text that begins with a dash after `z`, and puts them where Excel does.
- `Sheet.show_details` raised `ValueError` for a pivot table over a column of times without a date, leaving an
  empty sheet behind. The times are now shown as Excel shows them, in `h:mm:ss AM/PM`, or in `h:mm:ss` in a
  region of 24 hours.

## [0.5.0] - 2026-12-22

### Added
- `Sheet.add_chart` and `Workbook.add_chart_sheet` make area, doughnut, radar and stock charts
  (`kind="area"`, `"doughnut"`, `"radar"`, `"stock"`), each as Excel for Windows' Insert > Chart makes the
  first of its gallery (capture `chart_kinds_insert`, both platforms): a standard area chart
  (`grouping="stacked"` or `"percent_stacked"` for the stacked ones, xlio's capture `chart_insert_percent`);
  a doughnut with a hole of 75 percent (`hole_size=`, 10 to 90) and as many rings as series; a radar chart;
  and a high-low-close stock chart of three series, by dates, by texts, of values alone or over plain
  numbers, as Excel makes them. A range Excel refuses for a stock chart, plain numbers under a header row,
  is refused (`chart.data`; xlio's capture `chart_insert_bare`): Excel and xlcraft alike read its first
  column as a fourth series. `Sheet.change_chart` changes their titles, legends, value axis gridlines and
  data labels, and `Workbook.charts` reads them as modeled (`ChartView.kind`). A radar chart's legend is at
  the top, as Insert > Chart puts it; `DataLabels(value=True)` without a `position` shows an area, radar or
  stock chart's labels at Excel's own place.
- A radar chart's category and value axes can be deleted, by `Sheet.add_chart` and `Sheet.change_chart`
  (`ChartAxis(deleted=True)`), and a date axis takes a number format of its own by `Sheet.change_chart`
  (`ChartAxis(number_format=...)`), as Excel deletes and formats them (capture `chart_axis_more`, both
  platforms: column, line, area and stock charts; a bar chart's date axis, the column chart's element
  turned, alike). Both were refused. `Sheet.add_chart` refuses a category axis's number format with a
  message that names `change_chart`: Excel gives it after the insert, which builds the axis from the
  categories.
- The codes of refusals and notices that earlier releases gave without an entry naming them, each now in
  its method's documentation: `cells.off_grid`, `copy.table_repeated`, `filter.conditional_color`,
  `filter.dynamic`, `filter.error_column`, `filter.icon`, `filter.no_filter`, `filter.table`,
  `filter.theme_color`, `merge.discards_values`, `merge.overlap`, `merge.unmerge_new`, `outline.levels`,
  `pivot.calculated`, `pivot.change`, `pivot.destination`, `pivot.drill_disabled`, `pivot.filter`,
  `pivot.formats`, `pivot.function`, `pivot.grouped`, `pivot.left_to_excel`, `pivot.number_format`,
  `pivot.page_fields`, `pivot.shape`, `pivot.slicer`, `pivot.unverified`, `protection.password`,
  `replace.array`, `replace.formula`, `slicer.data_model`, `slicer.drawing_group`, `slicer.table`,
  `sort.color_key` and `sort.table`.

### Changed
- **Requires xlio 0.12 and xlrecalc 0.20** (`xlio==0.12.*`, `xlrecalc>=0.20,<1`): xlio's area, doughnut,
  radar and stock chart templates, the category axis Insert > Chart builds, its rings colored by point, its
  hole and hidden lines' width, and its reading of a chart's axes and labels; xlrecalc's deletion of a
  deleted sheet's own names that no formula reads. xlformat 0.16 or later, as before (`xlformat>=0.16,<1`).
- `Workbook.close` lets go of the edited package's bytes and the formula engine read from them; a closed
  workbook object held both until it was itself let go.

### Fixed
- `Sheet.add_chart` and `Workbook.add_chart_sheet` wrote dates under a text axis: a column, bar, line or area
  chart of dates now has the date axis Excel's Insert > Chart gives it, in the cells' format and by days, months
  or years as the dates fall, and a chart of a range without labels no number format on its category axis, as
  Excel writes them (xlio's captures `chart_insert_axis`, `chart_insert_units`, `chart_insert_gaps` and
  `chart_insert_more`; capture `chart_kinds_insert`; all both platforms). 0.4.0 wrote the template's text
  axis in `General` on every column, bar and line chart it made. The new kinds take Excel's axis too: a
  radar chart over dates a text axis in the dates' format, a stock chart over texts a text axis.
- A pie of several series: 0.4.0 wrote each series after the first with the colors of the first series'
  points shifted, and a pie's points past the third without colors of their own. Each series is now colored
  point by point, as Excel colors it (xlio's capture `chart_insert_axis`, a pie of two series, and
  capture `chart_kinds_insert`'s doughnuts, both recorded whole).
- `Workbook.delete_sheet` kept the deleted sheet's own names as the workbook's, reading `#REF!`. Excel
  deletes them, but for those a formula left in the workbook still reads (captures `chart_sheets`,
  `delete_other`, here and `structure_names` in xlrecalc, both platforms), and so does xlcraft now.
- A scatter chart's hidden series lines were 2.25 points wide in every workbook; Excel's width follows the
  workbook's theme version (`defaultThemeVersion`): 3 points in a workbook of version 202300, 1.5 in one of
  166925 (xlio's capture `chart_theme_version`, both platforms). A scatter chart's lines now follow it, as
  do the new stock chart's. The lines are hidden: nothing shows the width.
- `Sheet.add_chart(kind="pie", legend=None)` wrote a legend: Insert > Chart's pie has one, and it was kept.
  `legend=None` now leaves it out on every kind.
- `Workbook.save` failed in 0.4.0 after `Sheet.add_chart` or `Workbook.add_chart_sheet` where a cell the new
  chart reads was changed afterwards: `ValueError: xl/charts/chart1.xml: two changes meet in one element`.
  Every later save of that workbook object failed too, after `delete_chart` as well, and the edits not
  yet saved were lost; no file was written. The chart is now saved with the cells' new values.
- A chart kept a value that was no longer its cell's, without a notice, where a cell was changed, then
  saved or the chart's range set again, and then set back to what the opened file held: 0.4.0 saved the
  cell right and the chart with the value in between. A PivotChart did the same after a refresh. A file
  saved so is put right by Excel as it opens it; programs that show the stored values show the wrong one.
- `Sheet.add_chart`, `Workbook.add_chart_sheet` and `Sheet.set_chart_data` read a range as Excel does where a
  label or a series' name is blank, a number or an error, and where there are two columns of labels or rows of
  names. One blank label made them plot the labels as a series of zeros, and a second column of labels was
  always a series. Excel goes by the last label and the last name alone (captures `chart_label_blanks`,
  `chart_label_blanks_more` and `chart_label_blanks_corners`): a range whose last label is blank still plots
  its labels, as in Excel. The series run down the columns where more rows than columns are left for the
  values once the rows of names and the columns of labels are set aside (beside a blank top-left cell, the
  rows of names count only up to as many as the columns of labels), else along the rows; 0.4.0 compared
  the whole range's rows and columns. A range with as many rows of names as columns of labels runs as in
  0.4.0; any other can run the other way: one line of names, or of labels, with as many rows as columns or
  one row more, and with more lines of names or labels, ranges further from square. Pass `series_in=` to
  keep 0.4.0's direction.
- `Sheet.set_chart_data` keeps the chart's direction, series down columns or along rows, as Select Data does,
  where it took the range's. `series_in=` still overrides it.
- `Workbook.rename_sheet`, `delete_sheet` and `set_active_sheet` take a chart sheet; they raised `KeyError`, as
  if the workbook had none of that name (capture `chart_sheets`). `move_sheet`, `copy_sheet` and
  `set_sheet_visibility` did too, and now say that they do not take one yet (`chart.feature`).

## [0.4.0] - 2026-12-19

### Added
- **Charts.** The documentation's new page, "Charts", shows each of these with examples, what is refused
  and why, and where they differ from Excel.
  - `Sheet.add_chart` inserts a column, bar, line, pie or scatter chart as Insert > Chart does: of a
    range, read by Excel's rule for which cells are series, names and categories (`series_in=` to
    choose), or of `series=`, a list of `ChartSeries`. A line series in a column chart makes a
    combination, on a secondary axis where asked. Arguments set the title, legend, grouping, size, axes
    (`ChartAxis`), data labels (`DataLabels`), gap width, overlap, varied colors, markers, smoothing and lines.
    A title or a series' name written `"=Data!B1"` is read from that cell, and any other is a text.
  - `Workbook.add_chart_sheet` puts a new chart on a sheet of its own, as Move Chart > New sheet does.
  - `Workbook.charts` reads every chart of the workbook, whatever program wrote it (`ChartView`,
    `ChartSeriesView`, `ChartAxis`): its place, kind, title, legend, axes, and each series' references,
    stored values, color, trendlines and error bars. `modeled` says whether xlcraft can change the chart, and
    `reasons` why not. What a file leaves out is read as Excel takes it: the axes openpyxl 3.1.5 leaves
    hidden read `deleted`.
  - `Sheet.change_chart`, `set_chart_data`, `change_chart_series`, `add_chart_series`,
    `remove_chart_series` and `delete_chart` change a chart the sheet holds and keep the rest of it,
    formatting included, as Excel does.
  - A series takes trendlines (`Trendline`), error bars (`ErrorBars`) and a color, on a new chart or a
    stored one. The color goes where Excel's automatic color would: the fill of columns and bars, which can be a
    gradient (`Gradient`), the line of a line or scatter series, and its markers. What one color cannot
    describe, such as a tint, a pattern, or a line and markers in different colors, reads `"other"`.
  - Charts are copied: with their sheet by `Workbook.copy_sheet`, and with a block by `Sheet.copy_range`, or by
    `Sheet.move_range` to another sheet, which takes pictures and shapes along too. A PivotChart goes with a
    block and goes on showing its table. All of these were refused (`copy.drawing`).
  - What xlcraft cannot write as Excel does is refused before anything changes: `chart.feature` for a
    setting, `chart.not_modeled` for a chart holding what it does not change, `chart.name_ambiguous`
    where two charts of a sheet have the name given, and `chart.data` for a range that makes no chart.

### Fixed
- `Sheet.move_range` within a sheet takes along the pictures, shapes and charts its block covers, as
  Excel does. 0.3.1 left them where they were, without a notice.
- `Sheet.copy_range` copies the pictures and shapes Excel copies: those the block reaches to within one
  cell of each edge of, and none fixed to the sheet. It copied any whose top-left cell was in the
  block, and left one that began a cell outside it.
- `Sheet.insert_picture` adds a picture to a sheet whose drawing another program wrote, as
  openpyxl does for a chart; `save` raised `ValueError` there.
- A `GETPIVOTDATA` formula reading a pivot table that `delete_pivot_table` removed is computed again
  at the save, to `#REF!` as in Excel; it kept its old value.

### Changed
- **Requires xlio 0.11 and xlrecalc 0.19** (`xlio==0.11.*`, `xlrecalc>=0.19,<1`): xlio's chart model, its
  chart templates and its moves and copies of drawings, and xlrecalc's deletions that take a whole pivot
  table.
- A save writes a chart's stored values again where an edit or the recalculation changed the cells
  it reads, as Excel writes them: numbers, texts and dates in their formats (the built-in
  short date as `m/d/yyyy`, or `m/d/yy` with `platform="mac"`), blanks, errors, hidden rows and labels on
  several levels. 0.3.1 left the old ones, which programs that do not recalculate show. Every
  other chart keeps its stored values. Where xlcraft cannot work them out (a series read through a
  defined name, for one), they stay as they were, with the notice `chart.cache_kept`. To tell which
  cells changed, the first edit of a workbook with charts keeps the bytes of the file it was opened from
  in memory, as it did for one with pivot tables. They stay through every save, and `Workbook.close` lets
  them go (the end of a `with` block too); in 0.3.1 they stayed as long as the workbook object.
- A PivotChart whose table an edit or a refresh changes is written again from the table, series added
  where the table has more, as Excel writes it. One of a table with two row or column fields, or with
  values on the rows, keeps its stored values, with the notice `chart.cache_kept`. Every save writes the file's
  name into a PivotChart's source, as Excel's does.
- An edit that takes a whole pivot table removes it as Excel does, where it was refused: deleting its
  rows, columns or sheet, Clear All, Clear Contents, and a paste, copy or cut over it, each with the notice
  `pivot.lost`. A sheet's deletion takes its slicers and timelines along.
- `Sheet.delete_pivot_table` removes a table that has a PivotChart, which it refused: the chart stays as a
  plain chart showing its last values, as Excel leaves it, with the notice `pivot.chart_unlinked`.
- `Sheet.change_pivot_table` renames a pivot table with PivotCharts, or moves it to another sheet, its
  charts following; both were refused (`pivot.chart`), as they still are with a PivotChart of one of
  Excel 2016's newer kinds.
- Edits of rows, columns and sheets go through in a workbook with charts of Excel 2016's newer kinds
  (a waterfall, a map), whose references move as other charts' do; they were refused (`structure.chart`).
- A chart series whose cells an edit deletes takes the form Excel writes in a chart it has not drawn:
  its reference reads `#REF!`, as before, and its old stored values go, where they stayed. See "A
  chart's lost references take one form" in the documentation's departures from Excel.
- A correction of 0.3.1's entry on the readings an edit's steps share, which are kept and let go as they
  were in 0.3.1: `Workbook.close` lets go of every reading the thread it runs on keeps, other workbooks' too.
  Those of a thread where no workbook is closed stay for that thread's life, up to four.
- A save reports a chart that holds what xlcraft does not model, where an edit reached it, with the notice
  `chart.not_modeled`: its references and stored values are written, and the rest is kept.

## [0.3.1] - 2026-12-17

### Fixed
- A date and time with a time zone is refused up front with a `ValueError`, as a cell's value is: as
  `now=` of `open` and `new`, a pivot group's `start` or `end`, and a pivot filter's `value1` or `value2`.
  It was taken, and a later save or pivot refresh failed with a bare `TypeError`.

### Changed
- Refreshing pivot tables, and saving a workbook that holds them, take less time, with the same results:
  the steps of an edit share one reading of the workbook as written so far, where each step read it
  again. The readings stay in memory meanwhile: up to four per thread, each keeping up to 200,000 of
  its cells, let go when the workbook is closed.

## [0.3.0] - 2026-12-16

### Added
- `enter` and `enter_values` judge a cell's data validation as Excel's typing does (capture
  `enter_validation`, both platforms): a value a Stop rule forbids is refused (`validation.stop`, with the
  rule's own message), one a Warning or Information rule forbids is entered with the notice
  `validation.warning` or `validation.information` (outcome `kept`, context `rule`). A list's value is
  judged as given, where Excel's typing first completes it to an item (`ban` to `banana`): a departure,
  in `docs/differs.md`. A list given by a formula, and a rule xlrecalc does not compute, are not judged:
  the value goes in with the notice `validation.unchecked`. `set` and `write_text` stay free, as Excel's
  object model and paste are.
- A value written over a pivot table's label (`set`, `enter`, and `set_values`, `enter_values` and
  `write_text` for one cell) changes the table as Excel does, where it was refused (`range.pivot_table`;
  captures `overwrites` and `overwrites_6`, both platforms): an item takes it as its caption, unless
  another item has that name, which then moves to its place (notice `pivot.item_moved`, outcome
  `changed`, context `table`, `field`, `item`); the value's caption, the Row Labels and Column Labels
  headers and the Grand Total take it; a report filter's label takes it as the field's caption, unless
  it names a field on the rows or columns, which then moves to the report filters before that filter
  (notice `pivot.field_moved`, outcome `changed`, context `table`, `field`, `from`); a report filter's
  choice cell chooses the item. This holds on a compact table with one row field, at most one column
  field and one value, and Excel's own refusals are kept.
- `add_pivot_table` and `change_pivot_table` take `row_header_caption`, `column_header_caption` and
  `grand_total_caption` (`None` for Excel's own "Row Labels", "Column Labels" and "Grand Total"), and
  `PivotTableView` shows them.
- `copy_range` and `move_range` onto a table's header or body, which were refused (`copy.table_growth`):
  the table stays where it is, its header cells name its columns by the text the pasted cells showed, and
  formulas that name a column follow it, as in Excel (captures `overwrites` and `overwrites_2`, both
  platforms). A paste reaching the row below a table, the column after it or its totals row is still
  refused.
- `UnsavedChangesWarning`, a `UserWarning`: a `with xlcraft.open(...)` block that ends with edits never saved
  warns, where Excel asks whether to save them (capture `overwrites_5`). Nothing is saved for you; filter it
  with `warnings` like any warning.
- Notices where Excel asks before an edit (capture `overwrites_5`): `sort.neighbor` (outcome `kept`, context
  `neighbors`), a sort whose range has data in the column or row just beside it, which Excel offers to take
  in; `copy.replaces_cells` (outcome `changed`, context `destination`), a copy given one cell as its
  destination whose block replaces filled cells.
- `references.lost` also counts what `delete_name` leaves reading a name that is gone (`#NAME?` in Excel),
  and the `GETPIVOTDATA` formulas a `delete_pivot_table` leaves reading nothing (`#REF!`); where a deletion
  takes a pivot table's source, it names the tables (context key `pivot_table_names`), which can no longer
  refresh.

### Fixed
- `move_range` of a table's header cell out of the table left the header empty while the column kept its
  name; the column is now named as an emptied header (`Column1`, or the next number free), written into
  the cell, and formulas that name it follow, as in Excel (capture `overwrites_8`, both platforms).
- `add_table` numbers empty and repeated header names as Excel does, with one count along the row: `a`,
  `a`, an empty cell give `a`, `a2`, `Column3`, where they gave `a`, `a2`, `Column1` (captures
  `overwrites_3` and `overwrites_7`, both platforms). This was a known deviation.

### Changed
- **Requires xlio 0.10 and xlrecalc 0.18** (`xlio==0.10.*`, `xlrecalc>=0.18,<1`): xlio's caption of the
  Column Labels header and its merge over a spill, and xlrecalc's reading of the merges and tables a
  spill meets.
- `merge_cells` and `add_table` over cells a formula spills into are made, where they were refused
  (`range.spill`): the formula shows `#SPILL!`, as do the formulas that read it, as in Excel. A table
  with a header row is made as Excel for Windows makes it (capture `overwrites`); one without moves
  the cells down a row first (capture `overwrites_9`, both platforms). A merge over the spilling
  formula's own cell keeps it there, and one covering it off its first cell moves it there when that cell
  is empty (capture `overwrites`, Windows, and xlio's capture `spill_merge`, both platforms). Still
  refused, as no capture covers it: such a merge whose first cell holds content.
- A text over 255 characters for a table's header cell is refused (`table.column_long`), by `add_table`,
  a value written there, or a copy or move onto it; it became the column's whole name, past Excel's
  limit. Excel cuts the name and the cell's text to 255 characters (capture `overwrites_7`, both
  platforms): xlcraft refuses rather than lose part of the text.
- Refreshing a pivot table in a workbook of many tables is faster: each source sheet's cells are read once
  for all the tables on it, where they were read once a table.
- A file whose parts bind their element prefix again inside a part is edited by rows, columns, cells and
  sheets like any other; it was refused (`structure.prefix`, a code that no longer occurs).

## [0.2.0] - 2026-12-12

Pivot tables, slicers and timelines, made, changed and refreshed; sorting, filtering, find and replace;
protection, outlines and print setup; whole rows and columns formatted. The documentation's API page says
of each method which way of working in Excel it follows, and what it refuses.

### Fixed
- **`copy_range` and `move_range` lost formulas in 0.1.0, without a message, when they touched a formula
  filled down or across a range in Excel.** Excel's files keep such a formula once, in its first cell.
  Three kinds of edit went wrong:
  - copying or moving cells **onto the first cell**: the other cells of the filled range lost their
    formulas and kept their last values;
  - copying or moving **any of the other cells** without the first (`copy_range("B2", "B9")` in a column
    filled from B1), or the whole range to another sheet: the pasted cells got the values and no
    formulas;
  - moving **the first cell away**: the other cells' formulas read `#REF!`.

  Is a file of yours affected? Only if 0.1.0 saved it after one of these two calls, on a workbook Excel
  had saved. Look at the cells pasted and at the rest of the filled range: where a formula should be,
  `sheet.formula(cell)` gives `None`, or a formula with `#REF!`. Make the edit again from the original
  file. Every cell keeps its formula now.
- Setting, clearing or typing into the first cell of a formula filled down works: in 0.1.0 the next read
  or save failed with a `PackageError` ("the master of shared formula 0 is replaced"), and nothing was
  saved. So does merging cells that hold part of such a formula, which failed too.
- **Every edit of rows, columns, cells, sheets and tables works on files that name their elements with a prefix**
  (`<x:row>`), as some other programs write them; Excel opens them as any other. In 0.1.0 `delete_rows`, `insert_rows`,
  `copy_range`, `move_range` and the others left such a sheet's cells **as they were, without a message**, while tables and
  names could move. Is a file of yours affected? Only if Excel did not save it last before 0.1.0 edited it, and then
  the rows, cells or columns are where they were.
- Clearing, pasting or moving cells over a whole pivot table, or deleting rows, columns or cells that hold one, is refused
  (`range.pivot_table`, `structure.pivot_table`), where Excel removes the table: `delete_pivot_table` does. A call that asks
  for a whole sheet removes its tables, with the notice `pivot.lost`: `clear("A:XFD")` and `write_dataframe(...,
  if_sheet_exists="replace")`. In deletions: 0.1.0 deleted the cells
  and left the table's record over them. Beside a pivot table of one cell, every such edit failed with a `ValueError`.
- **A value written into part of an array formula, or into a pivot table's cells, is refused**
  (`range.legacy_array`, `range.pivot_table`), as Excel refuses it: by `set`, `enter`, `clear`, `set_values`,
  `write_text`, `write_dataframe`, `copy_range` and every other way to write a cell. 0.1.0 took it without a
  word, and the next computation or refresh put the old value back. Clearing or writing over a whole array
  formula works, as in Excel.
- **Cells that a formula spills into** follow Excel: a value there makes the formula `#SPILL!`, emptying one
  changes nothing, and replacing the formula empties the cells it filled. 0.1.0 saved the value beside the old
  results, left a hole, or left the old results behind as plain values.
- **Writing into a header cell of a table renames its column**, as in Excel, and formulas such as
  `=SUM(Sales[Qty])` follow; a formula written there becomes the text `0`, as Excel writes it (notice
  `table.header_formula`). 0.1.0 changed the cell alone, by `set`, `enter`, `clear` and every other way to write a
  cell, and **Excel does not open such a file without repairing it** (capture `overwrites_old`).
  Is a file of yours affected? Only if 0.1.0 wrote into the first row of a table that was there already
  (`rename_table_column` was always right). Make the edit again from the original file.
- `add_table` over an array formula of several cells, or over a pivot table, is refused, as in Excel. 0.1.0 made the
  table, and Excel does not open that file without repairing it either.
- `add_table` over a header row that holds formulas writes the texts they show, as Excel does, and says so
  (notice `table.header_formula`). 0.1.0 left a formula that shows a text in its cell; Excel opens those files
  without repairing them, and the table works.
- `add_table` names an empty header with the first number free, as Excel does: the second empty one of
  `a, (empty), b, (empty)` is `Column2`, where 0.1.0 counted places and wrote `Column4`.
- A total row that `add_table` refuses no longer leaves the header cells changed.
- `rename_table`, `rename_table_column` and `convert_to_range` were refused in most workbooks with a pivot table, also where
  it had nothing to do with the table.
- **Conditional formats and data validations keep their formulas and places through every inserted, deleted, copied or
  moved row, column, cell or sheet** (xlrecalc's fix, its capture `structure_rules`). In 0.1.0 such an edit could
  turn a rule that reads a cell above or at the left of its own into `#REF!`, move or delete the validation next to one
  that only shows a message, and leave a copied cell without its validation. To check a file, look for `#REF!` in
  Conditional Formatting > Manage Rules and in Data > Data Validation.
- Saving a second time over the file a workbook was opened from works: it failed with `BadZipFile` whenever
  the edits had changed the file's layout. Nothing was written wrong: the file kept what the first save wrote.
- Inserted columns take the format and width of the column at their left, and inserted cells the formats of
  those above or at their left, as in Excel; 0.1.0 left them bare. A cell that shifted cells cut out of a
  merge keeps its fill and other formats, which 0.1.0 lost.
- `autofit_columns` makes room for filter buttons and for a table's bold header, takes a text with line
  breaks in a cell without Wrap Text as the one line Excel shows, and never breaks a number over lines.
  Such columns came out too narrow.
- A column widens for a typed number as Excel widens it: for a decimal number, only when its whole part
  does not fit.
- Workbooks in fonts xlcraft has no measurements for can be edited. A column or row fitted beside an edit
  stopped it, or the save, with a `LookupError`; it is now measured in the face Excel draws instead, or
  estimated, and the save reports it (notices `font.fallback`, `font.no_metrics`). So are fonts above 72
  points, wrapped text above 24 points on Windows, and text turned by angles other than 90 degrees.
- A tab or a carriage return in a cell no longer stops its column from being fitted, and `autofit_rows`
  measures every row before it changes any.
- A width given to columns shows those among them hidden in the same session, as in Excel.
- Copying, moving, inserting, deleting, and renaming or deleting a sheet work on a workbook with a
  conditional format that covers no cell, as Excel leaves one for a pivot table's rule whose items are gone.
  They raised an `IndexError` and changed nothing.
- `clear` on whole columns or rows raised `ValueError`.
- With `platform="mac"`, a built-in style added, a note's font and a new sheet's rows were still written as
  Excel for Windows writes them.

### Changed
- **Requires xlio 0.9, xlrecalc 0.17 and xlformat 0.16** (`xlio==0.9.*`, `xlrecalc>=0.17,<1`,
  `xlformat>=0.16,<1`): the writers and the formula engine these features use.
- **A protected sheet refuses what Excel refuses**, with `RefusedError` before anything changes: changing
  locked cells (`protection.locked`), each action the protection does not allow
  (`protection.format_cells`, `protection.insert_rows` and so on), and what no option allows
  (`protection.sheet`: tables, conditional formats, validation, merging). 0.1.0 edited protected sheets
  freely. To go on editing one, `unprotect` it first, or `protect` it with `user_interface_only=True`.
- **`move_range` onto cells that hold a value or a formula is refused unless you pass `replace=True`**
  (`move.replaces_cells`). 0.1.0 replaced them silently, and every formula that read them became `#REF!`. The
  moved block's own cells don't count: `move_range("A1:B5", "A2")` works as before.
- Deleting rows, columns, cells or a sheet, and a move with `replace=True`, report the formulas, names,
  charts, conditional formats, data validations, sparklines and pivot tables that lost the cells they read (notice `references.lost`). The edit itself is
  the same.
- Inserted rows take the style of the row above as a row's, where its cells took it one by one.

### Added

**Pivot tables**
- `Sheet.add_pivot_table(source, cell, rows=, columns=, values=, pages=, ...)` makes one over a range,
  whole columns, a table or a defined name. A field is a name or a `PivotField` (its caption, subtotals,
  sort, filters, form, number format, and its items hidden, collapsed, renamed or ordered by hand); a value
  is `(field, function)` or a `PivotValue` (the eleven functions, every Show Values As form). The options
  are those of Excel's PivotTable Options dialog and Design tab: report layout, totals, styles, printing,
  what happens on a refresh. `share_cache=True` shares another table's copy of the source data.
- `Workbook.pivot_tables` reads every table as a `PivotTableView`, in the same words.
- `Sheet.change_pivot_table`, `change_pivot_field` and `change_pivot_value` change one that exists: what is
  given, with the rest as it was (`xlcraft.UNCHANGED`). They move fields, the table itself (to another sheet
  too) and its source. `Sheet.delete_pivot_table` deletes one.
- `Sheet.refresh_pivot` and `Workbook.refresh_pivots` refresh: the groups, filters, sorts, calculated fields
  and items, slicers and timelines apply anew, and the columns are fitted where the table asks for it. Every
  table sharing the source data's copy is refreshed with it, as in Excel. A source whose headers were
  renamed or that gained a column is taken as Excel takes it.
- `PivotGroup` groups dates by periods or a number of days, numbers in steps, and items by hand; in a build
  and, with `change_pivot_field(group=)`, in a table that exists.
- `PivotFilter`: label, value, Top 10 and date filters.
- Calculated fields and items: `Sheet.set_calculated_field`, `delete_calculated_field`,
  `set_calculated_item`, `delete_calculated_item`, `set_solve_order`, `CalculatedItem`.
- `Sheet.show_details` puts the records behind a cell on a new sheet, as a double-click does.
- Slicers and timelines: `Sheet.add_slicer` and `add_timeline`; `Workbook.change_slicer` and
  `change_timeline` for every setting of their tab and dialog, their place and size; `select_slicer_items`,
  `clear_slicer`, `set_timeline_range`, `clear_timeline`; `connect_slicer`, `disconnect_slicer` and the same
  for timelines; `delete_slicer`, `delete_timeline`; and the views `Workbook.slicers` and `timelines`.
- What Excel changes without a message is reported. Notices name the pivot tables whose source changed and
  that were not refreshed since (`pivot.stale`; Excel does not refresh them on opening the file either),
  what a change or a refresh took away (`pivot.lost`, `pivot.ungrouped`), the other tables or slicers it
  reached (`pivot.shared`, `slicer.shared`), and the cells in the way of a table that grew
  (`pivot.blocked`). A notice's `outcome` may now be `changed` or `stale`.
- A pivot table keeps its own formats and the conditional formats of its fields through a refresh and a
  change, where their cells go. A conditional format added with `add_conditional_format` over a table's
  values alone is the table's own, as Excel's dialog makes it, and stays on them; over a group and its
  subtotal it applies to the subtotal alone, as in Excel (`pivot.rule_cells` names the cells). One with a
  cell beside the values is the sheet's, and a refresh takes it off the values, as Excel's does (`pivot.lost`).
- What is not written is refused before anything changes: a source outside the workbook
  (`pivot.source`), PivotCharts (`pivot.chart`), tables of more than 5,000,000 value cells
  (`pivot.size`).

**Sorting, filtering, finding**
- `Sheet.sort_range` with `SortKey`: by values, a custom list, cell color, font color or icon, by rows or
  columns, over a range or a table's whole body. Formulas, formats, notes and comments move with their rows.
- `Sheet.add_autofilter`, `filter_column`, `clear_filters` and `remove_autofilter`, with the criteria in
  `xlcraft.filters`: values, comparisons, top and bottom, averages, dates, colors.
- `find_all` and `replace_all` on a sheet or the workbook, with Excel's wildcards; `find_all` looks in
  formulas, displayed values or notes.

**Sheets**
- `Sheet.protect` and `unprotect`, `Workbook.protect` and `unprotect`, with or without a password, and
  `protected` on both.
- Outlines: `group_rows`, `ungroup_rows`, `collapse_rows`, `expand_rows`, the same for columns,
  `show_outline_levels` and `set_outline_settings`.
- `set_page_setup`, `set_print_area` and `set_print_titles`, with `Margins` and `HeaderFooter`.
- `freeze_panes` and `unfreeze_panes`.
- `apply_style` applies a named cell style, the workbook's own or a built-in one. It and `format` take
  whole rows, columns and the whole sheet; `clear` of formats does too.
- `add_reply` answers a threaded comment.

**Copying and moving**
- `copy_range` and `copy_sheet` copy tables, threaded comments, pictures and shapes, each named and numbered
  as Excel names a copy. Charts are still refused.
- `move_range` moves whole rows and columns with their sizes, hiding, formats and outline levels.

**Data frames**
- `write_dataframe(freeze_panes=, autofilter=)`, as pandas' `to_excel` takes them.

**Opening**
- `now=` on `open` and `new`: the clock for `TODAY`, `NOW`, date filters and the times the file records.
- `quirks=` on both, with `xlcraft.Quirks`: which of Excel's oddities in calculation and pivot tables are
  kept, all by default.

**Documentation**
- Where xlcraft differs from Excel on purpose, and where Excel does something that looks wrong and xlcraft
  does the same.

## [0.1.0] - 2026-12-07

First release.

### Added
- `open`, `Workbook.save` (atomic; in place or to a new path; `recalculate="excel"`, `"full"`
  or `"off"`) and `close`; `Sheet.set`, `Sheet.set_values` and `Sheet.format` (a whole column or
  row is refused, `format.whole_lines`). Formulas that
  depend on edited cells are recomputed on saving; a formula that cannot be computed keeps its
  value and is marked for Excel to recompute, with a `values.left_to_excel` notice. Saving sets
  the document's modified time, as Excel does.
- `new(platform=)`: the workbook Excel's File > New makes on Windows or on the Mac, each part as
  Excel writes it but for the ids and times every new workbook gets anew; `author=` is its
  creator and last author.
- `author=` on `open` and `new`: the one name written wherever Excel records who edited the
  workbook; on saving, the last author. Empty by default, when the file keeps the names it has;
  never read from the system. The documentation says where Excel takes these names from.
- `Sheet.enter` and `enter_values` (text as typed into a cell: formulas, numbers, dates, percentages
  and the rest converted as Excel converts typed text, with the cell's number format taking part, a
  leading apostrophe marking the cell, a line break turning wrapping on) and `Sheet.write_text`
  (tab-separated text spread over cells as Excel's paste spreads it: the whole rectangle; a last LF
  adds an empty row, a last CR LF or CR none; `drop_final_break=True` drops one). A formula Excel
  does not take as typed (`=1+`, `-5-`) raises `xlrecalc.FormulaError` and changes nothing. A
  formula entered is stored as Excel stores a typed one: a dynamic array where it needs to be one.
- `set_formula` (as the formula bar takes it, spilling as in Excel 365), `set_array_formula` (a
  legacy array over its range) and `clear` (Excel's Clear menu: contents, formats, all, notes,
  hyperlinks), removing the hyperlinks, notes and conditional formats each command removes, as
  Excel does on both platforms.
- `CellView`, the read-only view `Sheet.cells` gives, is public; `BuiltinFormat` (xlformat's
  built-in number formats by name) is re-exported; `number_format=` takes a format's code or a
  built-in format's id. A date or time written to a General cell gets the built-in format Excel
  gives a typed one (14, 20, 21, 22), which follows the viewer's locale.
- Reads that see every edit made so far: `Sheet.value`, `formula`, `values`, `texts` (each value as
  its number format shows it, in full), `read_text` (the range as one delimited text, exactly as
  Python's `csv.writer` writes it for `"excel-tab"`, `"excel"` or a `csv.Dialect`; hidden rows and
  columns included unless `include_hidden=False`), `cells` and `cell_format`. A read may compute
  formulas.
- String values are spelled in lowercase snake case, as the file's camel case is not:
  `Alignment.horizontal="center_continuous"`, `Font.underline="single_accounting"`,
  `Fill.pattern="dark_grid"`, border styles such as `"medium_dash_dot"`, and a sheet's
  visibility `"very_hidden"`. A camel-case spelling is refused, naming the right one.
- `Sheet.cell_format` and `CellView.format` give xlcraft's own read types, every part of the
  format resolved (no `None`) and spelled in snake case, frozen: `ResolvedFormat`, `ResolvedFont`,
  `ResolvedFill`, `ResolvedBorder`, `ResolvedSide`, `ResolvedAlignment`, `ResolvedProtection` and
  `IndexedColor`. Fitted rows and new sheets take Excel's descent and defaults for the platform.
- Columns and rows: `set_column_width` (Column Width dialog units, stored as Excel stores them for
  the workbook's platform and Normal font), `set_row_height` (points), `hide_columns`,
  `show_columns`, `hide_rows`, `show_rows`, `autofit_columns`, `autofit_rows`, `merge_cells`
  (refusing to discard values unless `discard=True`; `center=True` for Merge & Center),
  `unmerge_cells` and `set_default_column_width` (Format > Default Width). A wrapped cell autofits
  to its widest line as it wraps at the column's width. Typing refits as Excel does:
  a number, date or formula result that does not fit widens its column, a line break refits its row
  (`refit_columns`, `refit_rows`).
- `set_row_height` stores a height as Excel does for the workbook's platform: in whole quarter
  pixels on Windows, saved rounded up to a whole twip (22.3 points is saved as 22.35), and in
  whole quarter points on the Mac (22.3 is saved as 22.25).
- Sheets and names: `create_sheet` (after the active sheet, as Excel's + button, with Excel's next
  `SheetN`; activated unless `activate=False`), `move_sheet`, `set_sheet_visibility` (refusing to
  hide the last visible sheet, `sheets.last_visible`), `set_active_sheet`, `Sheet.set_tab_color`,
  `Sheet.visibility`, `define_name` (with the Name Manager's comment) and `delete_name`.
- Structural edits: `Sheet.insert_rows`, `delete_rows`, `insert_columns`, `delete_columns` (`at` a
  number or text, `count=1`), `Sheet.insert_cells(range, shift=)` and `delete_cells(range,
  shift=)`, `Workbook.rename_sheet` and `delete_sheet`. References move on every sheet, in names,
  merges, conditional formats, validation and tables, as Excel moves them; inserted rows take the
  custom height and the formats of the row above; formulas are recomputed. Excel's refusals raise `RefusedError`
  (`rows.legacy_array`, `rows.off_grid`, `rows.pivot_table`, `rows.table_header`, `cells.table`,
  the `columns.` and `cells.` forms, `sheets.name_invalid`, `sheets.name_taken`,
  `sheets.last_visible`); where Excel for Mac makes no change and raises nothing (part of a legacy
  array, a table's header row), xlcraft refuses on both platforms. Ranges are taken as given: a
  merge cells shifted cut is unmerged. Cells shifted inside a table insert or delete its rows
  (down, up), insert its columns (right) or delete them (left), the range giving the count; starting
  before a table, or crossing its header or last data row, they are refused (`cells.table`). Notes, their boxes and
  threaded comments move with their cells; a table all of whose rows are deleted is removed.
  Drawings' anchors move (placed as the workbook's platform lays out rows and columns), charts'
  series and pivot caches follow their ranges on any sheet, pivot tables move, and so do a sheet's
  own auto filter, page breaks, sparklines, ignored errors, protected ranges, scenarios and
  watched cells. OLE objects' and form controls' anchors move, and the controls' links on any
  sheet follow their cells. A part not moved yet (a sort state, web publish items, slicers,
  custom views, ...) raises `UnsupportedError` (`structure.<part>`), before anything changes.
- Copies and moves, as Excel's object model makes them on the ranges given:
  `Sheet.copy_range(source, destination)` and `Sheet.move_range(source, destination)` (a
  destination cell or range, on this sheet or another; a whole multiple of the block's size is
  filled with it, any other size takes it once at its top-left), and `Workbook.copy_sheet(name, *,
  before=, after=, activate=True)` (one of `before` and `after` required; named `Data (2)` as Excel
  names it, its names and notes copied, its ignored errors dropped as Excel's copy drops them). A copy's formulas shift their relative references; a
  move's references follow it on every sheet, in names and in charts; notes go with their cells.
  Excel's refusals raise `RefusedError` (`range.legacy_array`, `range.off_grid`, `range.merged`,
  a copy onto or a move of part of a merge); parts not written yet raise `UnsupportedError`
  before anything changes (`copy.table`, `copy.table_growth`, `copy.threaded_comments`,
  `copy.hyperlink`, `copy.drawing`, `copy.conditional_format`, `copy.pivot_table`,
  `copy.line_sizes`, `copy.sheet_name`, and `structure.ole_objects` or `structure.controls` from
  a sheet holding OLE objects or form controls, which Excel copies or moves with their cells).
- Tables: `Sheet.add_table(range, *, name=None, style=None, header=True, totals=False)`, as Excel's
  Create Table makes one: header cells left empty, numbers and repeated names written as Excel
  names them (`Column1`, `"2024"`, `Name2`), the workbook's default table style, and with
  `totals` Excel's total row (`Total` and a `SUBTOTAL(109, ...)` of the last column, computed by the formula engine). Without a
  header row, the range moves down one row through the first empty row below it and `Column1`,
  ... go above, as Excel does. A total row Excel's capture does not cover is refused
  (`table.totals`).
- `Workbook.convert_to_range(table_name)`, as Convert to Range (a table's name is the
  workbook's, so the workbook finds it on any sheet): the table goes, its cells keep their
  values and take the table style's look into their own formats, as Excel writes them. Every
  formula naming the table, on any sheet, in another table's column or total formulas and in
  defined names, names the cells instead, as Excel rewrites them (a this-row reference reads the
  formula's own row). A calculated column's data format is not drawn into its
  cells, as Excel converts one. A table of another kind or with other formats of its own is
  refused (`table.convert`), as is one a pivot cache, slicer or query names (`structure.*`).
- `Workbook.rename_table(table_name, new_name)` and `Workbook.rename_table_column(table_name,
  column, new_name)`, as Table Design's Table Name box and typing a header: every structured
  reference follows, on every sheet, in every table's formulas and in defined names, text naming
  the table aside. A name Excel does not take is refused (`table.name_invalid`,
  `table.name_taken`, `table.column_taken`, `table.column_empty`).
- `fill_table_columns=True` on `xlcraft.open` and `xlcraft.new`: a formula set or typed in a
  table's data row fills its column and becomes its calculated column formula, as Excel's "Fill
  formulas in tables to create calculated columns" does (on by default, as in Excel); `False`
  sets the one cell. The filled cells without a number format of their own take the typed
  cell's number format, and nothing else of its format, and the column records it as its data
  format (`dataDxfId`), as Excel fills them (capture `table_dxf`, both platforms). A formula is stored as Excel stores it, every structured
  reference naming its table (`[@Amount]` typed in table `Tb` is `Tb[[#This Row],[Amount]]`).
- Notes and threaded comments: `Sheet.set_note(ref, text, *, author=None)` and `delete_note(ref)`,
  `Sheet.add_comment(ref, text, *, author=None)` and `delete_comment(ref)`, written as Excel adds
  them, each box where Excel places a new note's box. `author=None` takes the workbook's
  `author=`. `set_note` on a cell that has a note replaces its text, keeping its author and box,
  as Edit Note does; a note and a threaded comment are not mixed on a cell.
- Hyperlinks: `Sheet.set_hyperlink(ref, target, *, text=None, tooltip=None)`, as the object
  model's `Hyperlinks.Add` adds one: a URL, e-mail address or path, or `"#Sheet2!A1"` for a place
  in the workbook; the cell takes Excel's Hyperlink cell style, and the text Excel gives it (the
  target in an empty cell, a value kept). A link over several cells is refused (`link.range`).
- Conditional formats: `Sheet.add_conditional_format(range, rule, *, position="first")` with the
  rules of `xlcraft.cf` (`CellIs`, `Formula`, `Text`, `DateOccurring`, `Blanks`, `NoBlanks`,
  `Errors`, `NoErrors`, `Duplicate`, `Unique`, `Top10`, `AboveAverage`, `ColorScale` with its
  `two()` and `three()` presets, `DataBar`, `IconSet`, and `Stop` for their points), each with
  the New Formatting Rule dialog's defaults and written as the dialog writes it (a data bar with
  its Excel 2010 twin); `"last"` places a rule below the sheet's others, as the object model
  does. `Sheet.clear_conditional_formats(range)` takes cells out of every format, as Clear Rules
  does. A rule's own format (`font=`, `fill=`, `border=`, `number_format=`) is written as its
  differential format; given none, a rule that formats cells takes the dialog's on the Mac (Light
  Red Fill with Dark Red Text) and none on Windows. A color scale's points without a color take
  the dialog's colors for the platform.
- Data validation: `Sheet.add_data_validation(range, rule)` with the rules of `xlcraft.dv`
  (`WholeNumber`, `Decimal`, `Date`, `Time`, `TextLength`, `List`, `Custom`), the dialog's
  settings as keywords (`allow_blank`, `show_input`, `input_title`, `input_message`,
  `show_error`, `error_title`, `error_message`, `error_style`). Bounds are numbers, dates and
  times, or formulas as typed; a formula naming another sheet goes in the Excel 2010 extension,
  as Excel writes it. Cells already validated take the new rule as the dialog gives it them: the
  range is cut from every rule and the new rule follows the others (where the range is a rule's
  whole range, Excel keeps its place in the file: a known deviation of order).
  `Sheet.clear_data_validation(range)` cuts the range from every rule, as Clear All does.
- `Sheet.insert_picture(ref, image, *, width=None, height=None, alt_text=None)` inserts a picture
  over the cells from `ref`, as Insert > Pictures does, and returns its name.
  Its size is the one Excel gives it on the workbook's platform: the picture's own resolution (a
  JPEG's EXIF resolution first), without one 96 dpi on Windows and 144 dpi on the Mac, which
  floors to whole points; an EMF by its frame. Its anchor is where Excel puts it, through
  xlformat's `SheetGrid`. A WMF is sized by its own inches (on Windows Excel's size follows the
  screen's reported resolution, which differs between machines). A picture Excel's dialog marks for print (shown
  at 220.5 ppi or more, across or down) is marked the same way, its bytes kept as given where Excel
  would store a smaller resampled copy: a documented deviation.
- Sparklines: `Sheet.add_sparklines(location, data, *, kind="line", markers=False,
  high_point=False, low_point=False, first_point=False, last_point=False, negative_points=None,
  show_axis=False, empty_cells="gap", show_hidden=False, right_to_left=False, color=None)`, as
  Insert > Sparklines makes a group: one sparkline per row of `data` (per column when `location` is
  a row), each reading its cells on their sheet; the dialog's defaults, negative points shown for
  win/loss. A location or data the dialog refuses raises `ValueError`.
- Data frames: `Workbook.write_dataframe(frame, sheet_name, *, if_sheet_exists="error",
  startrow=0, startcol=0, index=True, header=True, na_rep="", inf_rep="inf", index_label=None,
  columns=None)` and `Sheet.write_dataframe(frame, top_left="A1", *, index=True, header=True,
  na_rep="", inf_rep="inf", index_label=None, columns=None)`, laying the cells out as pandas'
  `to_excel` does (checked against pandas 3.1 cell by cell: missing values, infinities, its date,
  date-and-time and duration formats, an unstyled header, each keyword) without losing anything
  else in the workbook. A text starting with `=` stays a text, as `set` stores it, where pandas'
  writers make it a formula. A pandas frame is read through `columns`, `index` and `itertuples`, a Polars frame
  through `columns` and `iter_rows`; neither package is imported. `if_sheet_exists` follows
  pandas' append mode, except that `"replace"` clears the sheet in place (Clear All) where
  pandas deletes and re-adds it, so formulas naming the sheet keep working. A frame with
  several levels of columns or index is refused (`frame.multi_index`).
- Documentation: "What an edit keeps" (every part an edit does not change is copied as stored, a
  changed part is patched, and what saving, recalculation and structural edits change; tested
  over every captured workbook), "Data frames" and "Pictures"; `CAPTURING.md` lists every capture
  of Excel the behavior rests on, the command that regenerates it, and the known deviations.

### Known limits
- Named cell styles (`Sheet.apply_style`) raise `NotImplementedError`.
- `write_dataframe` does not take `float_format`, `merge_cells`, `freeze_panes` or `autofilter`,
  and refuses a frame with several levels of columns or index (`frame.multi_index`).
- An edit that would have to change a part not rewritten yet raises `UnsupportedError` before
  anything changes; the codes name the part.
- Known deviations from what Excel writes (unused shared strings, cell and differential formats
  kept; the calculation chain not rebuilt; formulas that cannot be computed left to Excel; the
  save folder never written; a marked picture's bytes kept; a WMF on Windows sized by its own
  inches; a validation rule's place in the file) are listed with their evidence in
  `CAPTURING.md`.

[Unreleased]: https://github.com/sheetmill/xlcraft/compare/v0.5.0...HEAD
[0.5.0]: https://github.com/sheetmill/xlcraft/compare/v0.4.0...v0.5.0
[0.4.0]: https://github.com/sheetmill/xlcraft/compare/v0.3.1...v0.4.0
[0.3.1]: https://github.com/sheetmill/xlcraft/compare/v0.3.0...v0.3.1
[0.3.0]: https://github.com/sheetmill/xlcraft/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/sheetmill/xlcraft/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/sheetmill/xlcraft/releases/tag/v0.1.0
