# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added
- `refresh_pivot` and `refresh_pivots` refresh a table whose source renamed a header or gained a
  column, the cache's fields rebuilt as Excel rebuilds them (xlio's captures
  `pivot_source_change` and `pivot_source_driven`, both platforms, 69 cases): matched by name
  whatever the case, a new column a field on no axis, a repeated header numbered, and a field
  gone leaving the table with its groups, filters, slicer or timeline, sorts and calculated items.
- `add_pivot_table` takes every setting Excel's build gives (xlio's capture
  `pivot_build_options`, 33 builds, each part and cell as Excel's): fields as a name or a
  `PivotField` (caption, subtotals, their place, sort by its items or a `PivotSort` by a value
  field, hidden items, repeated labels, blank lines, form, items with no data, number format, a
  report filter's items), values as `(field, function)` or a `PivotValue` (eleven functions, Show
  Values As, base field and item, name, number format; a percentage shown as `0.00%`), report
  filters, the three forms, the values field's axis and place, grand totals, texts for empty
  cells and errors, merged labels, a style (the workbook's default), calculated fields, and a
  table with no row fields. Refused: `pivot.number_format` on a field holding text (capture
  `pivot_field_formats`: Excel refuses it); `pivot.grouped` for a field grouped as it is built
  (not written yet). `PivotGroup` names grouping, to come.
- Rows refitted the way Excel fits them under styles of their own: a row with a style fits by
  that style's font in the Normal font's place (xlformat's `row_font`), its thick marks counted
  in its height and stored descent; a row without one fits by every styled column's font, beyond
  its cells too (xlformat's items 117-119).
- `Sheet.show_details(cell)`, Show Details (`Range.ShowDetail`): a new sheet of the records behind
  a pivot table's value or total cell, as Excel makes it (capture `pivot_drill`, both platforms):
  named the first free `SheetN`, just before the table's sheet and made active; the cache's records
  the cell's items name, under the report filters and without hidden items, every source column
  (calculated fields left out), ordered by every axis field's items as the table shows them; a
  table in the workbook's default style; dates as `m/d/yyyy`, other numbers General; its columns
  fitted as Excel fits them (a best-fit pass when a text or date overflows, else the headers
  widened). Refused:
  `pivot.drill_disabled` when the table's show details is off; `ValueError` for a cell that is no
  value or total cell.
- `Sheet.add_pivot_table(source, cell, *, rows=(), columns=(), values, pages=(), ...)`, as Insert >
  PivotTable makes one with its fields placed and set: its own cache, items in Excel's build order,
  values computed by `xlrecalc.pivot`, columns fitted as Excel fits a built table. `rows`,
  `columns` and `pages` take names or `PivotField` (caption, subtotals, sort, hidden items, form,
  repeated labels, blank lines, number format, report filter items, `group`), `values` `(field,
  function)` or `PivotValue` (any of the eleven functions, Show Values As, a name, a number
  format); the table's options are the report layout, where subtotals and Σ Values go, the grand
  totals, texts for empty cells and errors, merged labels, the style and calculated fields
  (captures `pivot_create`, `pivot_widths`, `pivot_build_options`). Refused: `pivot.destination`
  over a value, a table, a merge or another pivot table (capture `pivot_destination`; where a
  person would be asked to replace cells, refused rather than changed unasked),
  `pivot.number_format`, `pivot.shape`, `pivot.grouped`, `pivot.function`. Returns the table's name.
- `PivotField(group=PivotGroup(...))`: items grouped as Group Selection groups them (capture
  `pivot_group_build`, both platforms): dates by one period or several, or by a number of days;
  numbers in steps; items by hand (`by="discrete"`, `groups={"Name": [...]}`).
- `Sheet.change_pivot_table`, `change_pivot_field` and `change_pivot_value` change a pivot table that
  exists: its report layout, totals, texts, style and source, its value fields, and the settings,
  items and filters of its fields, computed from the records its cache holds as Excel computes them
  (xlio's capture `pivot_changes`, both platforms: 102 changes, each part and cell as Excel's). What
  is left out stays (`xlcraft.UNCHANGED`); a field given by its name keeps its settings, a
  `PivotField` gives them all. `cell=` moves the table, to another sheet too, and `name=` renames it
  (xlio's capture `pivot_moved`, both platforms). A field on the rows or the columns may be a value
  too, as the field list's Add to Values makes it (capture `pivot_add_values`, Windows). `rows=`,
  `columns=` and `pages=` move, add and take off fields, each with the settings, items and filters it
  had (xlio's capture `pivot_field_moves`, Windows: 136 steps, each part and cell as Excel's).
  `group=` groups and ungroups a field in every table on the cache, as Excel does (xlio's capture
  `pivot_regroup`, Windows: 25 steps), and names the other tables (notice `pivot.shared`).
- A change of a pivot table reports what it took with it that the call did not name (notice
  `pivot.lost`: sorts and filters by a value field removed, the filters of a field moved to the
  report filters, a report filter's chosen item, the table's own formats). A change or a refresh
  that filled cells keep from being drawn names them (`pivot.blocked`); Excel leaves such a table as
  one `#SPILL!` cell. Notices of one code about pivot tables are joined, one a sheet.
- `Workbook.save` reports the pivot tables whose source was changed and that were not refreshed since
  (notice `pivot.stale`, outcome `stale`, named in the save's warning): the file holds their old
  values, and Excel does not refresh them on opening it. Those Excel does refresh, "Refresh data when
  opening the file" on, are `pivot.left_to_excel`.
- `add_pivot_table(share_cache=True)`: a new table over the source of another shares its copy of the
  data (the pivot cache) where that holds what the call asks for, the groupings and the source as it
  is now, and has its own otherwise; Excel's dialog shares whatever the groupings.
- `auto_refresh=` and `show_values_row=` of `add_pivot_table` and `change_pivot_table`, and
  `PivotField(include_new_items=)`: Excel's Auto Refresh, "Show the Values row" and "Include new items
  in manual filter"; `PivotTableView` reads them.
- `refresh_on_open=`, `save_source_data=` and `missing_items_limit=` of the same two methods: "Refresh
  data when opening the file", "Save source data with file" and "Number of items to retain per field",
  which belong to the copy of the source data. With a limit of 0 a refresh drops the items the source
  no longer has.
- Every other option of Excel's PivotTable Options dialog, in `add_pivot_table`, `change_pivot_table` and
  `PivotTableView` (xlio's capture `pivot_table_options`, both platforms): `autofit_columns`,
  `preserve_formatting`, `compact_indent`, `pages_order`, `pages_per_line`, `sort_using_custom_lists`,
  `show_field_headers`, `show_expand_buttons`, `show_tooltips`, `classic_layout`, `sort_field_list`,
  `print_expand_buttons`, `print_titles`, `repeat_labels_on_pages`, `enable_show_details`, `alt_title` and
  `alt_text`; the Style Options' boxes, `row_headers`, `column_headers`, `banded_rows` and
  `banded_columns`; and `PivotField(page_break=)`.
- A pivot table over whole columns (`add_pivot_table("Data!A:D", ...)`) or a range ending below its data
  keeps the records Excel keeps: those down to the last used cell of these columns, and one blank one,
  shown as `(blank)` (capture `pivot_whole_columns`, both platforms). Two columns over 20 rows took 12
  seconds and 22 MB; `A:D` raised a `ValueError`.
- Row fields in different forms in one pivot table, compact, outline and tabular, in a build and a refresh
  (xlio's capture `pivot_mixed_forms`, both platforms); `pivot.layout` is gone.
- `Quirks(pivot_incomplete_totals=False)`: every row counted in the totals of a pivot table that shows a
  maximum, a minimum or a product, where Excel leaves some out.
- The documentation lists where xlcraft differs from Excel on purpose, and where Excel itself does
  something that looks wrong and xlcraft does the same.
- A refresh names the report filter whose item left the source, and what it shows now (notice `pivot.lost`).
- `Workbook.pivot_tables`: every pivot table as a `PivotTableView`, its fields, values and options in
  `add_pivot_table`'s words (so one can be edited and given back), with each field's `items` and
  what grouped fields are grouped by (`groups`). Read for every table of the captures, and made again
  from what is read.
- `PivotField(collapsed_items=, item_captions=, item_order=)`: items collapsed, renamed and in an
  order by hand; `PivotSort(at={"Year": 2024})`, a sort by the values at one item of the other axis;
  `PivotValue(base_item=)` takes any item of the base field, or `"(previous)"` and `"(next)"` as
  Excel's list shows them (xlio's captures `pivot_changes` and `pivot_options`, both platforms).
  Every setting that names an item the field has not is a `ValueError`.
- The grand totals' flags are named as Excel's UI and object model name them (capture
  `pivot_grand_totals`): `grand_totals_for_rows` is the Grand Total column at the right,
  `grand_totals_for_columns` the row at the bottom. The file format names them the other way round.
- A percentage Show Values As form takes `0.00%` where no number format is given, each of the nine
  (capture `pivot_show_as_formats`).
- Items with no data shown ("Show items with no data") in a build and a refresh, each with its
  line and empty values, as Excel shows them; a refresh left them out (xlrecalc's capture
  `pivot_show_all`).
- A refresh applies a table's label, value, Top 10 and date filters, as Excel's does (xlrecalc's
  capture `pivot_filter`, both platforms); it ignored them, and wrote every item. `pivot.filter`
  where no capture settles Excel's result. Dates are compared whole or with
  their times as the filter says (xlrecalc's capture `pivot_whole_day`, both platforms).
- Pivot tables that slicers and timelines filter, tables with calculated items and tables sharing
  a cache are refreshed (xlio's captures `pivot_slicers`, `pivot_slicer_states` and
  `pivot_calc_items`, both platforms). Refreshing a table refreshes every table on its cache, as
  Excel does. `pivot.slicer` and `pivot.calculated` where Excel refuses or no capture settles it;
  `pivot.shared_cache` is gone.
- Show Details on tables with label, value and date filters, timelines and calculated items, as Excel
  makes it (capture `pivot_drill`, both platforms): label and date filters and timelines leave records
  out, value and Top 10 filters do not. Records come in Excel's order among equals and by the innermost
  row field first; a date with a time shows it; an error value in a record no longer stops it.
- `Sheet.change_pivot_field(table, field, filters=)`, `PivotField(filters=)` and `PivotFilter`: label,
  value, Top 10 and date filters set on a pivot table or given as it is built, as Excel's object model
  sets them (captures `pivot_set_filters` and `pivot_two_filters`, Windows).
  `add_pivot_table(allow_multiple_filters=)`: "Allow multiple filters per field".
- Slicers and timelines: `Sheet.add_slicer` and `add_timeline`; `Workbook.select_slicer_items`,
  `clear_slicer`, `set_timeline_range`, `clear_timeline`, `delete_slicer`, `delete_timeline`,
  `connect_slicer`, `disconnect_slicer`, `connect_timeline` and `disconnect_timeline`, as Excel
  makes each edit (xlio's captures `pivot_slicers` and `pivot_slicer_edits`, Windows).
- Tables with a slicer beside a label, value, date or Top 10 filter are refreshed (xlio's capture
  `pivot_slicer_filters`). A column a value filter leaves without data keeps its place, empty, as in
  Excel, and value filters apply on column fields (xlrecalc's capture `pivot_filter_axes`, both
  platforms).
- Calculated fields and items edited as Excel's dialogs edit them (xlio's capture
  `pivot_calc_edits`, Windows; xlrecalc's `pivot_citem_build`, both platforms):
  `Sheet.set_calculated_field`, `delete_calculated_field`, `set_calculated_item`,
  `delete_calculated_item` and `set_solve_order`, over the records the cache holds, in every pivot
  table on it; `add_pivot_table(calculated_items=)` and `CalculatedItem`. `pivot.calculated` for a
  formula that names no field or item, and for a field or item another one's formula names, deleted.
- An edit of a pivot table whose cache was saved without its records, and Show Details on one, are
  refused (`pivot.source`): they were computed over no records.
- A date filter a file holds on a report filter filters nothing, as in Excel.
- A pivot table whose source is a table or a defined name is refreshed, from where that is now, and
  `add_pivot_table(source="Sales")` makes one (xlio's capture `pivot_source`, both platforms).
- `Sheet.delete_pivot_table(name)`, as Clear All over the whole table (xlio's capture `pivot_remove`,
  both platforms). `pivot.chart` for a table with a PivotChart.
- `open(quirks=)` and `new(quirks=)`, with `xlcraft.Quirks` (xlrecalc's): which of Excel's quirks
  recalculation and pivot tables reproduce; all by default. `pivot_wrong_subtotals` is the one that
  gives Excel's wrong totals of subtotals by function.
- `PivotFilter("label_equals", ...)` by a text matches the text shown, by a number or a date compares
  the value; label filters take dates.
- A label filter tests the text the pivot table shows, in the field's own number format and by an
  item's new name, with the criterion its column holds; one held as a list of one text matches that
  text whole (xlrecalc's capture `pivot_number_format`, both platforms). It kept the wrong rows on a
  field with a number format.
- A refresh that finds other kinds of values than a grouping was made over (a blank or a text arriving
  among grouped dates, or the last blank leaving; a date grouped by hand gone) removes the grouping, as Excel does without a message (xlio's capture `pivot_group_changes`, both
  platforms, and xlrecalc's `pivot_group_kinds`), and reports it: the notice `pivot.ungrouped` names the fields, with the new outcome
  `changed`.
- Fields grouped by ranges or periods sort either way, and value filters compare calculated fields and
  values shown as another, in a build and a refresh (xlrecalc's capture `pivot_rest`, both
  platforms).
- Tables with filters on dates grouped by several periods, on ranges and on groups by hand are
  refreshed, and Show Details works on them (xlrecalc's capture `pivot_group_filters`, both
  platforms); `change_pivot_field` and `PivotField(filters=, group=)` set them. A date filter given
  to a field of periods goes to the dates, as in Excel.
- Columns fitted in another face than their font's own are reported when the workbook is saved, one
  notice a sheet and code naming the fonts: `font.fallback` (measured in the face Excel draws where
  the font is not installed) and `font.no_metrics` (estimated).
- A refresh writes a calculated item's formula in the form Excel saves (`East+West` as
  `Region[East]+Region[West]`), shows every item of a report filter whose slicer's only choice has
  left the source, and sorts by custom lists only where the table's option says so.
- `Workbook.slicers` and `Workbook.timelines`: read-only views (`SlicerView`, `TimelineView`) of
  each slicer's and timeline's name, sheet, field, pivot tables and choice.
- A refresh keeps the place of an item that is a date with a time; it took some for new items.
- Fields grouped by ranges or months can be sorted descending, in a build and a refresh.
- Pivot tables' columns are fitted by what Excel counts (capture `pivot_label_widths`, both
  platforms, eight Normal fonts), in a build and a refresh: the room beside labels by their depth,
  bold outer labels, each header's button (twice its room under merged labels), and in outline and
  tabular form only the innermost row field's column and those after it.
- A column fitted to a long General number counts its decimal point as a digit, as Excel does.
- Pivot tables in outline form, with outline, tabular and compact fields mixed, with three fields
  on an axis and with fields but no values are refreshed, and outline form is built beside column
  fields (xlio's captures `pivot_outline`, `pivot_header_labels` and `pivot_three_fields`, both
  platforms). Σ Values first, between or last on the rows in every form, beside subtotals by
  function and without row fields, and report filters across columns (xlio's captures
  `pivot_values_form`, `pivot_more_layouts` and `pivot_page_columns`, both platforms).
- `refresh_pivot` and `refresh_pivots` refresh tables with calculated fields (each cache
  field's formula evaluated by `xlrecalc.pivot` over each cell's sums) and with items grouped by
  hand, renamed items included (xlrecalc's captures `pivot_calc` and `pivot_discrete`, both
  platforms: every cell of the table as Excel's refresh gives it).
- `refresh_pivot` and `refresh_pivots` refresh tables with Σ Values anywhere among the row or
  column fields, beside report filters too, and formats on tables with two column fields (xlio's
  captures `pivot_values_rows` and `pivot_col_formats`, both platforms, every case).
- `refresh_pivot` and `refresh_pivots` refuse a table's own formats that xlio does not lay out
  (conditional formats, format records of shapes not captured, settings such as a gradient fill)
  with `pivot.formats`, leaving every table as it was: `refresh_pivots` writes every table in one
  call to xlio's `refresh_pivots`, which is all or nothing.
- `refresh_pivot` and `refresh_pivots` refresh tables with fields sorted by their own items,
  items filtered out of a row or column field, Σ Values first of two column fields, grand totals
  and subtotals changed, other layouts with their formats, formats on page fields (xlio's
  captures `pivot_fields`, `pivot_filters`, `pivot_values_first`, `pivot_totals`,
  `pivot_layouts`, `pivot_page_formats`, `pivot_combos`, `pivot_functions`, both platforms,
  every case xlio's own chain test writes).
- `refresh_pivot` and `refresh_pivots` refresh tables with report filters (one item chosen,
  all, or several; a chosen item that leaves the data), tables without row or column fields,
  Σ Values on the rows under two compact row fields (xlio's captures `pivot_pages` and
  `pivot_shapes`, both platforms), and fields grouped by ranges of dates (years, quarters,
  months, days, a step of days) or numbers, automatic or fixed bounds (xlio's captures
  `pivot_group`, both platforms, and `pivot_autogroup`, Windows): the groups and their bounds
  computed by `xlrecalc.pivot` with the platform's texts. Still refused: report filters alone
  (`pivot.page_fields`).
- `refresh_pivot` and `refresh_pivots` refresh tables whose values are shown as another value
  (Show Values As, every form), whose fields are sorted by a data field's values, or whose outer
  fields have subtotals by function (on lines of their own, below the group, the innermost
  field's too; in tabular form too, xlio's capture `pivot_tabular_functions`), by any of
  Excel's eleven functions, with Σ Values on the rows or the columns at
  its place, and two column fields beside two values (xlio's capture `pivot_options`, both
  platforms: its 121 cases xlio writes and xlrecalc computes, end to end); xlrecalc's
  `FILE_SHOW_AS`, `FILE_SUBTOTALS` and `FILE_DATA_FUNCTIONS` name the file's forms, xlio's
  `PivotLine` and `ALL_ITEMS` the lines. Still refused: the values field's places xlio does not
  lay out yet (`pivot.shape`), a value shown relative to a column field with subtotals beside
  two values (`pivot.function`).
- `refresh_pivot` and `refresh_pivots` refresh tables in tabular form, and label a subtotal of
  a field of dates or numbers with its item as the field's number format shows it (`31-Dec-23
  Total`, through xlformat: xlio's `PivotRefresh.item_texts`); a cache field names a custom
  number format whose code is a built-in one's by the built-in's id, as Excel does (xlio's
  captures `pivot_tabular` and `pivot_tabular_formats`, both platforms, end to end).
- `refresh_pivot` and `refresh_pivots` fit the columns a pivot table covers when its "Autofit
  column widths on update" is on, as Excel does on every refresh (xlio's capture `pivot_widths`,
  both platforms; `pivot_fit`, other styles and headers off): the table's own cells measured
  through xlformat (in the compact layout of any style, the header rows bold unless the table's
  headers are off, the grand total row bold, the label cells with their drop-down button), a
  column the table leaves keeping its width.
- `SortKey(column, *, by="cell_color" | "font_color" | "icon", color=..., icon=(set, index),
  descending=False)`: sorts by a cell's color, its font's color or its icon, one per key, as
  Data > Sort does (capture `sort_color`, both platforms): the cells with it on top
  (`descending=True`: on the bottom), each group in its order before; colors as a color
  filter reads them (conditional formats included), icons from an icon set of percent thresholds;
  the sort state's `sortBy`, a dxf per color key, the icon's set and place. Refused
  (`sort.color_key`): a theme color, by columns, a table's body, other icon thresholds.
- `sort_range` sorts a table's whole body as a person sorts a table (capture `table_sort`,
  Windows' filter button and Data > Sort A to Z; one behavior on both platforms): the table's
  own `sortState`, each key its column from the header down, none on the sheet. Part of a
  table is refused (`sort.table`): Excel sorts the whole table.
- `Sheet.sort_range(range, keys, *, header=False, case_sensitive=False, by_columns=False)` and
  `xlcraft.SortKey(column, *, descending=False, by="values", custom_list=None)`, as Data > Sort
  sorts (xlrecalc's capture `sort_order`, and `sort_moves`, `sort_more`, `sort_state`, all both
  platforms, end to end): values in Excel's order on the workbook's platform, errors tied,
  blanks last either way, ties kept in order; formulas re-anchored with their rows; formats,
  notes, threaded comments and one-row links moving with them; conditional formats,
  validations and links over rows the sort parts staying; the sheet's `sortState` written.
  Refused: `sort.merged`, `sort.array` (`RefusedError`, as Excel refuses),
  `sort.table`, `sort.table_partial`, `sort.pivot_table` (`UnsupportedError`). Needs xlrecalc's
  `Edit.sort` and `sort_key`, and xlio's `set_sort_state`.
- `copy_range` copies a table the block holds whole, as Excel pastes it: a new table named as
  Excel names the copy (capture `table_copy_names`, both platforms: `Sales` to `Sales3`), formulas
  copied with it naming the copy. A block holding a table pasted onto several of its sizes is
  refused as Excel refuses it (`RefusedError("copy.table_repeated")`, capture
  `table_copy_repeat`, both platforms). Needs xlio's `Sheet.copy_table` and xlrecalc's `Edit.copy_range(tables=)`.
- `apply_style` on whole columns and rows, as Excel styles `EntireColumn` and `EntireRow`
  (capture `style_lines`, both platforms): the line's own format and every cell it holds; a
  styled column makes a cell where it crosses a formatted row, a styled row makes none; Normal on
  a formatted column removes its `<col>`; a style's borders mark the rows beside them
  `thickTop`/`thickBot` as in cells, and a column's the sheet's default row (captures
  `style_lines` and `border_lines`: Heading 1, Heading 3, Total, Check Cell), each mark a device
  unit taller through xlformat, except where Excel for Mac fits a whole row marked by a medium
  edge alone by its fonts. Refused (`format.whole_lines`): the whole sheet, and a style with a
  medium or thick top border (not captured). Needs xlio's `ColumnChange.style`,
  `RowChange.style` and `thick_top`/`thick_bottom`.
- `move_range` moves whole rows or columns with their own heights or widths, hiding, formats
  and outline levels, as Excel's cut and paste does (capture `line_sizes`, both platforms); only
  lines moved onto lines they overlap, or to another sheet, are still refused (`copy.line_sizes`).
  `clear(range, "formats")` and `"all"` on whole columns remove the columns' own formats (capture
  `whole_lines`, `clear_col_keys`, both platforms), and on whole rows the rows' own formats,
  their heights kept (capture `clear_rows`, both platforms); an emptied cell under a line that
  keeps its format stays, without a format; on the whole sheet, every line's own format (capture
  `sheet_lines`, both platforms). Need xlio's `reset_rows`, `reset_columns` and
  `ColumnChange.style`.
- `Sheet.set_outline_settings(*, summary_below=None, summary_right=None)`: where an outline's
  summary rows and columns go, as Data > Outline Settings sets them (capture `outline_settings`,
  both platforms): a group whose detail is hidden is marked collapsed on its new side too. Needs
  xlio's `set_outline_properties`.
- `copy_sheet` copies a sheet holding tables, threaded comments, pictures and shapes, as
  Excel's `Worksheet.Copy` does (capture `sheet_copy_parts`, both platforms): each table made
  anew and named as Excel names a copy, the copy's formulas naming it; threads, notes and
  drawings in their places with new ids, persons and images shared. Charts and pivot tables
  are still refused (`copy.drawing`, `copy.pivot_table`).
- `copy_range` copies threaded comments, pictures and shapes, as Excel pastes them (xlio's
  captures `copies` and `note_copy`, both platforms, end to end): a thread with new ids, its
  replies, person, time and text kept; a copied note's or thread's box at the new cell's default
  place, the source's size kept, measured on the workbook's platform; a picture or shape anchored
  in the block with new ids, its image shared. Notes and threads on the cells written over go.
  Still refused: a thread pasted onto its own block (`copy.threaded_comments`), a chart or an
  object related to anything but an image (`copy.drawing`). Needs xlio's `Sheet.copy_comments`,
  `copy_drawings` and xlrecalc's `refusal(handled=)`.
- Pivot tables: `Sheet.refresh_pivot(name)` and `Workbook.refresh_pivots()`, as Refresh and
  Refresh All, for the core subset (one source range in the workbook, row and column fields,
  sum and count, compact layout): items, lines, values, the cache and the cells as Excel's
  refresh writes them, a table that would grow over a value left as `#SPILL!` (xlio's captures
  `pivot_refresh` and `pivot_spill`, both platforms, end to end). Other tables are refused by
  kind (`pivot.source`, `pivot.layout`, `pivot.page_fields`, `pivot.function`, `pivot.grouped`,
  `pivot.shape`, `pivot.shared_cache`); a value whose rule rests on one case is
  reported (`pivot.unverified`). Needs xlio's `Sheet.refresh_pivot` and `xlrecalc.pivot`.
- Find and replace: `Sheet.find_all(what, ...)`, `Sheet.replace_all(what, replacement, ...)`
  and their `Workbook` forms over every sheet, as Find All and Replace All (captures
  `replace_all` and `replace_more`, both platforms): cells read as the formula bar shows them,
  `*` as few characters as it can, `?` and `~` as Excel's; a changed cell is entered again as
  typed unless quote-prefixed, and one replaced by nothing is emptied. Refused before any change:
  a replacement making a formula Excel does not take (`replace.formula`), a match in an array
  formula (`replace.array`). `find_all(look_in=)` looks in formulas, values (the displayed
  text, a date aside) or notes, as Excel's Look in (capture `find_look_in`, both platforms).
- `Sheet.apply_style(range, name)` applies a named cell style as Home > Cell Styles applies it:
  the workbook's own styles and Excel's built-in ones (added as Excel adds them, on the
  workbook's platform), checked against Excel's records on both platforms.
- `Sheet.format` on whole columns (`"B:D"`), whole rows (`"3:5"`) and the whole sheet
  (`"A:XFD"`), as Excel formats them (capture `whole_lines`, both platforms): the line's own
  format and every cell it holds, the cells Excel makes where a formatted column crosses a
  formatted row, a column's outline as its left and right edges, and the sheet's default row
  height raised for a larger font on whole columns; the whole sheet over formatted rows changes
  each row's own format and makes no crossing cell (capture `sheet_lines`, both platforms).
  Still refused (`format.whole_lines`): other borders on whole lines.

- `Sheet.freeze_panes(cell)` and `Sheet.unfreeze_panes()`, as View > Freeze Panes freezes on a
  sheet scrolled to the top (capture `freeze_panes`, both platforms); `"A1"` raises, as Excel
  then freezes the middle of its window. `write_dataframe(freeze_panes=(row, column))`, as
  pandas' `to_excel` takes it. Needs xlio's `Sheet.freeze` (its next release).

- AutoFilter: `Sheet.add_autofilter(range)`, `Sheet.filter_column(column, criterion)`,
  `Sheet.clear_filters()`, `Sheet.remove_autofilter()`, and the criteria in `xlcraft.filters`
  (`Values`, `Compare`, `Top`, `AboveAverage`, `BelowAverage`, `DateDynamic`, `CellColor`,
  `FontColor`). The rows each criterion hides and the record written are Excel's, checked
  against 124 cases on Windows and 114 on the Mac (capture `autofilter_match`): displayed text
  for values, wildcards on text only, `COUNTIF`'s comparisons, top and bottom with ties,
  averages, dynamic dates, colors shown by a cell's own format or a conditional format, theme
  and indexed colors by their resolved color, merged cells. Refused: icon filters
  (`filter.icon`), Top 10 on a column holding an error (`filter.error_column`, as Excel for
  Windows), a range in a table (`filter.table`). `write_dataframe(autofilter=True)`, as pandas'
  `to_excel` takes it. `now=` on `open()` and `new()`: the clock for `TODAY`, `NOW`, date
  filters and the times the file records (created, modified, a comment's or reply's time). Needs xlio's
  `Sheet.set_autofilter` and `Styles.add_differential`.

- `Sheet.add_reply(ref, text, *, author=None)`: a reply at the end of a cell's thread, as
  Excel's Reply writes it (xlio's capture `reply_add`). Needs xlio's `Sheet.add_reply`.

- Protection: `Sheet.protect(password=None, *, ...the Protect Sheet dialog's boxes...,
  user_interface_only=False)`, `Sheet.unprotect(password=None)`, `Sheet.protected`;
  `Workbook.protect(password=None, *, structure=True, windows=False)`, `Workbook.unprotect`,
  `Workbook.protected`. Passwords hashed as Excel 2013 and later hash them; a missing or wrong
  one raises `RefusedError` (`protection.password`). `user_interface_only=True` allows
  xlcraft's own edits until the workbook is closed, as Excel's `UserInterfaceOnly` (not saved;
  capture `ui_only`, both platforms). Needs xlio's protection writers.
- Outline: `Sheet.group_rows`, `ungroup_rows`, `group_columns`, `ungroup_columns`,
  `collapse_rows`, `expand_rows`, `collapse_columns`, `expand_columns`, as Data > Group,
  Ungroup, Hide Detail and Show Detail (capture `outline`, both platforms); eight levels at most
  (`outline.levels`); `show_outline_levels(rows=, columns=)` as the level buttons (capture
  `outline_levels`). Needs xlio's outline levels.
- Print setup: `Sheet.set_page_setup(*, orientation=, paper_size=, scale=, fit_to=, margins=,
  center_horizontally=, center_vertically=, header=, footer=, first_header=, first_footer=,
  even_header=, even_footer=, print_gridlines=, print_headings=, first_page_number=,
  black_and_white=, draft=, page_order=)`, `Sheet.set_print_area(range)` and
  `Sheet.set_print_titles(rows=, columns=)`, with `xlcraft.Margins` and `xlcraft.HeaderFooter`
  (Excel's codes such as `&P`), as Page Setup writes them (capture `page_setup`, both
  platforms). What Excel takes from the machine's printer (a printer settings part, its paper
  size) is not written: a known deviation. Needs xlio's page setup writer.

### Changed
- **A protected sheet refuses what Excel refuses** (capture `protected_edits`, both platforms):
  changing locked cells (`protection.locked`), and each action the protection does not allow
  (`protection.format_cells`, `format_columns`, `format_rows`, `insert_rows`,
  `insert_columns`, `delete_rows`, `delete_columns`, `insert_hyperlinks`, `edit_objects`),
  and what no option allows (`protection.sheet`: tables, conditional formats, validation,
  merging, cells inserted or deleted), with `RefusedError` before anything changes. 0.1.0
  edited protected sheets freely.

### Fixed
- **Every edit of rows, columns, cells, sheets and tables works on files that name their elements with a prefix**
  (`<x:row>`), as some other programs write them; Excel opens them as any other. In 0.1.0 `delete_rows`, `insert_rows`,
  `copy_range`, `move_range` and the others left such a sheet's cells **as they were, without a message**, while tables and
  names could move. Is a file of yours affected? Only if Excel did not save it last before 0.1.0 edited it, and then
  the rows, cells or columns are where they were.
- Deleting rows, columns or cells that hold a whole pivot table is refused (`structure.pivot_table`): 0.1.0 deleted the cells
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
- Saving a second time over the file a workbook was opened from works: after the first save it failed
  with `BadZipFile`, in 0.1.0, whenever the edits had changed the file's layout. Nothing was written
  wrong: the file kept what the first save wrote.
- A pivot table's field headed by a number, a date or a logical is named by the text the header shows,
  as Excel names it (`2023`, `2024.00`, `Apr`; capture `pivot_headers`, both platforms). It was named
  `2023.0`, so that a build did not find the field by its name.
- Inserted columns take the format, the width and the cells' formats of the column at their left, and
  inserted cells the formats of those above or at their left, as Excel gives them (capture
  `insert_formats`, both platforms); 0.1.0 left them bare. Inserted rows take the style of the row
  above as a row's, where its cells took it one by one.
- `autofit_columns` makes room for filter buttons, an AutoFilter's and a table's, as Excel does, and
  measures a table's header in bold where its style draws it so (xlformat's captures `drop_down`,
  `table_buttons` and `wrap_buttons`, both platforms). In 0.1.0 such columns came out too narrow.
- A cell that shifted cells cut out of a merge keeps its fill and its other formats, as in Excel
  (capture `insert_formats`, both platforms); 0.1.0 lost them.
- Refreshing a pivot table whose columns are all filtered out no longer raises an `IndexError`.
- `autofit_columns` fits a text with line breaks as Excel does (xlformat's captures `line_breaks`,
  `wrap_fit` and `wrap_numbers`, both platforms): in a cell without Wrap Text the whole text is one
  line, where 0.1.0 took its widest line and left the column too narrow; a tab counts its own width,
  in a wrapped cell too; and a number or a date in a wrapped cell is never broken over lines.
- A column widens for a typed number as Excel widens it (xlformat's `typed_width`, its item 127, both
  platforms): a decimal number only when its whole part does not fit, then to the fewest
  decimals that leave one not zero from 10,000; a minus and an exponent by their own widths; a number
  under a format such as `General" kg"` only when its shortest exponent form does not fit; an error a
  formula gives too.
- `add_pivot_table` takes a source with a header repeated, numbered as Excel numbers it.
- The labels of a date field's subtotals on the columns are written as Excel for Mac writes them there
  (`11/20/23 Total`), where the field has no number format.
- Show Details chooses its columns' widths by xlformat's `show_details_widths`, the values counted
  (its item 126): a long number fits the whole table, as in Excel. A blank or a text in a column of
  dates takes no date format, and the column's own format counts neither (capture
  `pivot_drill_dates`, both platforms).
- Workbooks whose fonts xlformat does not measure can be edited. A column or row fitted beside an edit
  no longer stops it, or the save, with a `LookupError`: it is measured in the face Excel draws in the
  font's place, or estimated. So are wrapped text above 24 points on Windows, text turned by
  angles other than 90 degrees, and fonts above 72 points, which raised at the save in any font.
- Copies, moves, inserted and deleted rows, columns and cells, and a sheet renamed or deleted, work on a
  workbook with a conditional format that covers no cell: Excel writes one for a pivot table's rule whose
  items have left the table. In 0.1.0 they raised an `IndexError` and changed nothing.
- `autofit_rows` measures every row before it changes any.
- A tab or a carriage return in a cell no longer stops fitting its column.
- A width given to columns that span a column hidden in the same session shows it, as Excel
  shows a hidden line given a size (capture `hide_then_size`, both platforms).
- `clear` on whole columns or rows raised `ValueError`.
- `platform="mac"` now reaches the file-level writers: a built-in style added, a note's font and
  a new sheet's row descent were written as Excel for Windows writes them.

### Changed
- **`move_range` onto cells that hold a value or a formula is refused unless you pass `replace=True`**
  (`move.replaces_cells`). 0.1.0 replaced them silently, and every formula that read them became `#REF!`. The
  moved block's own cells don't count: `move_range("A1:B5", "A2")` works as before.
- Deleting rows, columns, cells or a sheet, and a move with `replace=True`, report the formulas, names,
  charts, conditional formats, data validations, sparklines and pivot tables that lost the cells they read (notice `references.lost`). The edit itself is
  the same.
- The README, the package summary and the module's docstring describe what an edit keeps as
  "keeping what each edit does not concern" (was "losing nothing").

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

[Unreleased]: https://github.com/sheetmill/xlcraft/compare/v0.1.0...HEAD
[0.1.0]: https://github.com/sheetmill/xlcraft/releases/tag/v0.1.0
