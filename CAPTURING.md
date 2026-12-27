# Capturing Excel's behavior

Every edit xlcraft makes is checked against Excel making the same edit. Such behavior is captured
from Excel, never written from memory or taken from another program's output. Captured data lives
in `tests/captures/` (Excel for Mac) and `tests/captures/windows/` (Excel for Windows), the
scripts that produce it in `capture/`, and each test that uses a capture names it.

## Method

1. A script in `capture/` builds a small workbook and states the edit: rows inserted, a format
   applied, a sheet renamed.
2. Excel opens the workbook, a person's edit is made through Excel's own interface for scripts
   (AppleScript on the Mac; on Windows, a job manifest in the public format described in
   sheetmill's [`docs/capture-jobs.md`](https://github.com/sheetmill/sheetmill/blob/54814f77946210b81d79a36259a3caa10d8d5632/docs/capture-jobs.md)), and Excel saves a copy.
   A job manifest is run by a job runner: a program that opens each of the manifest's workbooks
   in Excel for Windows, makes its steps through Excel's object model or keystrokes as the step
   says, saves the copies the steps name, and records each step's result in `result.json`.
3. xlcraft makes the same edit to the same workbook. The two results are compared part by part;
   the differences expected between them are listed with the capture, each with its reason.
4. What the comparison needs is committed as text (TSV): never a screenshot,
   and an Excel-saved workbook only where a test needs the file itself.

## Rules for the scripts

- A capture script never drives Excel unless told to: its actions are explicit command-line
  arguments (`argparse`), and running it with none does nothing but print its help.
- A workbook Excel saved is committed only after `x15ac:absPath`, `dc:creator` and
  `cp:lastModifiedBy` (and a pivot cache's `refreshedBy`, or `user` written there) are removed from it, and no part of
  it names a home directory.
- A workbook with links to other files is opened without updating them.

## Archives of workbooks

A suite of three workbooks or more is kept as one archive in its folder's place: where a path below
names `xlio/files/pivot_slicers/`, the file is `tests/captures/xlio/files/pivot_slicers.tar.xz`. It holds
ordinary workbooks, and beside them what the suite keeps for its cases (`<case>.ref`, the range a case
copies; `cases.tsv`):

```
tar xf tests/captures/xlio/files/pivot_slicers.tar.xz -C SOMEWHERE
```

Each opens in Excel as it is. Its parts are the captured workbook's, in their order, byte for byte, but
stored uncompressed, so that the archive compresses what the workbooks share: the 2,144 workbooks of
the 64 archives take 0.9 MB in all, where as separate `.xlsx` files, each compressed by itself, they
take 26 MB. A pivot cache's `refreshedBy`, the account Excel ran under, is written `user`.

`capture/archives.py` packs them (`pack FOLDER`; the record and import steps do it themselves), lists them
(`list`) and gives a script or a test a suite's folder (`folder`, `workbook`). The same workbooks give the
same bytes, under one version of liblzma: members sorted, without owners, every date fixed.
`tests/test_fixtures.py` checks what is inside as it checks the files beside them: no account, no home
folder, no control byte.

## Platforms

Each capture records the platform, the Excel build, the operating system version and the regional
settings. The default is Excel for Windows; where the platforms differ, both are captured and
`platform=` chooses.

**The Mac runs of the chart captures.** These recordings' headers say "Excel for Mac" alone. All were made
by Excel 16.115 for Mac (16.115.26110837), Microsoft 365, update channel Current, en_US, in one macOS
virtual machine:

- on 2026-12-17: `chart_caches_mac.tsv`, `chart_structure_mac.tsv`, `chart_undrawn_mac.tsv`,
  `chart_undrawn_rule_mac.tsv`, `chart_undrawn_formatted_mac.tsv`, `chart_shapes_mac.tsv`,
  `chart_data_rule_mac.tsv`, `chart_data_rule_more_mac.tsv`, `chart_open_mac.tsv`,
  `pivot_whole_mac.tsv`, `pivot_chart_refresh_mac.tsv`, `pivot_chart_shapes_mac.tsv` and
  `pivot_slicer_sheet_mac.tsv`;
- on 2026-12-18: `chart_change_mac.tsv`, `chart_combo_mac.tsv`, `chart_combo_fitted_mac.tsv`,
  `chart_copy_mac.tsv`, `chart_defaults_mac.tsv`, `chart_writers_mac.tsv`,
  `chart_cache_formats_mac.tsv` and `drawing_cut_mac.tsv`.

Their scripts note the Excel, its edition (`XLCRAFT_EXCEL_EDITION`, which the person capturing
states), update channel, locale and date as a run starts (`capture.excel.note_run`), and write them
into the header, above the column names. From results without that note they write the header as it is here.

**"Update channel unknown"** in a header means that Microsoft AutoUpdate on that Mac had no setting naming its channel
(`ChannelName`) to read as the run started. Sixteen recordings of 2026-12-20, 21 and 25 say so, all by the build named above,
16.115.26110837, which is the one whose channel is given there as Current; two recordings of the same days
and of version 16.115 name Current too, xlio's `chart_insert_bare` (2026-12-20) and xlrecalc's `filter_codes` (2026-12-25).

## Helpers

These scripts produce no committed capture; the others import them:

- `capture/accept.py`: writes a job's folder (the manifest and its input files) for every script
  with a Windows job.
- `capture/excel.py`: Excel for Mac driven through AppleScript, a list of steps on a new
  workbook, and the paths of the Mac's build folder and Excel's container.
- `capture/archives.py`: packs a suite's workbooks into one archive and reads them back (above).
- `capture/chart_read.py`: what a saved workbook's chart parts hold (each series' references,
  caches and points, titles read from cells, `plotVisOnly`, `dispBlanksAs`, `c:pivotSource`, the
  extensions), as rows of text, read with the standard library only; for the chart captures'
  record steps.
- `capture/keys_probe.py`: runs AppleScript and checks that the screen is unlocked before typing,
  for every Mac script. Its own `run` writes `keys_mac.tsv`, which is not committed.
- `capture/mac_helper.py`: the Mac capture helper, `CaptureHelper.xlsm` (VBA macros for what
  AppleScript cannot set: `SetPaperSize`, `FitAutomatic`, `SortByColor`, `SortByIcon`), checked by
  its SHA-256, opened with its macros enabled, called and closed unsaved; the workbooks under test
  stay `.xlsx`. A capture using it says so in its row below.
- `capture/CaptureHelper.bas`: the source of the helper's one module. Import it into a new
  workbook in Excel for Mac's Visual Basic Editor (File > Import File), save that as
  `CaptureHelper.xlsm`, and put it in a folder of its own directly under Excel's container,
  `~/Library/Containers/com.microsoft.Excel/Data/<folder>/`, where Excel may open it. The
  workbook the committed captures used is pinned by its SHA-256 in `mac_helper.py`
  (`HELPER_SHA256`); one made anew has its own, to be set there.
- `capture/typing_jobs.py`: the entry texts and the job steps that type, paste or set them, for
  the scripts that enter text.
- `capture/checks.py`: builds a workbook whose document properties name other people, which the
  tests import. Its own `mac` writes `checks_mac.tsv`, which is not committed; it records whether
  Excel has a user name, never the name.

## Regenerating the captures

Each recording is written by a script's record step from a run's saved results, none of which
drives Excel: `RESULTS` is a Windows job's results folder (`result.json` and `artifacts/`), `BUILD`
the `capture/build/` folder a Mac action fills. Run again on the same results, each step writes the
committed file byte for byte. Every command is `uv run python -m capture.<script> ...`; paths are
under `tests/captures/`.

| files | record step |
|---|---|
| `windows/structure.tsv`, `structure_mac.tsv` | `structure_accept record windows RESULTS`, `record mac BUILD` |
| `windows/structure_more.tsv`, `structure_more_mac.tsv` | `structure_more record windows RESULTS`, `record mac BUILD` |
| `windows/structure_notes.tsv`, `structure_notes_mac.tsv` | `structure_notes record windows RESULTS`, `record mac BUILD` |
| `windows/structure_objects.tsv`, `structure_objects_mac.tsv` | `structure_objects record windows RESULTS`, `record mac BUILD` |
| `windows/chart_caches.tsv`, `chart_caches_mac.tsv` | `chart_caches record windows RESULTS STALE_RESULTS`, `record mac BUILD STALE_BUILD` |
| `windows/chart_structure.tsv`, `chart_structure_mac.tsv` | `chart_structure record windows RESULTS`, `record mac BUILD` |
| `windows/chart_undrawn.tsv`, `chart_undrawn_mac.tsv`, `chart_undrawn_rule_mac.tsv` | `chart_undrawn record windows RESULTS`, `record mac BUILD`, `record-rule BUILD` |
| `windows/pivot_chart_refresh.tsv`, `pivot_chart_refresh_mac.tsv` | `pivot_chart_refresh record windows RESULTS`, `record mac BUILD` |
| `windows/chart_combo.tsv`, `chart_combo_mac.tsv` | `chart_combo record windows RESULTS`, `record mac BUILD` |
| `windows/chart_combo_fitted.tsv`, `chart_combo_fitted_mac.tsv` | `chart_combo_fitted record windows RESULTS`, `record mac BUILD` |
| `windows/chart_defaults.tsv`, `chart_defaults_mac.tsv` | `chart_defaults record windows RESULTS`, `record mac BUILD` |
| `windows/chart_writers.tsv`, `chart_writers_mac.tsv` | `chart_writers record windows EDITED RESULTS`, `record mac EDITED BUILD` (`EDITED`: what `chart_writers edited` makes) |
| `windows/chart_copy.tsv`, `chart_copy_mac.tsv` | `chart_copy record windows RESULTS`, `record mac BUILD` |
| `windows/drawing_cut.tsv`, `drawing_cut_mac.tsv` | `drawing_cut record windows RESULTS`, `record mac BUILD` |
| `xlio/chart_format.tsv`, `xlio/windows/chart_format.*` | `pivot_import chart-format XLIO` (byte for byte; xlio's capture, on `chart_change_excel_mac.xlsx`) |
| `windows/chart_open.tsv`, `chart_open_mac.tsv` | `chart_open record windows RESULTS`, `record mac BUILD` |
| `chart_change_mac.tsv`, `chart_change_excel_mac.xlsx`, `windows/chart_change.tsv` | `chart_change record BUILD`, `record-windows RESULTS` |
| `windows/chart_data_rule.tsv`, `chart_data_rule_mac.tsv` | `chart_data_rule record windows RESULTS`, `record mac BUILD` |
| `windows/chart_data_rule_more.tsv`, `chart_data_rule_more_mac.tsv` | `chart_data_rule record-more windows RESULTS`, `record-more mac BUILD` |
| `windows/chart_kinds_insert.tsv`, `chart_kinds_insert_mac.tsv` | `chart_kinds_insert record windows RESULTS`, `record mac BUILD` |
| `windows/chart_kinds_open.tsv`, `chart_kinds_open_mac.tsv` | `chart_kinds_open record windows RESULTS`, `record mac BUILD` |
| `windows/chart_axis_more.tsv`, `chart_axis_more_mac.tsv` | `chart_axis_more record windows RESULTS`, `record mac BUILD` |
| `windows/region_edits.tsv`, `region_edits_mac.tsv` | `region_edits record RESULTS`, `mac-record BUILD` |
| `windows/region_open_de.tsv`, `windows/region_open_en.tsv`, `region_open_de_mac.tsv`, `region_open_en_mac.tsv` | `region_open record REGION RESULTS`, `mac-record REGION BUILD` |
| `windows/region_edits_es.tsv`, `windows/region_edits_mx.tsv`, `windows/region_more.tsv`, `windows/region_labels.tsv` and their `_mac.tsv` | `region_edits record RESULTS --suite SUITE`, `mac-record BUILD --suite SUITE` |
| `windows/region_open_es.tsv`, `windows/region_open_mx.tsv` and their `_mac.tsv` | `region_open record REGION RESULTS --suite region_open_REGION`, `mac-record REGION BUILD --suite region_open_REGION` |
| `files/region_edits_base.xlsx`, `files/region_edits_es_base.xlsx`, `files/region_more_base.xlsx`, `files/region_labels_base.xlsx`, `files/region_open_*.xlsx` | `region_edits base`, `region_open base`, with `--suite` for those not Germany's (random ids and the ids of new parts differ) |
| `windows/chart_label_blanks.tsv`, `chart_label_blanks_mac.tsv`; the same names with `_more` and `_corners` | `chart_label_blanks record windows RESULTS`, `record mac BUILD`; `record-more`, `record-corners` |
| `windows/chart_sheets.tsv`, `chart_sheets_mac.tsv` | `chart_sheets record windows RESULTS`, `record mac BUILD` |
| `windows/pivot_chart_shapes.tsv`, `pivot_chart_shapes_mac.tsv` | `pivot_chart_shapes record windows RESULTS`, `record mac BUILD` |
| `windows/pivot_slicer_sheet.tsv`, `pivot_slicer_sheet_mac.tsv` | `pivot_slicer_sheet record windows RESULTS`, `record mac BUILD` |
| `windows/chart_shapes.tsv`, `chart_shapes_mac.tsv` | `chart_shapes record windows RESULTS`, `record mac BUILD` |
| `windows/chart_cache_formats.tsv`, `chart_cache_formats_mac.tsv` | `chart_cache_formats record windows RESULTS`, `record mac BUILD` |
| `windows/chart_change_data.tsv` | `chart_change record-data RESULTS` |
| `windows/chart_undrawn_formatted.tsv`, `chart_undrawn_formatted_mac.tsv` | `chart_undrawn record-formatted windows RESULTS`, `record-formatted mac BUILD` |
| `windows/pivot_whole.tsv`, `pivot_whole_mac.tsv` | `pivot_whole record windows RESULTS`, `record mac BUILD` |
| `windows/structure_ui.tsv`, `structure_ui_mac.tsv` | `structure_ui record-windows RESULTS`, `record BUILD` |
| `windows/notes_accept.tsv`, `notes_accept_mac.tsv` | `notes_accept record windows RESULTS`, `record mac BUILD` |
| `windows/table_accept.tsv`, `table_accept_mac.tsv` | `table_accept record windows RESULTS`, `record mac BUILD` |
| `windows/table_convert_calc.tsv`, `table_convert_calc_mac.tsv` | `table_convert_calc record windows RESULTS`, `record mac BUILD` |
| `windows/copy_script.tsv`, `copy_keys.tsv`, `copy_dialog.txt` | `copy_accept record windows script RESULTS`, `keys RESULTS`, `dialog RESULTS` |
| `copy_script_mac.tsv`, `copy_keys_mac.tsv`, `copy_dialog_mac.txt` | `copy_accept record mac script BUILD`, `keys BUILD`, `dialog BUILD` |
| `windows/cf_dv_dialogs.tsv` | `cf_dv_dialogs record RESULTS RESULTS_2 RESULTS_3` (the three jobs, in order) |
| `windows/cf_formulas.tsv`, `windows/dv_overlap.tsv` | `cf_dv_dialogs om-record RESULTS`, `overlap-record RESULTS` |
| `cf_dv_dialogs_mac.tsv` | `cf_dv_mac record BUILD BUILD_NESTED` (the `mac` and `mac-nested` builds) |
| `dv_overlap_mac.tsv`, `link_accept_mac.tsv` | `cf_dv_mac overlap-record BUILD`, `link_accept mac-record BUILD` |
| `windows/link_accept.tsv` | `link_accept record RESULTS` |
| `windows/picture_dialog.tsv`, `windows/wmf_sweep.tsv`, `picture_dialog_mac.tsv` | `picture_dialog windows-record RESULTS`, `wmf-record RESULTS`, `record BUILD` |
| `windows/row_heights_set.tsv`, `windows/row_heights_file.tsv` | `row_heights record-windows RESULTS JOB` (`JOB`: the job's folder, for its input) |
| `windows/row_heights.tsv` | `row_heights record-set-size RESULTS` (the job in `windows/row_heights.job.json`) |
| `row_heights_mac_set.tsv`, `row_heights_mac_file.tsv` | `row_heights record-mac BUILD` |
| `windows/trailing_breaks.tsv`, `trailing_breaks_mac.tsv` | `trailing_breaks record windows RESULTS`, `record mac BUILD` |
| `windows/wrap_fit.tsv`, `wrap_fit_mac.tsv` | `wrap_fit record windows RESULTS`, `record mac BUILD` |
| `windows/wrap_held.tsv`, `wrap_held_mac.tsv` | `wrap_fit held-record windows RESULTS`, `held-record mac BUILD` |
| `windows/layout.tsv`, `windows/layout_full.tsv`, `layout_mac.tsv` | `layout_accept record EXCEL BASE NAME SOURCE` (`EXCEL` the edit job's or Mac run's saved workbook, `BASE` the base it was made on, `SOURCE` the header's text after `capture/layout_accept.py; `) |
| `windows/enter_accept.tsv` | `enter_accept record RESULTS BASE_RESULTS` (the edit job's and the base job's folders) |
| `windows/typing_keys.tsv`, `windows/typing_script.tsv` | `typing_jobs record RESULTS --route keys`, `record RESULTS --route script` |
| `windows/whole_lines.tsv`, `whole_lines_mac.tsv` | `whole_lines record RESULTS`, `mac-record BUILD` |
| `windows/freeze_panes.tsv`, `freeze_panes_mac.tsv` | `freeze_panes record RESULTS`, `mac-record BUILD` |
| `windows/ui_only.tsv`, `ui_only_mac.tsv` | `ui_only record RESULTS`, `mac-record BUILD` |
| `windows/autofilter_record.tsv` | `autofilter_record record RESULTS` |
| `windows/autofilter_match.tsv`, `autofilter_match_mac.tsv` | `autofilter_match record RESULTS`, `mac-record BUILD` |
| `windows/autofilter_more.tsv`, `autofilter_more_mac.tsv` | `autofilter_more record RESULTS`, `mac-record BUILD` |
| `windows/find_look_in.tsv`, `find_look_in_mac.tsv` | `find_look_in record RESULTS`, `mac-record BUILD` |
| `windows/pivot_no_author.tsv`, `pivot_no_author_mac.tsv` | `pivot_no_author record RESULTS`, `mac-record BUILD` |
| `windows/sort_moves.tsv`, `sort_moves_mac.tsv` | `sort_moves record RESULTS`, `mac-record BUILD` |
| `windows/sort_more.tsv`, `sort_more_mac.tsv` | `sort_more record RESULTS`, `mac-record BUILD` |
| `windows/style_lines.tsv`, `style_lines_mac.tsv` | `style_lines record RESULTS`, `mac-record BUILD` |
| `windows/border_lines.tsv`, `border_lines_mac.tsv` | `border_lines record RESULTS`, `mac-record BUILD` |
| `windows/sheet_lines.tsv`, `sheet_lines_mac.tsv` | `sheet_lines record RESULTS`, `mac-record BUILD` |
| `windows/sort_color.tsv`, `sort_color_mac.tsv` | `sort_color record RESULTS`, `mac-record BUILD` |
| `windows/outline_settings.tsv`, `outline_settings_mac.tsv` | `outline_settings record RESULTS`, `mac-record BUILD` |
| `windows/sheet_copy_parts.tsv`, `sheet_copy_parts_mac.tsv` | `sheet_copy_parts record RESULTS`, `mac-record BUILD` |
| `windows/clear_rows.tsv`, `clear_rows_mac.tsv` | `clear_rows record RESULTS`, `mac-record BUILD` |
| `windows/table_copy_repeat.tsv`, `table_copy_repeat_mac.tsv` | `table_copy_repeat record RESULTS`, `mac-record BUILD` |
| `windows/sort_state.tsv`, `sort_state_mac.tsv` | `sort_state record RESULTS`, `mac-record BUILD` |
| `windows/table_sort.tsv`, `table_sort_mac.tsv`, `table_sort_list_mac.tsv` | `table_sort record RESULTS`, `mac-record BUILD`, `mac-listsort-record BUILD` |
| `windows/pivot_destination.tsv` | `pivot_destination record RESULTS` |
| `windows/table_copy_names.tsv`, `table_copy_names_mac.tsv` | `table_copy_names record RESULTS`, `mac-record BUILD` |
| `windows/pivot_drill.tsv`, `pivot_drill_mac.tsv` | `pivot_drill record RESULTS`, `pivot_drill mac-record BUILD` (the Mac run's `capture/build`: its saved copies and log) |
| `windows/pivot_drill_dates.tsv`, `pivot_drill_dates_mac.tsv` | `pivot_drill_dates record RESULTS`, `pivot_drill_dates mac-record BUILD` (the Mac run's `capture/build`: its saved copies and log) |
| `windows/overwrites.tsv`, `overwrites_2.tsv`, `overwrites_3.tsv`, `overwrites_4.tsv`, `overwrites_5.tsv`, `overwrites_6.tsv`, `overwrites_7.tsv`, `overwrites_8.tsv`, `overwrites_9.tsv`, `overwrites_old.tsv`; `overwrites*_mac.tsv` | `overwrites record RESULTS` (each job's), `overwrites record-old RESULTS`, `overwrites mac-record BUILD` (each Mac run's `capture/build`) |
| `files/enter_validation_base.xlsx`, `windows/enter_validation.tsv`, `enter_validation_mac.tsv` | `enter_validation base`, `enter_validation record RESULTS`, `enter_validation mac-record BUILD` (the Mac run's `capture/build`) |
| `files/enter_validation_probe_base.xlsx`, `windows/enter_validation_probe.tsv` (with its job), `enter_validation_probe_mac.tsv` | `enter_validation base-probe`, `enter_validation record RESULTS`, `enter_validation mac-record BUILD` |
| `files/enter_validation_more_base.xlsx`, `windows/enter_validation_more.tsv` (with its job), `enter_validation_more_mac.tsv` | `enter_validation base-more`, `enter_validation record RESULTS`, `enter_validation mac-record BUILD` |
| `files/enter_validation_areas_base.xlsx`, `windows/enter_validation_areas.tsv` (with its job), `enter_validation_areas_mac.tsv` | `enter_validation base-areas`, `enter_validation record RESULTS`, `enter_validation mac-record BUILD` |
| `windows/slicer_settings.tsv`, `windows/slicer_settings/elsewhere.xlsx`, `slicer_settings_mac.tsv` | `slicer_settings record RESULTS`, `slicer_settings mac-record BUILD` (the Mac run's `capture/build`: its saved copies and log) |
| `windows/pivot_solve_order.tsv` | `pivot_solve_order record RESULTS` |
| `windows/pivot_field_formats.tsv` | `pivot_field_formats record RESULTS` |
| `windows/pivot_show_as_formats.tsv`, `windows/pivot_show_as_formats.xlsx`, `pivot_show_as_formats_mac.tsv` | `pivot_show_as_formats record RESULTS`, `pivot_show_as_formats mac-record BUILD` (the Mac run's `capture/build`) |
| `windows/pivot_group_build.tsv`, `windows/pivot_group_build/`, `pivot_group_build_mac.tsv` | `pivot_group_build record RESULTS`, `pivot_group_build mac-record BUILD` (the Mac run's `capture/build`: its saved copies and log) |
| `windows/pivot_share_cache.tsv`, `pivot_share_cache_mac.tsv` | `pivot_share_cache record RESULTS`, `pivot_share_cache mac-record BUILD` (the Mac run's `capture/build`) |
| `windows/pivot_auto_refresh.tsv`, `pivot_auto_refresh_mac.tsv` | `pivot_auto_refresh record RESULTS`, `pivot_auto_refresh mac-record BUILD` (the Mac run's `capture/build`) |
| `windows/pivot_whole_columns.tsv`, `pivot_whole_columns_mac.tsv` | `pivot_whole_columns record RESULTS`, `pivot_whole_columns mac-record BUILD` (the Mac run's `capture/build`) |
| `windows/pivot_display_widths.tsv`, `pivot_display_widths_mac.tsv` | `pivot_display_widths record RESULTS`, `pivot_display_widths mac-record BUILD` (the Mac run's `capture/build`) |
| `windows/pivot_add_values.tsv` | `pivot_add_values record RESULTS` |
| `windows/pivot_headers.tsv`, `windows/pivot_headers/`, `pivot_headers_mac.tsv` | `pivot_headers record RESULTS`, `pivot_headers mac-record BUILD` (the Mac run's `capture/build`) |
| `insert_formats_base.xlsx` | `insert_formats base` |
| `windows/insert_formats.tsv`, `insert_formats_mac.tsv` | `insert_formats record RESULTS`, `insert_formats mac-record BUILD` (the Mac run's `capture/build`) |
| `windows/pivot_label_widths.tsv`, `windows/pivot_label_widths/`, `pivot_label_widths_mac.tsv` | `pivot_label_widths record RESULTS`, `pivot_label_widths mac-record BUILD` (the Mac run's `capture/build`: its saved copies and log) |
| `windows/pivot_set_filters.tsv`, `windows/pivot_set_filters.xlsx` | `pivot_set_filters record RESULTS` |
| `windows/pivot_two_filters.tsv` | `pivot_two_filters record RESULTS` |
| `xlrecalc/files/pivot_calc/`, `xlrecalc/files/pivot_discrete/`, `xlrecalc/files/pivot_show_all/`, `xlrecalc/files/pivot_filter/`, `xlrecalc/files/pivot_whole_day/`, `xlrecalc/files/pivot_filter_axes/`, `xlrecalc/files/pivot_citem_dates/`, `xlrecalc/files/pivot_citem_build/`, `xlrecalc/files/pivot_group_filters/`, `xlrecalc/files/pivot_number_format/`, `xlrecalc/files/pivot_rest/`, `xlrecalc/files/pivot_group_breaks/`, `xlrecalc/files/pivot_group_kinds/`, `xlrecalc/files/pivot_gone/`, `xlrecalc/*pivot_calc*`, `xlrecalc/*pivot_discrete*`, `xlrecalc/*pivot_show_all*`, `xlrecalc/*pivot_filter*`, `xlrecalc/*pivot_whole_day*`, `xlrecalc/*pivot_filter_axes*`, `xlrecalc/*pivot_citem_dates*`, `xlrecalc/*pivot_citem_build*`, `xlrecalc/*pivot_group_filters*`, `xlrecalc/*pivot_number_format*`, `xlrecalc/*pivot_rest*`, `xlrecalc/*pivot_group_breaks*`, `xlrecalc/*pivot_group_kinds*`, `xlrecalc/*pivot_gone*` | `pivot_recalc_import build XLRECALC` (an archive of xlrecalc's main: the workbooks built by xlrecalc's own modules in its own environment, times fixed and names removed as `pivot_import`'s; the grouped templates, recordings and jobs copied byte for byte) |
| `xlrecalc/files/pivot_grand_totals/`, `xlrecalc/*pivot_grand_totals*` | `pivot_recalc_import grand-totals XLRECALC` (an archive of xlrecalc's main: copied byte for byte) |
| `xlrecalc/*filter_codes*` | `pivot_recalc_import filter-codes XLRECALC` (byte for byte; xlrecalc's capture) |
| `xlrecalc/files/pivot_hours*`, `xlrecalc/*german_pivot_numbers*`, `xlrecalc/*spanish_hours*`, `xlrecalc/*mexican_hours*`, `xlrecalc/*german_kept_groups*` | `pivot_recalc_import hours XLRECALC` (the recordings and jobs byte for byte; the workbooks made or copied, their names blanked) |
| `windows/replace_all.tsv`, `replace_all_mac.tsv` | `replace_all record RESULTS`, `mac-record BUILD` |
| `windows/replace_more.tsv`, `replace_more_mac.tsv` | `replace_more record RESULTS`, `mac-record BUILD` |
| `windows/page_setup.tsv`, `page_setup_mac.tsv` | `page_setup record RESULTS`, `mac-record BUILD` |
| `windows/outline.tsv`, `outline_mac.tsv` | `outline record RESULTS`, `mac-record BUILD` |
| `windows/outline_levels.tsv` | `outline levels-record RESULTS` |
| `windows/hide_then_size.tsv`, `hide_then_size_mac.tsv` | `hide_then_size record RESULTS`, `mac-record BUILD` |
| `windows/line_sizes.tsv`, `line_sizes_mac.tsv` | `line_sizes record RESULTS`, `mac-record BUILD` |
| `windows/protected_edits.tsv`, `protected_edits_mac.tsv` | `protected_edits record RESULTS`, `mac-record BUILD` |
| `clear_mac.tsv`, `clear_mac_base.xlsx` | `clear_accept record EXCEL BASE` (the Mac run's cleared and base workbooks) |
| `windows/table_columns_left.tsv` | `table_columns_left extract SOURCE` (xlrecalc's `tests/captures/windows/structure_table_commands.tsv`) |
| `xlio/` (pivot workbooks and recordings) | `pivot_import extract XLIO` (an xlio checkout: its `pivot_refresh` and `pivot_spill` files and recordings, and `pivot_widths`' and `pivot_fit`'s recordings, copied byte for byte) |
| `xlio/files/copies/`, `xlio/*copies*`, `xlio/*note_copy*` | `copies_import build XLIO` (an archive of xlio's main, with XlsxWriter 3.3.1: the bases built by xlio's own `bases`, their random ids and clock times written fixed; the recordings and jobs copied byte for byte) |
| `xlio/files/pivot_tabular*/`, `xlio/*pivot_tabular*` | `pivot_import tabular XLIO` (an archive of xlio's main: the bases built by xlio's own `_base` in xlio's own environment, with their times fixed and revision ids numbered, as `copies_import`'s, and without the document's names (their caches keep xlio's placeholder `refreshedBy="user"`); the recordings and jobs copied byte for byte) |
| `xlio/files/pivot_options/`, `xlio/*pivot_options*` | `pivot_import options XLIO` (an archive of xlio's main: as `tabular`) |
| `xlio/files/pivot_tabular_functions/`, `xlio/*pivot_tabular_functions*` | `pivot_import tabular-functions XLIO` (as `options`) |
| `xlio/files/pivot_shapes/`, `xlio/*pivot_shapes*` | `pivot_import shapes XLIO` (as `options`) |
| `xlio/files/pivot_pages/`, `xlio/*pivot_pages*`, `xlio/files/pivot_group/`, `xlio/*pivot_group*`, `xlio/windows/pivot_autogroup*` | `pivot_import pages XLIO`, `pivot_import group XLIO` (an xlio checkout: the workbooks, recordings and jobs copied byte for byte) |
| the `areas` suites' `xlio/files/<suite>/`, `xlio/*<suite>*` | `pivot_import areas XLIO` (an archive of xlio's main: `AREAS_BUILT` as `options`, `AREAS_COPIED` as `pages`) |
| `xlio/files/pivot_build_options/`, `xlio/*pivot_build_options*` | `pivot_import build-options XLIO` (an archive of xlio's main: the builds, recordings and job copied byte for byte, the bases built as `options` builds them) |
| `xlio/files/pivot_source_change/`, `xlio/*pivot_source_change*` | `pivot_import source-change XLIO` (as `options`) |
| `xlio/files/pivot_source/`, `xlio/*pivot_source.*` | `pivot_import source XLIO` (an archive of xlio's main, as `options`) |
| `xlio/files/pivot_remove/`, `xlio/*pivot_remove*` | `pivot_import remove XLIO` (an archive of xlio's main, as `options`) |
| `xlio/files/pivot_values_form/`, `xlio/*pivot_values_form*`, `xlio/files/pivot_more_layouts/`, `xlio/*pivot_more_layouts*`, `xlio/files/pivot_page_columns/`, `xlio/*pivot_page_columns*` | `pivot_import layouts XLIO` (an archive of xlio's main, as `options`) |
| `xlio/files/pivot_items_gone/`, `xlio/*pivot_items_gone*`, `xlio/files/pivot_label_formats/`, `xlio/*pivot_label_formats*`, `xlio/files/pivot_formats_rows/`, `xlio/*pivot_formats_rows*`, `xlio/files/pivot_source_driven/`, `xlio/*pivot_source_driven*` | `pivot_import gone XLIO` (an archive of xlio's main, as `options`) |
| `xlio/files/pivot_changes/`, `xlio/*pivot_changes*` | `pivot_import changes XLIO` (an archive of xlio's main, as `options`; each workbook once, `cases.tsv` naming every case's) |
| `xlio/files/pivot_moved/`, `xlio/*pivot_moved*` | `pivot_import moved XLIO` (an archive of xlio's main, as `options`) |
| `xlio/files/pivot_field_moves/`, `xlio/windows/pivot_field_moves*` | `pivot_import field-moves XLIO` (an archive of xlio's main, as `options`) |
| `xlio/files/pivot_regroup/`, `xlio/windows/pivot_regroup*` | `pivot_import regroup XLIO` (an archive of xlio's main, as `options`) |
| `xlio/files/pivot_group_changes/`, `xlio/*pivot_group_changes*` | `pivot_import group-changes XLIO` (an archive of xlio's main, as `options`) |
| `xlio/files/pivot_slicers/`, `xlio/files/pivot_slicer_states/`, `xlio/files/pivot_calc_items/`, `xlio/*pivot_slicers*`, `xlio/*pivot_slicer_states*`, `xlio/*pivot_calc_items*` | `pivot_import driven XLIO` (an archive of xlio's main: each case's workbook as its refresh opens it, given by xlio's own modules, its times fixed as `options`', the range copied over the source beside it; the recordings and jobs byte for byte) |
| `xlio/files/pivot_outline/`, `xlio/files/pivot_header_labels/`, `xlio/files/pivot_three_fields/`, `xlio/*pivot_outline*`, `xlio/*pivot_header_labels*`, `xlio/*pivot_three_fields*` | `pivot_import forms XLIO` (an archive of xlio's main: the first as `options`, the others as `driven`) |
| `xlio/files/pivot_slicer_edits/`, `xlio/files/pivot_slicer_filters/`, `xlio/files/pivot_calc_edits/`, `xlio/windows/pivot_slicer_edits*`, `xlio/windows/pivot_slicer_filters*`, `xlio/windows/pivot_calc_edits*` | `pivot_import sliced XLIO` (an archive of xlio's main, as `driven`) |
| `xlio/*pivot_slicer_settings*` | `pivot_import slicer-settings XLIO` (recordings and job byte for byte) |
| `xlio/files/pivot_grouped_slicers/`, `xlio/*pivot_grouped_slicers*` | `pivot_import grouped-slicers XLIO` (byte for byte) |
| `xlio/files/pivot_conditions/`, `xlio/*pivot_conditions*` | `pivot_import conditions XLIO` (byte for byte) |
| `xlio/files/pivot_chart_unlink/`, `xlio/*pivot_chart_unlink*` | `pivot_import chart-unlink XLIO` (byte for byte) |
| `xlio/chart_features.tsv`, `xlio/windows/chart_features.*` | `pivot_import chart-features XLIO` (byte for byte; xlio's capture of Excel's chart features, both platforms, which `tests/test_chart_add.py` compares `Sheet.add_chart`'s arguments with) |
| `xlio/files/chart_copy_edges.tar.xz` (`cases.tsv`: each case's workbook), `xlio/chart_copy_edges.tsv`, `xlio/windows/chart_copy_edges.*` | `pivot_import chart-edges XLIO` (an archive of xlio's main: the workbooks built there by its own `base`, random ids numbered and file times fixed, Excel's style and colors parts empty elements; the recordings and job byte for byte) |
| `xlio/pivot_chart_moved.tsv`, `xlio/windows/pivot_chart_moved.*` | `pivot_import chart-moved XLIO` (byte for byte; xlio's capture, on the workbooks of `pivot_chart_unlink`) |
| `xlio/chart_additions.tsv`, `xlio/windows/chart_additions.*` | `pivot_import chart-additions XLIO` (byte for byte; xlio's capture, its stored charts those of `chart_change_excel_mac.xlsx`) |
| `xlio/chart_insert_bare.tsv`, `xlio/windows/chart_insert_bare.*` | `pivot_import chart-insert-bare XLIO` (byte for byte; xlio's capture) |
| `xlio/chart_series_color.tsv`, `xlio/windows/chart_series_color.*` | `pivot_import chart-series-color XLIO` (byte for byte; xlio's capture) |
| `xlio/drawing_move.tsv`, `xlio/windows/drawing_move.*` | `pivot_import drawing-move XLIO` (byte for byte; xlio's capture, on `drawing_cut_base.xlsx` with a sheet `Other`) |
| `xlrecalc/files/sort_order.xlsx`, `xlrecalc/*sort_order*` | `sort_order_import build XLRECALC` (an archive of xlrecalc's main: the workbook built by xlrecalc's own `capture/sort_probe.py` `build`, its file times fixed and names scrubbed; the recordings and job copied byte for byte) |
| `entry.tsv`, `refit.tsv` | written by `entry_probe run` and `refit_probe run` themselves, from the run's readings; no saved results to record from |

`layout_accept record` and `enter_accept record` leave the committed bases alone: the edits were
made on those files. Given `--write-base`, they replace them with the base the run made, names
removed.

Workbooks Excel saved are each a run's saved file with names and paths removed, by
`structure_notes scrub SAVED OUT`: on Windows `book_base.xlsx`, `book_excel.xlsx`,
`clear_excel.xlsx`, `dv_overlap_base.xlsx`, `enter_accept_base.xlsx`, `layout_base.xlsx`,
`layout_full_base.xlsx`, `new_workbook.xlsx`, `structure_more_pivot.xlsx`,
`structure_notes_base.xlsx`, `structure_objects_excel.xlsx`, `chart_structure_excel.xlsx`,
`chart_undrawn_excel.xlsx`, `chart_undrawn_formatted_excel.xlsx`, `chart_shapes_excel.xlsx`,
`chart_cache_formats_excel.xlsx`, `pivot_chart_refresh_excel.xlsx`, `pivot_whole_excel.xlsx`,
`pivot_slicer_sheet_built_region.xlsx`, `pivot_slicer_sheet_built_kind.xlsx` and
`pivot_chart_shapes_excel.xlsx`; on
the Mac `book_mac_base.xlsx`, `book_mac_excel.xlsx`, `clear_on_base_mac.xlsx`,
`layout_mac_base.xlsx`, `new_workbook_mac.xlsx`, `structure_objects_excel_mac.xlsx`,
`chart_structure_excel_mac.xlsx`, `chart_undrawn_excel_mac.xlsx`,
`chart_undrawn_formatted_excel_mac.xlsx`, `chart_change_excel_mac.xlsx`, `chart_shapes_excel_mac.xlsx`,
`chart_cache_formats_excel_mac.xlsx`, `pivot_chart_refresh_excel_mac.xlsx`, `pivot_whole_excel_mac.xlsx` and
`pivot_chart_shapes_excel_mac.xlsx` (each run's `none` case). Excel writes new ids and times into every save, so a new
run gives an equal workbook, not the same bytes; a base that later jobs were run on stays as
committed.

Bases made by the package (`base PLATFORM` of `structure_accept`, `structure_more`,
`notes_accept`, `table_accept`, `copy_accept` and `table_convert_calc`; `structure_objects base`;
`row_heights mac-input`, and the job folder's input `row_heights job` writes) are rebuilt by
those actions. Each save takes new ids (`documentId`, `xr:uid`) and the time it was made, so a
rebuilt base equals the committed one but for those; `structure_more`'s bases also number their
shared strings in another order, as the package's sheet rename writes them.

The job manifests in `windows/*.job.json` are the jobs as they ran; a script's job action writes a
new one, under a new `job_id`, from the script as it now is. Copies of sibling packages' captures
are their files copied unchanged: xlio's `tests/captures/sparkline_add.tsv` and `table_dxf.tsv`
(as `sparkline_add_mac.tsv` and `table_dxf_mac.tsv`) and its `windows/sparkline_add.*` and
`windows/table_dxf.*`; its `cell_styles.tsv` (as `cell_styles_mac.tsv`), `windows/cell_styles.*` and
`tests/files/excel/style_base.xlsx` (as `style_base.xlsx`, the base both were made on: Home > Cell
Styles by keys, both platforms, which `tests/test_apply_style.py` checks `apply_style` against);
xlrecalc's `structure_controls.tsv`, `structure_controls_base.xlsx` and
the same under `windows/` with the job.

## Captures

| capture | script | what it holds |
|---|---|---|
| `entry.tsv` | `capture/entry_probe.py` | 145 texts entered into General, Text, `0.00`, `m/d/yyyy` and `0%` cells, each through the object model's `formula` and its `value`: the text shown, the stored type and value, the formula, the number format, the quote prefix and wrapping |
| `refit.tsv` | `capture/refit_probe.py` | 12 row cases and 14 column cases: the height or width after a font size, wrapping, an entry, a cleared cell or a number format changes, live and as saved (`ht`, `customHeight`, `width`, `customWidth`, `bestFit`) |

Both were made with Excel for Mac 16.115 (build 16.115.26110837), en-US.

| capture (Windows) | script | what it holds |
|---|---|---|
| `windows/enter_accept.tsv`, `enter_accept_base.xlsx`, `enter_accept*.job.json` | `capture/enter_accept.py` | 34 texts typed with real keystrokes and 9 pasted outside edit mode into a base Excel made (formatted cells, cells to overwrite, cells marked with a quote prefix); Excel's cells afterwards, its column and row sizes, and the clipboard's plain text and CSV for a block of texts |
| `windows/typing_keys.tsv`, `windows/typing_script.tsv`, `typing_*.job.json` | `capture/typing_jobs.py` | 157 inputs (`entry.tsv`'s texts and texts only edit mode can hold) entered into a new workbook's General, Text, `0.00`, `m/d/yyyy` and `0%` cells: typed with real keystrokes in edit mode (`keys`) and set through the object model's `Formula2` (`script`); per input the formula, value, number format, prefix, stored type, quote prefix, wrapping and cells filled. The routes differ on 15 inputs (`typing_jobs compare`): four are not typed (`=`, `+`, `-`, `@abc` may raise Excel's formula message box); typed, `+1+1` and `-1+1` become formulas, a number into a `0%` cell is divided by 100, `=A1:A3` spills, `#SPILL!` and `#CALC!` are errors, `€5` takes a currency format and `1/2/30` is 2030 (the script reads 1930). A date typed or set takes the formats the Mac gives it |
| `windows/whole_lines.tsv`, `whole_lines.job.json` | `capture/whole_lines.py` | 14 cases of formats on whole columns and rows through the object model (one by a person's keys: Clear Formats on a column): each sheet's `<col>`s, rows and cells with their formats resolved. Excel sets the column's or row's own format and changes every cell it holds; it makes a cell where a formatted column crosses a row with a format of its own (and the reverse), and no other; borders on a whole column keep their left and right edges only; a larger font on a whole column raises the sheet's default row height, on a whole row that row's height; the whole sheet is one `<col>` from 1 to 16384; Clear Formats removes the column's `<col>`. The Mac twin, `whole_lines_mac.tsv` (`whole_lines mac`, AppleScript, Excel for Mac 16.115), has the same records but for the platform's sizes and font attributes |
| `windows/protected_edits.tsv`, `protected_edits.job.json` | `capture/protected_edits.py` | 25 edits, each in a workbook of its own, on a sheet protected through Review > Protect Sheet by keys with the dialog's defaults (no password; selecting cells allowed): whether Excel makes each through the object model. Refused (an error or a refusal): a value or Clear Contents on a locked cell, a copy onto one, any format (on unlocked cells too), rows, columns and cells inserted or deleted, widths, heights and hiding, merging, a hyperlink and a note on an unlocked cell, a table, a conditional format, a validation. Made: a value, Clear Contents and a copy on unlocked cells, a threaded comment on an unlocked cell, the tab color and a rename. The Mac twin, `protected_edits_mac.tsv` (`protected_edits mac`, AppleScript's `protect worksheet`, each edit read back), agrees on every default case it tries and adds the `allow` options: formatting cells, columns and rows (sizes and hiding), inserting rows and columns and inserting hyperlinks on unlocked cells each let their edit through; deleting rows or columns stays refused with its option when the lines hold locked cells (every cell is locked by default). Merging and notes are `unverified` there: the script's statements did not work where the edit is allowed |
| `windows/line_sizes.tsv`, `line_sizes.job.json` | `capture/line_sizes.py` | 6 cases of whole columns and rows cut and pasted on their sheet through the object model (given as the cells they span) with a width, a height, hiding or a format of their own: each sheet's `<col>`s, rows and cells. The destination lines take the source's width, height, hiding and format (a width already there is replaced) and the source lines go back to the sheet's defaults (no `<col>`, no `ht`). The Mac twin, `line_sizes_mac.tsv` (`line_sizes mac`, AppleScript's `cut range` then `paste worksheet`, Excel for Mac 16.115), writes the same but for the platform's sizes |
| `windows/outline.tsv`, `outline.job.json` | `capture/outline.py` | 8 cases of Data > Group, Ungroup, Hide Detail and Show Detail by a person's keys on whole rows and columns: each sheet's `<sheetPr>`, `<sheetFormatPr>`, `<col>`s and rows. A group gives its lines `outlineLevel` (one more per nesting) and the sheet `outlineLevelRow`/`outlineLevelCol`, the deepest; a grouped column without a `<col>` gets the default width; no `outlinePr` is written. Hide Detail hides the lines (a column as `width="0" hidden="1" customWidth="1"`) and marks the line after them `collapsed="1"`; Show Detail removes both. The Mac twin, `outline_mac.tsv` (`outline mac`, Command+Shift+K and J, the Data menu's Hide and Show Detail, Excel for Mac 16.115), writes the same but for the platform's sizes |
| `windows/autofilter_record.tsv`, `autofilter_record.job.json` | `capture/autofilter_record.py` | 13 cases on the list A1:C7: Data > Filter by keys (Ctrl+Shift+L) on and off, and the object model's `AutoFilter` with each kind of criterion: each sheet's `<autoFilter>`, its `_xlnm._FilterDatabase` name and its hidden rows. Turning the filter on writes the element and a hidden sheet-level name for the list; a comparison is a `customFilter` (`and` for two), an or of two equals a values list, values a `filters` list, top N `top10` with the threshold found (`filterVal`), above average a `dynamicFilter` with the mean; the rows not matching are hidden; turning it off removes the element and keeps the name. Which rows a criterion matches is recorded here, not derived |
| `windows/autofilter_match.tsv`, `autofilter_match.job.json`, `autofilter_match_mac.tsv` | `capture/autofilter_match.py` | 124 cases (114 on the Mac, whose `autofilter range` takes no numeric criterion), one sheet each, a list in column B: the criterion written as the sheet's filter record and reapplied by Excel (Windows Ctrl+Alt+L, Mac `apply filter`), or applied by the object model; each sheet's saved `<autoFilter>`, a color filter's `dxf` and its hidden rows. Values lists, comparisons and wildcards, top and bottom (items, percent, ties, rows hidden by hand), averages, the 20 dynamic date types over 815 days around the day built, cell and font colors (direct, conditional, theme and indexed), icons, two columns, trimming, errors, merged cells. The rows kept are recorded for each case, not derived from a rule; the platforms agree on every case both ran. Theme and indexed colors match a criterion's RGB by their resolved color (a tint applied, the theme's and the default palette's colors); a font of theme color 1 and indexed 64 are automatic, explicit black is not; a criterion whose own color is a theme or indexed color keeps nothing. A values list is saved sorted as text, without case (`10`, `9`, `a`, `b`, `C`, `e`, `é`). Top 10 on a column holding an error: refused by Windows' object model; a record reapplied there keeps every row |
| `windows/autofilter_more.tsv`, `autofilter_more.job.json`, `autofilter_more_mac.tsv` | `capture/autofilter_more.py` | Records reapplied, the object model's own, and Data > Clear (Windows Alt, A, C; Mac `show all data`). A cell-color format with white in both slots keeps the white cells; one with a foreground alone keeps that color (with `autofilter_match`'s `g_cell_red_excel`: a red foreground over a white background keeps the cells with no fill). Five date groups are saved years descending, each year's whole-year group first, then its months and days ascending. The object model writes white as white in both slots, No Fill as a `none` pattern (indexed 64 and 65), Automatic font color as a foreground `auto`. Data > Clear removes every column's criterion, keeps the filter, and shows every row of the list, one hidden by hand included; a row below the list stays hidden. Both platforms the same (the object model's cases are Windows') |
| `windows/find_look_in.tsv`, `find_look_in.job.json`, `find_look_in_mac.tsv` | `capture/find_look_in.py` | Find Next from A1, 14 searches over eight cells, looking in formulas, values or notes (Windows: the Find dialog by keys, the selection after each Find Next; Mac: AppleScript's `find` and `find next`). Formulas: the formula-bar text (`1234` finds 1234 under `#,##0`; `,` finds a formula's text). Values: the displayed text (`,` finds 1,234 under `#,##0` and a formula's result `1,234`; `2468` finds `=A2*2`'s result; `1234` no longer finds the formatted one); a date under `yyyy-mm-dd` is not found by `2025-03`. Notes: the note's text. Cells in order by rows after the active cell, wrapping. Nothing found: Windows leaves the selection, the Mac's `find` errs. Both platforms the same |
| `windows/region_edits.tsv`, `region_edits.job.json`, `region_edits_mac.tsv`, `files/region_edits_base.xlsx` | `capture/region_edits.py` | Edits under Germany's settings (Windows: the job's `region`; the Mac: Excel started under `de_DE`; Excel's language English on both), each case on a copy of a base made in en-US: 72 texts typed over nine formats and 8 into checked cells, 5 into narrow columns, 8 columns fitted, filters by the Custom AutoFilter box (Windows) and the object model, 14 filters a file holds reapplied, 3 sorts, 6 Replace All, a cell a chart reads changed, a pivot table grouped by months, years and weeks, refreshed, and its details. Windows saves by Ctrl+S. **Typed:** a number or an amount keeps the cell's format, dollars included; the dollar codes beside the ids 6 and 44 move to custom ids once an amount is typed. **Lists:** an inline item `1.5` is the first of May; the Mac takes `1,5` for it too, Windows refuses it. **Filters:** "equals" and lists of values are saved as the text shown (`1,5`) and match it; the other comparisons are saved in en-US's form (`2.5`, a date's serial), a text read by the region (`2.5` is 2 May). **Replace All** reads values and formulas as the region's formula bar shows them (`1,5`, `01.02.2026` on the Mac too, `=A1*1,5+SUM(A1;A2)`), and stops at a formula it breaks. **Charts:** a built-in format's code is en-US's in a cache. On Windows the caches of charts 2 and 4 hold two codes misread (`#.##000`): the job's own calls to Excel are in English, and charts it opened keep what they made; `region_open`, where a person's keys enter the cells again, has them right. **Pivot tables:** month names in German (`Mrz`, the Mac's `Mär`); a table grouped in en-US takes them at its refresh, its hidden month still hidden; the details' date columns have the code `dd/mm/yyyy` (the Mac `dd/mm/yy`). The box `box_date_after` was not reached: its key opens another entry. The Windows job names its region (the job format's [`region`](https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md)) |
| `windows/region_open_de.tsv`, `region_open_en.tsv` and their `.job.json`, `region_open_de_mac.tsv`, `region_open_en_mac.tsv`, `files/region_open_*.xlsx` | `capture/region_open.py` | Three files xlcraft saved: each platform's, with every kind of edit made under Germany's settings, and one saved in en-US, under Germany's settings twice and in en-US again. Excel opens each without a repair (Windows with repairs refused), under Germany's settings and en-US's, and shows the texts xlcraft reads. On Windows three cells the charts read are typed again before Ctrl+S, so that Excel caches them as for a person (else the job's English calls show in the caches): dates among labels are cached as the region shows them (`05.01.2026`). Show Details of a column of times: format 21 in Germany and 19 in en-US, the table's column 26 `hh:mm:ss` and 24 `h:mm:ss AM/PM`. The Windows job under Germany's settings names its region (the job format's [`region`](https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md)) |
| `region_edits_es`, `region_edits_mx`: each `windows/<suite>.tsv`, `<suite>.job.json`, `<suite>_mac.tsv`; `files/region_edits_es_base.xlsx` | `capture/region_edits.py` | The edits of `region_edits` under Spain's and Mexico's settings, on one base with Spanish names: 99 texts typed over nine formats (`5-ene-26`, `3 sept 2026` and `2:30 p. m.` among them), checked cells, fitted columns, filters by the box, the object model and held by the file, sorts, Replace All, charts and the pivot table. **Order:** `ñ` is a letter after `n` in a sort and in a filter's "greater than" (`Nunzio`, `Nuñez`, `Ñandú`, `Oca`). **Filters:** a filter of this week starts it on Sunday in Spain too; a held `1/2/2026` is the file's 2 January; `2.5` typed for "greater than" in Spain, a text there, is saved as `2.5` and hides every number, and reapplied from the file it is two and a half. **A file's own `dd/mm/yyyy`** is the built-in format 14 where it is the region's short date (Windows). **Lists:** in Spain the Mac takes `1.5` typed for an inline item `1.5`, stores the number 1.5 and refuses `1,5`; Windows stores the text. **Replace All** in Mexico makes `SUM(A1.A2)` of `SUM(A1,A2)`, which Excel takes for a field of a data type (`#FIELD!`). In Windows' charts 2 and 4 the job's English calls leave codes misread, as in `region_edits`. The Windows job names its region (the job format's [`region`](https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md)) |
| `region_open_es`, `region_open_mx`: each `windows/<suite>.tsv`, `<suite>.job.json`, `<suite>_mac.tsv`; `files/<suite>_*.xlsx` | `capture/region_open.py` | The three files of `region_open` edited under Spain's and Mexico's settings, each opened in its own region: no repair, and the texts xlcraft reads. Show Details of a column of times: format 21 in Spain; in Mexico 19, the table's column `h:mm:ss AM/PM` without a language. The Windows job names its region (the job format's [`region`](https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md)) |
| `region_more`: `windows/region_more.tsv`, `region_more.job.json`, `region_more_mac.tsv`; `files/region_more_base.xlsx` | `capture/region_edits.py` | Under Spain's settings, on a workbook made in en-US: pivot tables whose label filters hold texts, refreshed; one with a slicer over months, January and May chosen; texts typed into a table. A held "greater than" `1.5` compares the number, and `1,5` a text with the texts shown; "equals" compares the text shown (`1,5` keeps 1.5, and `1.5` nothing). The slicer's months keep their choice by their place: `ene` and `may`. A header typed as `1,5` or a date is the text shown; a formula fills its column, whose empty cells stay General beside a column of dates. The Windows job names its region (the job format's [`region`](https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md)) |
| `region_labels`: `windows/region_labels.tsv`, `region_labels.job.json`, `region_labels_mac.tsv`; `files/region_labels_base.xlsx` | `capture/region_edits.py` | Texts typed into the dialog of a pivot table's label filter (Windows: the menu Label Filters; the Mac: the filter window) under Germany's settings, 47 filters over five fields: numbers alone; numbers and one word; numbers and texts that read as numbers; dates and numbers; all of them. **Windows** reads the text by the region on the field of numbers alone, and writes it as typed with the number it tests beside it (`1,5` and `1.5`, `1.000` and 1000, `50%` and 0.5, `1,5 €` and 1.5, `1.5` and the serial of 1 May); where a text or a date is among the items it writes the text alone and compares texts, dates too. **The Mac** writes the text as typed on every field, and on numbers alone tests what it reads as in en-US (`1.000` is 1, `1,5` a text); it has no "not between". "Contains" matches the text shown. The Windows job names its region (the job format's [`region`](https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md)) |
| `windows/pivot_no_author.tsv`, `pivot_no_author.job.json`, `pivot_no_author_mac.tsv` | `capture/pivot_no_author.py` | xlio's `basic` pivot table, its cache written without `refreshedBy` (as `Sheet.refresh_pivot` writes one in a workbook opened without `author=`; `tests/test_pivot.py`), opened and saved, and opened, refreshed and saved: Excel opens it on both platforms, keeps the cache without `refreshedBy` when it only saves, and writes one (its own account's, not recorded) when it refreshes |
| `windows/sort_moves.tsv`, `sort_moves.job.json`, `sort_moves_mac.tsv` | `capture/sort_moves.py` | Data > Sort (the object model's `Worksheet.Sort`; AppleScript's `sort`) of a list by Qty ascending with a header row, whole and without its first column: values, formulas (each keeping its relative form on its new row) and direct formats move with their rows, and so do notes and links; conditional formats and validations stay where they are. Both platforms the same |
| `windows/sort_more.tsv`, `sort_more.job.json`, `sort_more_mac.tsv` | `capture/sort_more.py` | `sort_moves`' list with a threaded comment on B3 and two links over several cells, sorted by Qty: the thread and its placeholder note move with their row (B3 to B2); a link over C2:D2 moves with its row (to C4:D4); a link over A4:A5, whose rows the sort parts, stays where it was. Both platforms the same |
| `windows/style_lines.tsv`, `style_lines.job.json`, `style_lines_mac.tsv` | `capture/style_lines.py` | 9 cases of a built-in cell style given to whole columns and rows through the object model (`Range.Style`; the Mac: AppleScript's `style object`): each sheet's `<col>`s, rows and cells with their formats resolved. The column or row takes the style, and every cell it holds; a styled column makes a cell where it crosses a row with a format of its own, a styled row makes none where it crosses a column with one; Normal on a formatted column removes its `<col>`; Heading 1 (a thick bottom border, 15 points) on a column marks the sheet's default row and every row `thickTop`/`thickBot` and raises the default height, on a row refits it and marks the row below `thickTop` with a height. Both platforms alike but for their sizes (Excel 16.0.20527.20196; Excel for Mac 16.115) |
| `windows/border_lines.tsv`, `border_lines.job.json`, `border_lines_mac.tsv` | `capture/border_lines.py` | 9 cases of `style_lines`' method with styles whose borders mark rows: `Heading 3` (medium bottom), `Total` (thin top, double bottom; one row, two rows) and `Check Cell` (double on every side), on whole columns and rows, both platforms. The marks follow the cells' rule on both: a medium bottom edge marks its row `thickBot` only, a double edge both rows beside it (a top edge the row above `thickBot`, a bottom edge the row below `thickTop`); a styled column marks the sheet's default row and every row as its edges do. Rows beside a styled row are refitted, the row above with the larger descent of a marked row on both platforms. The platforms differ in one: whole rows given `Heading 3` (one row, two rows, a row with a fill of its own) keep no height of their own on the Mac, where Windows writes `ht` a pixel taller; the Mac shows them at the default height (the probe below). `border_lines mac-heights` is a probe beside it (rows' heights as the Mac's Excel shows them, in session and reopened; not a recording) |
| `windows/sheet_lines.tsv`, `sheet_lines.job.json`, `sheet_lines_mac.tsv` | `capture/sheet_lines.py` | 6 cases of the whole sheet formatted (the object model: italic, a fill) or its formats cleared (Windows: a person's Ctrl+A, then Clear Formats or Clear All; the Mac: AppleScript) over a row, and a row and a column, with formats of their own, both platforms, alike. Formatting: one `<col>` from 1 to 16384 (split around a formatted column, which keeps its format with the change), each formatted row's own format changed as its cells are, and no cell made where a row crosses the columns. Clear Formats: every line's own format goes, the cells kept without a format; Clear All leaves no row, column or cell |
| `windows/sort_color.tsv`, `sort_color.job.json`, `sort_color_mac.tsv` | `capture/sort_color.py` | 5 sorts of a list through the object model: by cell color on top and on the bottom, by font color, by an icon of `3Arrows`, and by cell color then a value key (Windows: the job format's `sort` with `sort_on`; the Mac: **macros from the capture helper were run**, `SortByColor` and `SortByIcon`, and AppleScript's `add sortfield` and `apply sort` for the value key). The platforms write the same. Rows with the color or icon come first (on top) or last (on the bottom), each group in its order before; the sheet's `sortState` keys carry `sortBy="cellColor"`/`"fontColor"` with a `dxfId`, or `sortBy="icon"` with `iconSet` and `iconId` (the icon's index from 0), each key's ref the cell given. Each color key adds a dxf, none shared: a cell color as `<fill><patternFill patternType="solid"><fgColor rgb/><bgColor indexed="65"/></patternFill></fill>`, a font color as the key's font whole (every attribute written, `b val="0"` and the like); Excel numbers the dxfs at the save from the last sheet back |
| `windows/outline_settings.tsv`, `outline_settings.job.json`, `outline_settings_mac.tsv` | `capture/outline_settings.py` | 8 cases of where an outline's summaries go set through the object model (`Outline.SummaryRow`, `SummaryColumn`; Data > Outline Settings; the job format's `outline_settings`, AppleScript's `outline object`), before or after rows or columns grouped and their detail hidden: each sheet's `<sheetPr>`, `<sheetFormatPr>`, `<col>`s and rows. The setting writes `summaryBelow="0"` or `summaryRight="0"` (removed again for the default); a group whose detail is hidden gets a `collapsed` mark on its summary line on the new side too, the old mark kept; Show Detail from the new summary clears that mark only. Both platforms alike (Excel 16.0.20527.20196; Excel for Mac 16.115) |
| `windows/sheet_copy_parts.tsv`, `sheet_copy_parts.job.json`, `sheet_copy_parts_mac.tsv` | `capture/sheet_copy_parts.py` | xlio's `copies` base, with a formula naming its table on each sheet, its sheet `Data` copied after `Other` once and twice (`Worksheet.Copy`; AppleScript's `copy worksheet`): the sheets in order and what `copies_import`'s `records` records. The copy is `Data (2)`, a second `Data (3)` placed before it; its table is `Sales3`, then `Sales4` (one past the highest id, plus one, as for a range copy); the copy's formulas name the copy's table, the other sheet's keep `Sales`; notes, the thread and drawings are copied with their boxes and anchors where the source has them. Both platforms alike |
| `windows/clear_rows.tsv`, `clear_rows.job.json`, `clear_rows_mac.tsv` | `capture/clear_rows.py` | 6 cases of Clear Formats (and one Clear All) on whole rows with formats of their own (Windows: a person's keys, Shift+Space then Alt H E F or A; the Mac: AppleScript's `clear range formats`, `clear range`): each sheet's `<col>`s, rows and cells with their formats resolved. The rows lose their format (`s`, `customFormat`) and keep their height; every cell in them loses its format, a cell where a formatted column crosses them included (the column keeps its own); Clear All empties the cells and the row's element goes. Both platforms alike but for their sizes |
| `insert_formats_base.xlsx`, `windows/insert_formats.tsv`, `insert_formats.job.json`, `insert_formats_mac.tsv` | `capture/insert_formats.py` | 18 insertions of whole columns, whole rows and cells beside formatted, filled, hidden, sized and merged ones: the formats and sizes the new ones take |
| `windows/table_copy_repeat.tsv`, `table_copy_repeat.job.json`, `table_copy_repeat_mac.tsv` | `capture/table_copy_repeat.py` | A block holding a whole table copied onto two or four of its sizes (`Range.Copy` with a destination; AppleScript's `copy range`). Excel refuses on both platforms: on Windows the copy raises ("Copy method of Range class failed") after filling every tile's values and making one table (`Sales3`, the first tile); on the Mac AppleScript raises a parameter error and nothing is saved |
| `windows/sort_state.tsv`, `sort_state.job.json`, `sort_state_mac.tsv` | `capture/sort_state.py` | The list A1:C7 sorted (8 cases: keys given as their header cell or a cell further down, two keys, no header, case-sensitive, a custom list; on Windows also a person's Sort A to Z and Z to A from a cell) through the object model (`Worksheet.Sort`; AppleScript's `sort`): the sheet's `sortState` and the rows. Excel writes `<sortState ref>` over the sorted rows (the header left out), `caseSensitive="1"` when asked, and one `sortCondition` per key with `descending="1"` and `customList` as given; the condition's `ref` is the key as given (the object model's cell, `B1` or `B4`; a person's sort, the active cell to the range's last row, `B3:B7`). Both platforms alike |
| `windows/table_sort.tsv`, `table_sort.job.json`, `table_sort_mac.tsv` | `capture/table_sort.py` | Sorts inside a table (A1:C7): through the object model over the whole table, its data rows, two of its columns, by two keys (`Worksheet.Sort`; AppleScript's `sort`), and on Windows by a person (Data > Sort A to Z from a cell; the table's filter button): the table part, the sheet's `sortState` and the rows. Windows' object model sorts the range given and writes the sheet's `sortState`, the table part untouched, as for a plain range; a person's sort writes the table's own `sortState` (after its `autoFilter`; the key from the active cell to the end, `B3:B7`, or from the button, the whole column, `B1:B7`) and none on the sheet. Excel for Mac's AppleScript `sort` of a range inside a table sorts the whole table, its header row as data when told there is none (`columns`: the header sorted to row 7, the table's columns renamed), writing the sheet's `sortState` over the table. Its `mac-listsort` (`table_sort_list_mac.tsv`) sorts the table through its own sort object in AppleScript, as the object model sorts a table (a key on `Qty` from its header down, ascending): Excel for Mac writes the table's own `sortState` (`ref` the data rows, the key `B1:B7` as given) and none on the sheet, the form Windows' filter button writes. Its `mac-person` and `mac-dialog` actions (a person's Data menu and Data > Sort... on the Mac, through System Events) record nothing yet: the Mac's Data menu has no Sort A to Z, and the Sort dialog, opened, was not accepted by Return |
| `windows/pivot_destination.tsv`, `pivot_destination.job.json` | `capture/pivot_destination.py` | A pivot table built through the object model (`PivotCaches.Create`, `CreatePivotTable`, the fields placed; alerts off) where it would cover a value, a table, a merge or another pivot table, and on empty cells: Excel refuses over another pivot table ("there's already a PivotTable there"); over a value, a table or a merge it leaves the new table unbuilt (one cell, its fields not laid out) and the cells as they were; on empty cells it builds it. Windows only: Excel for Mac's AppleScript makes no pivot table |
| `windows/table_copy_names.tsv`, `table_copy_names.job.json`, `table_copy_names_mac.tsv` | `capture/table_copy_names.py` | A whole table copied with its cells (`Range.Copy`; AppleScript's `copy range`), from workbooks holding one to three tables, a name taken, to another sheet, a copy of a copy: the copy's `id` is one past the workbook's highest, and its name is the source's with that id plus one after it (`Sales` to `Sales3` with id 2, `Sales4` with id 3; a copy of `Sales3` is `Sales34`: nothing is stripped). The ids are consecutive in every case, so "the count of tables after the copy, plus one" fits as well. Case `digit_end` names a table `T1`, a cell's address, which Excel refuses: Windows did not open it, the Mac's copy erred. Both platforms the same |
| `windows/replace_all.tsv`, `replace_all.job.json` | `capture/replace_all.py` | Replace All on ten cells (texts in several cases, a quote-prefixed text, a number, formulas), one case by keys (Ctrl+H) and eight through the object model's `Range.Replace`: each cell's type, formula, value and quote prefix. Formula text is searched too (`"Low"` inside a formula's string, a reference `A6`); a replaced cell is entered again, so `5x` without `x` is the number 5 and `zz=1` without `zz` the formula `=1`; a quote prefix stays; wildcards match within the cell. The keys route equals the object model's. The Mac twin, `replace_all_mac.tsv` (`replace_all mac`, AppleScript's `replace`), equals Windows on every object model case |
| `windows/replace_more.tsv`, `replace_more.job.json`, `replace_more_mac.tsv` | `capture/replace_more.py` | Replace All through the object model, 11 cases on ten cells (texts, a text holding `*`, 1234 under `#,##0`, a date, TRUE, a quote-prefixed and a plain `x12`, `Low`, `=A4+2`): each cell's type, formula, value, number format and quote prefix. Replace reads a cell as the formula bar shows it: 1234 without its comma (`,` changes nothing), a date as `3/5/2025` (`457` changes nothing, `3/` makes it 4/5/2025, format kept), TRUE as `TRUE` (FALSE replaces it, a logical). `*` matches as few characters as it can (`a*b` in `aXbYb` makes `ZYb`), `?` one, `~*` a star. A changed cell is entered again (`x12` without `x` is the number 12), except a quote-prefixed one, which stays text and keeps the mark; a cell replaced by nothing is removed. Both platforms the same |
| `windows/page_setup.tsv`, `page_setup.job.json` | `capture/page_setup.py` | 13 cases of page setup through the object model's `PageSetup` and two by keys on the Page Layout tab (Orientation, Set Print Area): each sheet's `<sheetPr>`, `<printOptions>`, `<pageMargins>`, `<pageSetup>`, `<headerFooter>`, print names and relationships. Every sheet given a page setup also gets a printer settings part and its default printer's paper size (`paperSize="9"` here: the capture machine's default printer had A4, as the header records; not Excel's default for an en-US workbook); margins are stored in inches, fitting as `fitToPage` with `fitToHeight="0"` for automatic, print area and titles as sheet-level names. The keys routes equal the object model's. The Mac twin, `page_setup_mac.tsv` (`page_setup mac`, AppleScript's `page setup object` by the names of Excel for Mac's scripting dictionary: `page orientation`, and fitting as `zoom` set to `false` then `fit to pages wide` and `tall` as integers), writes no printer part and `horizontalDpi="0"` (a default printer or none gives the same file); the dictionary has no paper size and no form for automatic pages tall, so **macros from the capture helper were run** for them (`SetPaperSize` for `om_a4`, `FitAutomatic` for `om_fit_wide`: `capture/mac_helper.py`; each call listed in the recording), writing `paperSize` and `fitToHeight="0"` as Windows does, and a Mac case of its own, `mac_fit_2x3`, fits two pages wide by three tall (`fitToWidth="2" fitToHeight="3"`) |
| `windows/outline_levels.tsv`, `outline_levels.job.json` | `capture/outline.py` (`levels-job`) | Rows 2 to 9 and 3 to 5 and columns C to E grouped through the object model, then the outline shown to a level (`Outline.ShowLevels`): the lines at that level or deeper are hidden, the others shown, and only the summary lines of that level's groups are marked `collapsed` (a deeper group's summary, hidden, is not) |
| `windows/hide_then_size.tsv`, `hide_then_size.job.json` | `capture/hide_then_size.py` | Row 5 or column C hidden, then given a size through the object model (`RowHeight`, `ColumnWidth`) or by keys (Format > Row Height or Column Width on a selection spanning it): the line is shown with the size, on both routes. The Mac twin, `hide_then_size_mac.tsv` (AppleScript), the same |
| `windows/freeze_panes.tsv`, `freeze_panes.job.json` | `capture/freeze_panes.py` | 12 cases of View > Freeze Panes, Freeze Top Row and Freeze First Column by a person's keys, on a sheet scrolled or not: each sheet's view, pane and selections as saved. Excel freezes what is visible above and left of the selected cell (scrolled to C10 with E15 selected: rows 10 to 14 and columns C and D), and with A1 selected, or a cell above the visible top, at the middle of the window (its size: 20 columns and 27 rows here); Freeze Top Row freezes the visible top row; the command on a frozen sheet unfreezes it. The Mac twin, `freeze_panes_mac.tsv` (`freeze_panes mac`, AppleScript's `freeze panes` of the window, Excel for Mac 16.115, the Freeze Panes cases only), writes the same views but for the window's middle (11 columns and 19 rows) |

Made with Excel for Windows 16.0.20527.20196 (Microsoft 365), en-US, code page 1252.

`ui_only_mac.tsv` (`capture/ui_only.py mac`, Excel for Mac 16.115, AppleScript's `protect worksheet`): protection for the user interface only, the object model's `Protect UserInterfaceOnly:=True`. While it holds, a script changes a protected sheet's locked cells, their fonts, inserts rows and deletes columns; it is not saved (the sheet's `<sheetProtection>` is as for plain protection) and after the workbook is opened again the same edits are refused. On a sheet protected with a password, asking for it without the password opens Excel's Unprotect Sheet dialog, and with a wrong password nothing changes and the edits stay refused. AppleScript reports no error for an edit a protected sheet refuses: each edit is read back. The Windows twin, `windows/ui_only.tsv` (`ui_only job`, the job format's `protect`, `try_edit` and `reopen`), agrees: edits made while the setting holds, refused after a reopen; a wrong password is refused with Excel's error ("The password you supplied is not correct"), and asking without it opens the Unprotect Sheet dialog, where the runner stopped the job (its last line).

`trailing_breaks_mac.tsv` (`capture/trailing_breaks.py mac`, Excel for Mac 16.115, by
Command+V) and its Windows job (`xlcraft-20261206-123104-trailing-breaks`, same build as above)
paste text ending in no, one and two line breaks (LF, CR LF, CR) above a block filled
beforehand. Both platforms agree: a last CR LF or CR adds nothing, a last LF adds an empty row,
which empties the cells it covers.

`layout_mac.tsv` with `layout_mac_base.xlsx` (`capture/layout_accept.py mac`, Excel for Mac
16.115) and `windows/layout.tsv` with `windows/layout_base.xlsx` and its jobs: Excel's sheet
records (`sheetFormatPr`, `cols`, `mergeCells`, every `row`) after hiding a column and two rows,
merging, unmerging and typing ten numbers and dates into default-width columns; on the Mac also
a column width, a row height and fitting two columns and two rows (on Windows these are
`windows/layout_full.tsv`, below). xlcraft's records equal Excel's on both platforms. What they show about typing:
a General number too wide is widened to its General text, every character counted as a digit
of the Normal font plus autofit's padding (`1.23457E+11`: 11 digits); a General number with
decimals is rounded to fit, keeping one decimal (`1234567.891` widens to 9 characters on
Windows and fits the Mac's wider default); other formats widen to autofit's width of the
displayed text, a `_)` measured as `)`; a typed formula's result widens too. The Mac run also changes a font
size, wraps a long text and gives a number `#,##0.00`: the column widens and the rows refit,
as xlcraft does, descents included.

`windows/new_workbook.xlsx` (job `xlcraft-20261206-123050-new-workbook`, `new_workbook` saved
untouched) and `new_workbook_mac.xlsx` (`capture/new_workbook.py mac`), names and the save
folder removed: the workbook File > New makes. Two saved on each platform differ only in
`documentId`, the view's and the sheet's `uid`, the times, the names and `absPath`. Between the
platforms, `app.xml`'s `Application`, `fileVersion rupBuild`, `calcPr calcId`, the window's
position and size, the Normal font's size (11 on Windows, 12 on the Mac) and the sheet's
`sheetFormatPr` (the Mac adds `baseColWidth="10"`; rows 15 or 16 points; descent 0.25 or 0.2)
differ; the theme, the content types and the relationships are the same. xlcraft keeps the parts
as data (`src/xlcraft/blank/`) and fills these in.

`clear_mac.tsv` with `clear_mac_base.xlsx` (`capture/clear_accept.py mac`, Excel for Mac 16.115;
names removed, a note's author written `Author`): Excel's Clear commands on rows holding a
formatted number, a formatted formula, a note, a hyperlink and a conditional format. Clear
Contents removes values, formulas and the hyperlink, keeping formats, the note and the
conditional format; Clear Formats resets the cells' formats, removes the conditional format
over the range and unmerges, keeping values, the note and the hyperlink (its cell loses the
Hyperlink style); Clear All removes everything; Clear Notes the note alone. A range takes no
`clear hyperlinks` on the Mac; `Hyperlinks.Delete` removes the link and its cell's Hyperlink
style. The TSV holds the rows without a note, link or conditional format.

`windows/clear_excel.xlsx` with `windows/clear.job.json` (job `xlcraft-20261206-123039-clear`,
the job format's `clear`, listed in sheetmill's
[`docs/capture-jobs.md`](https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md); Excel for
Windows 16.0.20527): the same clears on the Mac capture's base, through
Excel's own commands, Clear Hyperlinks (`ClearHyperlinks`) included. The cells, conditional
formats, hyperlinks, notes and note boxes Excel keeps are those the Mac kept, and xlcraft keeps
the same on both. Clear Hyperlinks removes the link and keeps its cell's Hyperlink style, where
the Mac's `Hyperlinks.Delete` also resets it: a difference of command, not of platform. Excel's
save of the Mac file also writes its own descent into every row, its own note boxes and new
relationship ids, which xlcraft leaves as they were.

`clear_on_base_mac.xlsx` (`capture/clear_accept.py mac-base`, Excel for Mac 16.115, names
removed): the same clears on the same base on the Mac. Every cell, conditional format, link
and note equals xlcraft's but the cleared link's cell, whose style `Hyperlinks.Delete` resets.
Both platforms' saves also renumber the remaining note boxes' `z-index`, which xlcraft keeps.

`book_mac_*.xlsx` and `windows/book_*.xlsx` (`capture/book_accept.py`; Mac by AppleScript,
Windows jobs `xlcraft-20261206-123034-book-base` and `-123033-book-excel`; names and folders
removed): Excel adds a sheet after the active one (on the Mac with its own name, `Sheet2`), adds
one before another, moves one, hides one, colors a tab, sets a workbook and a sheet name,
deletes a name and activates a sheet. Excel's save renames the sheets' parts in tab order and
renumbers the workbook's relationships; matched by name, every part xlcraft writes equals
Excel's on both platforms, the added sheets' root element (revision namespaces, `xr:uid`)
included.

`windows/layout_full.tsv` with its base and jobs (the job format's `set_size` and `autofit`):
the Mac's sizes, fits and refits made on Windows. Every record equals xlcraft's, a height of
22.3 points included (saved as 22.35).

`windows/row_heights_set.tsv`, `windows/row_heights_file.tsv` (job
`xlcraft-20261206-123054-row-heights`, committed with `windows/row_heights_rule.job.json` and its
input `windows/row_heights_stored.xlsx`; Excel for Windows 16.0.20527, 96 dpi, Aptos Narrow 11)
and `row_heights_mac_set.tsv`, `row_heights_mac_file.tsv` (`capture/row_heights.py mac`, Excel
for Mac 16.115, input `row_heights_stored_mac.xlsx`): 932 heights set one row at a time (every
0.01 point in 10-13 and 20-23, 300 seeded in 0.25-409, 30 with three or four decimals), read
back and saved; and a file storing the same heights as `ht`, and in rows 1001-1932 the values
Excel saves for them, opened, read and saved again, so each stored value is paired with Excel's
reading of that same value. Excel keeps a height as a whole number of its platform's unit: a
quarter pixel (3/16 point at 96 dpi) on Windows, a quarter point on the Mac. A set height is
rounded half up to twips, then to the nearest unit; a stored `ht` is truncated to twips first.
Windows saves the height rounded up to a whole twip (22.3 is saved as 22.35) and reports it to
the nearest quarter point (22.25); the Mac saves and reports the unit itself (22.25). A value
Excel saved is read back as itself on both platforms. xlcraft stores heights by this rule.

`windows/wrap_fit.tsv` and `wrap_fit_mac.tsv` (`capture/wrap_fit.py`): wrapped texts in columns
set to 18.5 units, then fitted. On both platforms Excel fits a wrapped text to its lines as they
wrap at the column's width (a long text, a text with a line break, a word that cannot break all
stay near 18.5); a short wrapped text fits as any text. xlcraft gives the same widths on both
platforms, its lines from xlformat's `wrap_lines`.

`windows/wrap_held.tsv` (job in `windows/wrap_held.job.json`) and `wrap_held_mac.tsv`
(`capture/wrap_fit.py held-job`, `held-mac`): one wrapped text per row and column, its column's
width changed after wrapping was turned on (narrower and wider than the default, with and
without AutoFit), before it, and followed by a row AutoFit. On both platforms a row keeps the
height it was fitted at when wrapping was turned on, whatever its column's width becomes, until
the row itself is fitted again; and a column's AutoFit lays its wrapped cell out at the wider of
the column's width and the width its row was fitted at, so a narrowed column fits back to lines
wrapped at the default width. On Windows an AutoFit that keeps a column's width as it is leaves
its record alone (no `bestFit`). xlcraft's records equal Excel's in every case.

`windows/structure.tsv` (job in `windows/structure.job.json`, on `windows/structure_base.xlsx`)
and `structure_mac.tsv` (`capture/structure_accept.py mac`, on `structure_base_mac.xlsx`; Excel for
Mac 16.115): rows, columns and cells inserted and deleted, a sheet renamed and one deleted, each
sequence on its own copy of a base made by xlcraft; a column fitted after rows are inserted above
its wrapped text, one fitted after the column before it is deleted, and a cell changed before a
row is inserted above it; and eight edits Excel refuses. Every cell, formula, name, merge, column
and row record equals xlcraft's, and so do the sheets and names `docProps/app.xml` lists, but
for one: Excel quotes a sheet-level name's sheet there as a formula does (`'Other sheet'!Local`).
Inserted rows take
the height of the row above them; on Windows a row whose cells were shifted is refitted. Excel
refuses an insertion through a legacy array, one that pushes a cell off the grid, and names that
hold `:`, are `History`, are longer than 31 characters, start with `'` or are taken; a deletion
of part of a legacy array is refused on Windows, and on the Mac makes no change without an
error.

`windows/structure_more.tsv` (job in `windows/structure_more.job.json`, on
`windows/structure_more_base.xlsx`; the pivot table Excel made, `windows/structure_more_pivot.xlsx`)
and `structure_more_mac.tsv` (`capture/structure_more.py mac`, Excel for Mac 16.115): each case on
its own copy, saved, so an edit Excel makes without an error and without a change shows. Excel
makes a shift of cells that cuts a merge, unmerging it, on both platforms. It refuses shifting
cells through a table, and a sheet name taken by another in any case, `History` in any case,
one holding `\ / ? * [ ] :` or ending with `'`; it takes `x'y`, 31 characters, and a change of
case of the sheet's own name. Deleting rows through a table's header row but not the whole table
is refused on Windows and makes no change, without an error, on the Mac; deleting the whole
table's rows removes the table, as xlcraft does. On
Windows, rows or columns inserted through a pivot table are refused. When the active sheet is
deleted, the next visible sheet after it becomes active, or the last visible one before it when
none follows, hidden sheets skipped, on both platforms.

`windows/structure_notes.tsv` (job in `windows/structure_notes.job.json`; each sequence's base
saved by Excel after `add_note` and `add_threaded_comment`, one committed as
`windows/structure_notes_base.xlsx`, names removed) and `structure_notes_mac.tsv`
(`capture/structure_notes.py mac`: Excel for Mac 16.115 edits that Windows base, as its
AppleScript adds no threaded comment): rows, columns and cells inserted and deleted on a sheet
with three notes and two threaded comments. On both platforms every note and thread moves with
its cell, and goes with a deleted one, as xlcraft moves them. Inserted rows take the formats the
row above has, and a merge they extend holds a cell in each of them. The notes' boxes differ in
two ways. On Windows, rows 2 and 3 inserted below row 1 (105 points tall, fitted to its text, not
set by hand) are saved at the default height, yet the boxes below them move as far as two rows of
row 1's height would take them (280 pixels), which xlrecalc's `edit_note_shapes` does not follow.
On the Mac, Excel's save of this Windows file lays out again boxes the edit does not move (the box
for D3, above both rows deleted), so its boxes are not compared. Excel keeps the record of a row a
shift empties when a note is in it.

`windows/structure_ui.tsv` (job in `windows/structure_ui.job.json`, Excel 16.0.20527): the
`structure_ui` cases on Windows, each reaching its cells by Go To and taking the Home tab's commands
by their key tips. As on the Mac: a cell inside a merge selects the whole merge; inside a table,
Insert Cells inserts a table row whichever the shift and Delete Cells deletes a table row; the
rename box takes 31 characters. Unlike the Mac's, whose rename box refuses a name holding a
character a name cannot hold, Windows' box drops such characters as they are typed (`a:b` becomes
`ab`) and a leading `'` (`'quoted` becomes `quoted`); a trailing `'` and `History` are refused.

`windows/table_columns_left.tsv`: the records of xlrecalc's capture `structure_table_commands`
(Excel for Windows, Insert Table Columns to the Left through the ribbon) for a range inside a table
and one partly outside it, copied for the test of `insert_cells(shift="right")` inside a table; the
base is rebuilt by the test as that capture builds it. Excel for Mac's command inserts whole sheet
columns there instead; xlcraft makes the Windows edit on both platforms.

`windows/notes_accept.tsv` (job in `windows/notes_accept.job.json`, on `windows/notes_base.xlsx`)
and `notes_accept_mac.tsv` (`capture/notes_accept.py mac`, Excel for Mac 16.115, on
`notes_base_mac.xlsx`; bases made by xlcraft): notes added by the object model (`add_note`;
AppleScript's `add comment`) beside a widened column and a taller row, on a merge, over a hidden
column and near the grid's last column and row, and a threaded comment on Windows. Every box, its
anchor, place and size, is where xlcraft places it. A second note on a cell is refused by both
(Windows raises; the Mac's script errors and keeps the first note).

`windows/table_accept.tsv` (job in `windows/table_accept.job.json`, on `windows/table_base.xlsx`)
and `table_accept_mac.tsv` (`capture/table_accept.py mac`, Excel for Mac 16.115, on
`table_base_mac.xlsx`; bases made by xlcraft): tables made by `ListObjects.Add` on Windows and by
Create Table (Command+T, its headers box set) on the Mac. Both name an empty header cell
`Column1` by its place, write a number header as text and a repeated name with a number after it
(`Name2`), each into the cell. Without headers, both move the range's cells down one row, through
the first empty row below them (a value directly below moves too; one further down stays), and
write `Column1`, `Column2` above. The total row (Ctrl+Shift+T on Windows; the list object's
`total` on the Mac, whose Command+Shift+T is AutoSum) writes `Total` in the first column and
`SUBTOTAL(109,Table1[Price])` in the last. Convert to Range (Windows' Table Design tab, the Mac's
`convert to range`) leaves the table style's look in the cells' own formats.

`cf_dv_dialogs_mac.tsv` (`capture/cf_dv_mac.py mac`, Excel for Mac 16.115, each dialog driven
by its controls through System Events; `probe` lists them): the Mac twin of
`windows/cf_dv_dialogs.tsv`. Color scales, data bar, icon set and validation are written as on
Windows, but a 3-Color Scale keeps the 2-Color Scale's ends (orange `FF7128`, yellow `FFEB84`,
light yellow `FFEF9C`), and every rule of the Classic style (top or bottom, above or below
average, unique or duplicate, a formula) comes with a format, the dialog's first, Light Red Fill
with Dark Red Text (`dxf` font `9C0006`, fill `FFC7CE`). The cases whose dialog fields are nested (a whole-number
validation, the Classic rules of cells that contain, whose dialog opens on Specific Text) come from
`capture/cf_dv_mac.py mac-nested`: every rule as on Windows but for that format, every validation as on
Windows.

`sparkline_add_mac.tsv` and `windows/sparkline_add.tsv` (with its job): xlio's capture
`sparkline_add` (Insert > Sparklines, both platforms), copied unchanged; every case of it equals
xlcraft's sparkline group but for its revision id.

`link_accept_mac.tsv` (`capture/cf_dv_mac.py links`, Excel for Mac 16.115, AppleScript's
`make new hyperlink`): the Mac twin of `windows/link_accept.tsv`. Every link to an address is
written as on Windows, the cell in the Hyperlink style. A place in the workbook and an e-mail
address on an empty cell get texts of the Mac's scripting (a default address before the place, a
file URL for the address), which xlcraft does not follow.

`dv_overlap_mac.tsv` (`capture/cf_dv_mac.py overlap`, Excel for Mac 16.115, on the Windows
job's base `windows/dv_overlap_base.xlsx`): the Mac twin of `windows/dv_overlap.tsv`. The Mac asks
nothing: its dialog opens on the selection's rule (or on Any value over two rules). A rule's whole
range takes the new settings in place; part of a rule, or a selection partly validated, is cut from
the rule and the new rule added after the sheet's; OK with a partly validated selection's settings
unchanged extends the rule over it, as Windows' Yes does; over two rules, both are cut.

`windows/link_accept.tsv` (`capture/link_accept.py job`, job in `windows/link_accept.job.json`):
links added by Excel for Windows' object model (`Hyperlinks.Add`) and by a person's keys (Ctrl+K).
Every linked cell takes the Hyperlink cell style. Without a text to display, an empty cell takes
the address as its text (a place in the workbook also as the link's `display`), and a cell with a
value keeps it, the object model writing the address as `display` and the keys nothing; with one,
the cell takes the text and the link has no `display`.

`windows/dv_overlap.tsv` (`capture/cf_dv_dialogs.py overlap-job`, job in
`windows/dv_overlap.job.json`): validation added by Excel for Windows' Data Validation dialog over
cells already validated (whole numbers on A1:A6, a list on C1:C6). A rule's whole range takes the
new settings in its place; part of it is cut from the rule (`A1 A4:A6`) and the new rule is added
after the sheet's; a selection partly validated asks first: No cuts the validated part and adds the
new rule over the selection, Yes extends the old rule over it (`A1:A4 A5:A8`); a selection over
two rules asks to erase them, and OK cuts both. In that last case the new rule typed after it was
not saved, in two runs (the keys do not reach the dialog after the question); the Mac twin shows
the new rule added after the cut.

`windows/picture_dialog.tsv` (`capture/picture_dialog.py windows-job`, job in
`windows/picture_dialog.job.json`): the same pictures, and WMFs of other units an inch, sizes and
window extents and one without the placeable header, by Excel for Windows' Insert > Pictures >
Place over Cells > This Device. Windows follows the picture's resolution as stored (the JPEG's
EXIF resolution first, a PNG's `pHYs` unrounded), 96 dpi when it has none, to the nearest EMU,
the resolution held in single precision (40 pixels at 2835 pixels a meter are 507936 EMUs); an
EMF by the Mac's frame rule, in pixels at 96 an inch. Above 220 dpi it marks the picture for print
and stored a JPEG or TIFF resampled (a PNG kept its bytes); at 220 dpi it marks nothing, where the
Mac does (the Mac shows a picture at whole points, cut: the captured pictures of 220 dpi come to
more than 220.5 ppi there): both follow the rule under "Known deviations". A WMF's size
follows its inches (its units an inch and window extent aside) but is not the inches exactly
(40 units at 96 an inch are 382385 by 189470 EMUs). `windows/wmf_sweep.tsv`
(`capture/picture_dialog.py wmf-job`, job in `windows/wmf_sweep.job.json`) sweeps the width and
the height: a WMF is counted in whole units of a device of about 110.1 to 110.25 dots an inch
across and 110.5 to 111 down, then shown at 110 and 111, and one 16 units or fewer on a side is
scaled by 96/110 and 96/111 unrounded. The device is the screen's reported physical size, so the
size depends on the machine's display; xlcraft sizes a WMF on Windows by its own inches instead
(a known deviation, below).

`windows/cf_dv_dialogs.tsv` (`capture/cf_dv_dialogs.py job`, three jobs: every case in
`windows/cf_dv_dialogs.job.json`, the validation cases in `cf_dv_dialogs_2.job.json`, and date,
text length and custom in `cf_dv_dialogs_3.job.json`; each case recorded from the first of these
jobs that saved it): a person's keys, by the job format's `press_keys`, through Excel for Windows' New
Formatting Rule and Data Validation dialogs, choosing each kind of rule and typing only the values
it needs, so every other setting is the dialog's default. A 2-Color Scale is orange `FF7128` to
light yellow `FFEF9C`; a 3-Color Scale red `F8696B`, yellow `FFEB84` at the 50th percentile, green
`63BE7B`; a data bar `638EC6` with an Excel 2010 twin, solid and without a border, from automatic
lowest to highest; an icon set three traffic lights at 0, 33 and 67 percent; a rule with no format
has no `dxfId`. A validation allows blanks and shows its input and error messages, its operator
`between` left out, a time bound written to 15 significant digits.
`windows/cf_formulas.tsv` (`capture/cf_dv_dialogs.py om-job`, job in
`windows/cf_formulas.job.json`): the formula Excel writes for each date period, text operator and
blank or error rule, by the object model, each on its own range (its rules carry
`stopIfTrue="1"`, the object model's default, which xlcraft does not take).

`picture_dialog_mac.tsv` (`capture/picture_dialog.py mac`, Excel for Mac 16.115, on
`new_workbook_mac.xlsx`; inputs in `capture/pictures/`): one picture 40 by 20 pixels in each form,
inserted through Insert > Picture > Place over Cells > Picture from File... at its own cell. The
size follows the file's resolution (a PNG's `pHYs`, a JPEG's JFIF density, a TIFF's resolution),
a JPEG's EXIF resolution over its JFIF density, a density without units and a Photoshop
resolution block not read; 144 dpi when it has none (PNG without `pHYs`, GIF), floored to whole points: 40 pixels at 150 dpi
are 19 points, not 19.2. An EMF is one point per device pixel of its frame (the frame's
hundredths of a millimeter through the header's device size in pixels and millimeters), floored,
plus one: 40.13 pixels give 41 points, exactly 512 give 513. A placeable WMF is its units through
its units an inch. Every picture is a `twoCellAnchor` with `editAs="oneCell"` from the cell's
top-left, named `Picture N` with N one less than its id, with no description. A picture of 220 dpi
or more (shown at 220.5 ppi or more at its whole points) gets `cstate="print"` on its blip; a
JPEG or TIFF above 220 dpi is stored re-encoded at
220 dpi (40 by 20 pixels at 300 dpi became 28 by 12), a PNG keeps its bytes.

`structure_controls.tsv` and `structure_controls_base.xlsx` (Excel for Mac 16.115), and the same
under `windows/` with the job in `windows/structure_controls.job.json`: xlrecalc's capture
`structure_controls`, copied unchanged and read by `capture/structure_controls.py`. On a sheet with
an embedded workbook (an OLE object) and two form controls (a check box and a list box listing
another sheet's cells), rows and columns are inserted and deleted, cells shifted, and the list's
sheet renamed and deleted. Every object's and control's anchor, its shape in the legacy drawing,
the drawing Excel adds for the controls and the controls' links are where xlcraft puts them, on
both platforms.

`windows/structure_objects.tsv` (job in `windows/structure_objects.job.json`) and
`structure_objects_mac.tsv` (`capture/structure_objects.py mac`, Excel for Mac 16.115), on
`structure_objects_base.xlsx` (built with openpyxl; each platform's unedited save committed as
`windows/structure_objects_excel.xlsx` and `structure_objects_excel_mac.xlsx`): rows and columns
inserted and deleted, cells shifted, a sheet renamed or deleted, on a sheet with two charts (one
moving and sizing with its cells, one moving only), a chart on another sheet reading it, an auto
filter, page breaks, sparklines, an ignored error, a protected range, a scenario and a watched
cell. Both platforms move every one of them as xlcraft moves them, but for two: the charts' lost
references, which Excel writes in its form for a chart it has drawn (the base opens on `S`), where
xlcraft writes the form of one it has not (`chart_undrawn`), and the order of an ignored error's
ranges after a shift. Both drop the sort
condition openpyxl writes in the auto filter on their first save, so a sort is not exercised here.

`windows/chart_caches.tsv` (job in `windows/chart_caches.job.json`, its stale half in
`windows/chart_stale.job.json`) and `chart_caches_mac.tsv` (`capture/chart_caches.py`, on
`chart_caches_base.xlsx`, built with openpyxl, which writes charts without caches; the stale halves
on `windows/chart_stale_base.xlsx` and `chart_stale_base_mac.xlsx`, each platform's own save with two
caches set to values their cells do not hold): what Excel writes into a chart's caches, the
platforms alike. A value cache's `formatCode` is a cell's number format (dates escaped,
`yyyy\-mm\-dd`); a point whose cell has another format carries its own `formatCode`; `ptCount` is
the cells' count. A blank cell writes no point, whatever `dispBlanksAs` says; `#N/A` is written as
`#N/A`, `#DIV/0!` and a text as `0`, a logical as `1` or `0`. Two columns of labels become a
`multiLvlStrRef`, the inner level first, an outer label only at its group's first point. A text among
a scatter chart's x values turns them into a `strRef`. With `plotVisOnly` on, a hidden or filtered
row's point leaves both caches and the points after it are numbered on (`ptCount` 7 of 8); with it
off, the caches keep every point. An edit rewrites the caches of the series that read its cells, and
no other's; every chart part's bytes change at every save all the same, as each series' `c16:uniqueId`
is new. A save without edits, a full recalculation and an edit of an unrelated cell each rewrite stale
caches from the cells.

`windows/chart_shapes.tsv` (job in `windows/chart_shapes.job.json`) and `chart_shapes_mac.tsv`
(`capture/chart_shapes.py`, on `chart_shapes_base.xlsx`, built with openpyxl; each platform's
unedited save committed as `windows/chart_shapes_excel.xlsx` and `chart_shapes_excel_mac.xlsx`):
what Excel writes into the caches of references of rarer shapes, the platforms alike row for row. A
series over cells of mixed number formats takes the second cell's format as its `formatCode`, the
most common and the first cell's notwithstanding, each other cell's point carrying its own. A name
read from three cells is one point, the cells' texts joined by a space (`a b c`; `x 5` for a text, a
number and a blank). Categories over rows and columns at once become a `multiLvlStrRef`, a level for
each line along the shorter side, the innermost (last) first, the points along the longer side
(three columns by five rows, five by three, and two rows of labels with a series along a row). An
edit of a cell of each rewrites its cache in the same forms.

`windows/chart_cache_formats.tsv` (job in `windows/chart_cache_formats.job.json`) and
`chart_cache_formats_mac.tsv` (`capture/chart_cache_formats.py`, on `chart_cache_formats_base.xlsx`,
built with openpyxl; each platform's unedited save committed as
`windows/chart_cache_formats_excel.xlsx` and `chart_cache_formats_excel_mac.xlsx`): what blank cells and
texts give a cache, the platforms alike but for the short date's spelling. The second cell gives the
series its `formatCode` though it is blank, by its own format, its column's, or `General`; a values
cache counts the blanks it ends in (`ptCount` 6 for three values and three blanks). A text cache holds a
text as its format shows it: ` padded ` under `_(@_)`, `<marked>` under `"<"@">"`. One its format
hides (`;;;`) writes no point, in labels and in a name, and labels end before it as before a blank. The
built-in date with a time (format 22) is written with the system's short date, as format 14 is.

`windows/chart_structure.tsv` (job in `windows/chart_structure.job.json`) and `chart_structure_mac.tsv`
(`capture/chart_structure.py`, on `chart_structure_base.xlsx`, built with openpyxl; each
platform's unedited save, case `none`, committed as `windows/chart_structure_excel.xlsx` and
`chart_structure_excel_mac.xlsx`, the base xlcraft's edits are compared on): series, titles
read from cells, a multi-level category and a two-area values reference, in charts on the edited
sheet, on another sheet and on a chart sheet, through rows and columns inserted and deleted, a sheet
renamed and deleted, a cut and a sort, the platforms alike. References move as cells' formulas do,
each area of a two-area reference on its own; deleting every row of a series gives `S!#REF!`
(`(S!#REF!,S!#REF!)` for two areas), deleting its column the same; deleting the sheet gives `#REF!`
without a sheet's name. A lost values reference's cache becomes one point, `1`; a lost series name's
cache the text `#REF!`; lost categories become a `multiLvlStrRef` with no cache, even of one level;
and the series and the chart gain `c15` extensions holding the lost references (`filteredSeriesTitle`,
`filteredCategoryTitle`, `formulaRef`).

`windows/chart_undrawn.tsv` (job in `windows/chart_undrawn.job.json`) and `chart_undrawn_mac.tsv`
(`capture/chart_undrawn.py`, Excel for Mac 16.115;
on `chart_undrawn_base.xlsx`: `chart_structure`'s base with an empty first sheet `Blank`, the one it
opens on, so that Excel draws none of the charts; the unedited save committed as
`windows/chart_undrawn_excel.xlsx` and `chart_undrawn_excel_mac.xlsx`): every row of the series deleted, one of a reference's two areas,
a series' column, the categories' column, the sheet the charts read, and another sheet. In a chart
Excel has not drawn, a reference the edit loses keeps its text (`S!#REF!`, `(S!#REF!,S!$B$4:$B$7)`,
`#REF!` for a deleted sheet); lost categories become a `multiLvlStrRef` without a cache, whatever kind
they were; any other lost reference to one area of a sheet loses its cache, and one with no sheet or
of several areas gets a cache of one point (`1` for values, under `General` whatever format the
cache had; `#REF!` for a name). `windows/chart_undrawn_formatted.tsv` (job in
`windows/chart_undrawn_formatted.job.json`; `chart_undrawn job-formatted`; on the Mac
`chart_undrawn_formatted_mac.tsv`, `mac-formatted`; on
`chart_undrawn_formatted_base.xlsx`, the same base with the numbers of B and D shown as `0.0%`, its
unedited saves committed as `windows/chart_undrawn_formatted_excel.xlsx` and
`chart_undrawn_formatted_excel_mac.xlsx`) shows that `General`, in both forms and on both
platforms: the
two areas of B lost, and the sheet that `Other`'s and the chart sheet's charts read deleted. No `c15` extension is written. Excel for Windows writes this form for every chart
here; Excel for Mac for the charts on `Other` and the chart sheet, and its drawn form (below) for
the charts on `S`, though nothing showed them. `chart_undrawn_rule_mac.tsv` (`capture/chart_undrawn.py
mac-rule`, Excel for Mac 16.115, the same base) shows that this follows neither the sheet the edit
is made on nor how the edit reaches the cells: `S`'s charts take the drawn form when cells are
deleted with a shift (`cells_up`, no chart moved), reading a cell of `Other` before deleting `S`'s
rows leaves `Other`'s chart in the undrawn form (`touch_other`), and deleting `Other`'s rows gives
its own chart the undrawn form (`rows_other`), the active sheet `Blank` throughout. These are the
forms xlcraft writes for every chart, on both platforms;
`chart_structure` shows the other form, which Excel writes for a chart it has drawn (on the sheet
shown when the workbook opened, or shown later): a lost reference's values one point `1`, its name
`#REF!`, categories moved into `c15:filteredCategoryTitle`, and a series' name into
`filteredSeriesTitle` when nothing of the series is left. A chart that loses references also has some
formatting rewritten by Excel in both forms (a legend's `overlay`, a line chart's `marker`), which
xlcraft keeps as stored.

`windows/pivot_chart_refresh.tsv` (job in `windows/pivot_chart_refresh.job.json`) and
`pivot_chart_refresh_mac.tsv` (`capture/pivot_chart_refresh.py`, on `pivot_chart_refresh_base.xlsx`,
built with xlcraft, its two pivot charts written in as parts by `pivot_whole`'s writer; each
platform's unedited save committed as `windows/pivot_chart_refresh_excel.xlsx` and
`pivot_chart_refresh_excel_mac.xlsx`): a pivot chart's references and caches after its table is
refreshed over a source that gains a region, loses one, and renames one, the platforms alike but for
the file name `pivotSource` gives. The chart's references span the table's item rows and its grand
total row (`P!$A$4:$A$8` for four items), growing and shrinking with the table; its caches hold the
items alone (`ptCount` 4), in the table's order (a new item last); the series' name, read from the
value field's header, is cached as `Total`. The chart on the table's sheet and the one on another
sheet are written alike.

`capture/chart_open.py` (on `chart_open_base.xlsx`, `chart_data_rule`'s base with nine charts
`Sheet.add_chart` inserts): the charts xlcraft writes, opened by Excel and saved, on both platforms,
on Windows with repairs refused (`windows/chart_open.tsv`, `chart_open_mac.tsv`). Excel opens the
workbook without a repair and saves every chart's series, names and caches as written, but for a title's reference,
which it stores absolute, as `add_chart` writes it: the committed base, the file Excel opened, holds
`Data!A1`, and Excel's copy `Data!$A$1`. Excel for Mac's save writes its own short
date (`m/d/yy`) into the date caches of the base, written for Windows.

`capture/chart_change.py` (on `chart_change_base.xlsx`, eight charts `Sheet.add_chart` inserts): what
Excel writes when a chart with formatting of its own is changed. Excel for Mac gives the charts
formatting and saves them (`chart_change_excel_mac.xlsx`, scrubbed); then each of 68 cases opens that
file and makes one change to one chart through AppleScript's object model (`chart_change_mac.tsv`:
the changed chart's part, whole; Excel refused one statement, `series_added`'s). A save
without a change rewrites nothing but each series' `uniqueId`, and no change touches another
chart. A setting changes its own element: a bound or a unit goes in or, made automatic, out; a
stacked chart gets an overlap of 100 and keeps its gap width; an axis reversed moves the axis
crossing it to the other side. A series keeps its own formatting where its new values share cells of
one row or column with the old, and loses it where they do not (`series_other_cells`, `data_rows`,
`series_values`). One series' categories become every series'. Labels end at the last that is not
blank, values do not (`series_longer`). A text typed over a title Excel made, or one read from a cell,
takes the place of its text properties. An element added to these charts, which have no style
part, is written without a look of its own (`grid_minor_on`, `legend_added`, `title_added`). On
Windows (`windows/chart_change.tsv`, on the same file), Add Chart Element's menus write added
titles, legends, gridlines and labels without a look too, and an axis changed by the object
model is written as on the Mac. Labels removed by the menu leave no `dLbls` in the series; the Mac's
object model leaves them marked deleted. Chart Design > Select Data (`windows/chart_change_data.tsv`, the
series, the categories or the whole range given by its access keys) writes fourteen of these changes
as the Mac's object model does, part for part.

`capture/chart_combo.py` (on `chart_combo_base.xlsx`): changes to a combination whose line is on a
secondary axis, by the object model on both platforms (`windows/chart_combo.tsv`,
`chart_combo_mac.tsv`), written alike. Each setting of the secondary value axis writes what it writes on
a primary one, on that axis alone; reversed, it moves the secondary category axis to the other side.
Excel's save also writes the secondary category axis's `crosses`, which the form it inserts lacks.

`capture/chart_combo_fitted.py` (on `chart_combo_fitted_base.xlsx`): trendlines and error bars given to
the series of a combination whose line is on the primary axes, and of one on a secondary axis
(`windows/chart_combo_fitted.tsv`, by Add Chart Element's menus; `chart_combo_fitted_mac.tsv`, by the
object model), written alike: each series' as a chart of its kind alone has them, a line's error bars
with a direction (`y`) and a column's without. On Windows also in the combinations Insert > Combo makes
(`inserted_`), which have a style part: there the trendline is dotted in its series' color and the error
bars are gray, as in a plain chart Insert > Chart makes.

`capture/chart_defaults.py` (made by the script from the two bases of `chart_writers`): what Excel takes
a flag for where a chart part leaves its element out, read from Excel's save
(`windows/chart_defaults.tsv`, `chart_defaults_mac.tsv`). Every such flag (an axis's `delete`, `varyColors`,
`smooth`, `roundedCorners`, a title's `overlay`, `noMultiLvlLbl`, `invertIfNegative`) is off in a workbook
Excel takes for Excel 2007's, and on in any other, whoever wrote the chart part (`other_charts`). It is
Excel 2007's where the workbook part's `fileVersion` has `lastEdited` 4, or where `docProps/app.xml` names
Microsoft Excel with a version up to 12 (12.0000 and 3.1 recorded; 14 and 16, another program's name, or no
version are not). Both platforms alike, but for the pie chart without a title in XlsxWriter's file
(`untitled`), which Excel for Windows gives its automatic title and Excel for Mac does not.

`capture/chart_copy.py` (on `chart_copy_base.xlsx`): charts copied with their sheet, and copied or cut
with a block of cells, on both platforms (`windows/chart_copy.tsv`, `chart_copy_mac.tsv`), written
alike. A copied chart's part is the original's but for its series' `uniqueId`s. In a sheet's copy,
references to the copied sheet name the copy, and the charts keep their names and ids. A block takes a
chart along where it holds all of it, not its corner alone (how much it must hold: xlio's
`chart_copy_edges`, below); the copy keeps the chart's name and its
references, its data copied with it or not, and takes the next id. A block cut takes the chart's
place along, to another sheet too, and every chart's references follow the data.

`capture/chart_writers.py` (on `chart_openpyxl_base.xlsx` and `chart_xlsxwriter_base.xlsx`, which openpyxl
3.1.5 and XlsxWriter 3.3.5 write by the script's `base`): every chart operation xlcraft has, on charts another
program wrote, opened by Excel (on Windows with repairs refused) and saved (`windows/chart_writers.tsv`,
`chart_writers_mac.tsv`): Excel opens every file. `tests/test_chart_writers.py` makes each, and makes it
again on openpyxl's file respelled with Excel's prefixes, which must give the same elements.

`capture/drawing_cut.py` (on `drawing_cut_base.xlsx`, its drawing part written by the script): the
drawings a block of cells cut within its sheet takes along, on both platforms
(`windows/drawing_cut.tsv`, `drawing_cut_mac.tsv`), alike but for the widths of columns. Pictures, shapes, a text box, a group and a chart
follow one rule: one goes where the block reaches to within one cell of each of its edges, and
stays where it does not, or where it is fixed to the sheet. Its place among the others stays. Over
rows and columns of other sizes, one that sizes with its cells covers as many of them, and a picture
as Excel inserts it keeps its size, its far corner worked out anew. Excel writes a group's own
position at every save; xlcraft leaves it as stored, the anchor placing it.

`capture/chart_data_rule.py` (on `chart_data_rule_base.xlsx`, built with xlcraft): Insert > Chart's
data rule, ranges of thirteen shapes and contents each given to Insert > Chart as a column chart and as
a scatter chart, by the ribbon's key tips on Windows and the Insert menu on the Mac
(`windows/chart_data_rule.tsv`, `chart_data_rule_mac.tsv`; the series alike on both platforms but for the
short date's format, below). The
series of these ranges follow the rule below. Number headers beside a text top-left cell are read as data,
the categories then starting in the first row.
Each chart has an automatic title, and a legend at the bottom where it has two series or more.
Dates as categories are a number reference, their cache's format the cells': the built-in short date
as `m/d/yyyy` on Windows and `m/d/yy` on the Mac.
The same ranges given as a bar, a line and a pie chart (`windows/chart_data_rule_more.tsv`,
`chart_data_rule_more_mac.tsv`) take the column chart's series every time, a pie's every series
written; a pie chart has its legend at the bottom with one series too, its legend listing the points.

`capture/chart_kinds_insert.py` (on `chart_kinds_insert_base.xlsx`, `chart_data_rule`'s base with four blocks
of a stock chart's prices below it, built with xlcraft): Insert > Chart's area chart, doughnut and radar chart
over the thirteen ranges of `chart_data_rule`, and its high-low-close stock chart over four ranges of three
prices (by date with a header row, by a day's name, without a header row, along the rows), each the first of
its gallery, by the ribbon's key tips on Windows (`windows/chart_kinds_insert.tsv`, all 43 saved) and the
Insert menu on the Mac (`chart_kinds_insert_mac.tsv`, all 43 saved; its menu has no doughnut, so the Pie
item's chart is given the type, which leaves a hole of 50). Each chart part is recorded whole, and the two
platforms' parts are alike but for the doughnut's hole and the short date's format. The series follow the
column chart's rule on every range, a doughnut keeping every series as a ring, each ring colored by point
(`accent1` to `accent6`, then each with the next variation), its legend at the bottom with one series too, its
hole 75. A radar chart's legend is at the top where it has two series or more; an area chart's and a stock
chart's at the bottom. A stock chart's lines are 3 points wide here on both platforms (`38100`; 2.25 in xlio's
`chart_kinds`, by the same builds): Excel takes a stock or scatter chart's hidden series lines' width from the
workbook's theme version (`defaultThemeVersion`), 202300 in this base, 124226 in xlio's (xlio's capture
`chart_theme_version`, both platforms). Every category axis is Excel's of its categories: a date axis
(`dateAx`, the cells' own format) for dates, a text axis for a stock chart of text labels, and no number
format where the range has no text labels; so is a column, bar or line chart's over dates (xlio's capture
`chart_insert_axis`), and a column chart's over numbers alone (`chart_insert_more`). Excel for Mac's doughnut
of several named series has no title: the Pie item's chart loses it when given the type (its pie of two series
has one, in xlio's capture `chart_insert_axis`).

`capture/chart_kinds_open.py` (on `chart_kinds_open_base.xlsx`, `chart_kinds_insert`'s base with ten charts
xlcraft makes: two of each of the four kinds, a pie without a legend, and a radar chart on a chart sheet):
Excel for Windows opens it with repairs refused and saves a copy (`windows/chart_kinds_open.tsv`), Excel for
Mac opens and saves it (`chart_kinds_open_mac.tsv`); every chart part's series, names and caches come back
as written, on both.

`capture/chart_axis_more.py` (on `chart_kinds_insert_base.xlsx`): a radar chart inserted as `chart_kinds_insert`
inserts it, then its category axis, value axis or both deleted; and a column, line, area and stock chart
over dates, then their date axis given the number format `d-mmm` (`windows/chart_axis_more.tsv`,
`chart_axis_more_mac.tsv`, seven cases each, all saved; each chart part whole). On Windows the value axis
goes by Add Chart Element > Axes > Primary Vertical; that menu offers nothing else for a radar chart, so
the category axis is selected as Category Labels in Format > Chart Elements and deleted by the Delete key.
The format is `TickLabels.NumberFormat` (the job format's `chart_axis`), which the Format Axis pane's
Number section sets; on the Mac both through AppleScript. Both platforms write the same parts: a deleted
category axis without its line and text properties, a deleted value axis without its text properties,
and the format stored as Excel spells it, `d\-mmm`, not linked to its source.

`capture/chart_label_blanks.py` (on `chart_label_blanks_base.xlsx`, `chart_label_blanks_more_base.xlsx` and
`chart_label_blanks_corners_base.xlsx`, built with xlcraft): the same rule where labels or names are blank,
empty texts, numbers, dates, logicals or errors, in two columns or rows, or beside a blank corner, 118 ranges
each inserted as a column and as a scatter chart, by the same routes (`windows/chart_label_blanks.tsv`,
`chart_label_blanks_mac.tsv`, and with `_more` and `_corners`; every inserted chart's series alike on both
platforms). Which cells Excel reads:

- *The top-left cell filled:* the labels' columns reach to the last text or date of the range's **last row**,
  the names' rows to the last text or date of its **last column**; a row and a column are left for the values.
  So a blank in the first or a middle label, or in any name but the last, changes nothing; a blank, a number, a
  logical or an error as the last label makes the first column a series, and as the last name leaves the
  series without names. A formula's empty text is a text. Two columns of labels are read as two levels where
  the last row holds the inner label, its outer one blank or not.
- *The top-left cell blank:* the labels' columns are the cells blank along the first row, the names' rows those
  blank across these columns, each one where every cell is blank, whatever the other cells hold.
- *The direction:* down the columns where more rows than columns are left for the values, else along the rows; a
  blank corner's names' rows count up to its width.
- *A scatter chart* takes one line more as its x values where the top-left cell is filled and the first cell of
  the labels' column (the names' row, for series along rows) is blank, a number, a logical or an error.
- *Caches:* a name read from several cells has a point a cell; labels, x values too, end at the last that shows a
  text.

Each of the three suites also gives a chart on a sheet `Held` another range: in its `_held` base a chart whose
series run down columns, and in the second and third suites' `_held_rows` bases one whose series run along
rows. By Select Data on Windows the series keep the chart's direction, whatever the range's shape. The Mac's
object model (`set source data`) does too, but for a range with a blank top-left cell, which takes the
range's: xlcraft follows Select Data on both platforms.

`capture/chart_sheets.py` (on `chart_sheets_base.xlsx` and `chart_sheets_only_base.xlsx`, built with xlcraft):
a chart sheet renamed and deleted as a person does it (Home > Format > Rename Sheet, Home > Delete > Delete
Sheet; on the Mac Format > Sheet > Rename, Edit > Sheet > Delete Sheet, and the object model), and the
worksheets chart sheets read renamed and deleted by the object model (`windows/chart_sheets.tsv`,
`chart_sheets_mac.tsv`). A renamed chart sheet changes its name alone. A deleted one goes with its drawing and
chart; names local to a later sheet follow it, and the next sheet becomes active, or the one before the last.
The only worksheet can be deleted where a chart sheet is left. The charts reading a deleted sheet lose their
references as any chart does (`chart_structure`), but a lost category reference to texts stays a `strRef`
here, without a cache, where `chart_undrawn`'s becomes a `multiLvlStrRef`, the form xlcraft writes.

`capture/pivot_chart_shapes.py` (on `pivot_chart_shapes_base.xlsx`, built with xlcraft, its three
pivot charts written in as parts): pivot charts of a table with a column field, of a table of two
values and of a table without its grand total row, after a refresh that gives each table a row
more (`windows/pivot_chart_shapes.tsv`, `pivot_chart_shapes_mac.tsv`), the platforms alike but for
the file name `pivotSource` gives. Excel writes each chart from its table: a series per column item
of a column field, its name over the column labels' header and the item (`'C'!$B$3:$B$4`) cached
as the item; a series per value of a table of two values, its name the value's header cached as
its text; references over the item rows and the grand total row where there is one, over the item
rows alone where there is none (that series' name cached as `Total`); caches of the items, a blank
cell no point. Excel quotes the sheet names `C` and `P1` in these references, and not `V` or `N`.

`capture/pivot_slicer_sheet.py` (on `pivot_slicer_sheet_base.xlsx`, the data alone, built with
xlcraft; Excel builds the tables and the slicer by the job format's operations): a sheet deleted
through the ribbon (Windows) and the Edit menu (the Mac, on the workbooks Excel for Windows built)
whose slicer, with items chosen, also filters a pivot table on another sheet
(`windows/pivot_slicer_sheet.tsv`, `pivot_slicer_sheet_mac.tsv`, the platforms alike; the Mac's
menu route deletes the sheet without the stop the object model met). The sheet goes with its table,
its slicer and the slicer's
cache; the other sheet's table, on the same pivot cache, stays: with a slicer on its rows' field
it keeps hidden the items the slicer hid; with one on a field on no axis it shows every record
again, its field keeping the items marked hidden. The pivot cache stays.

`windows/pivot_whole.tsv` (job in `windows/pivot_whole.job.json`) and `pivot_whole_mac.tsv`
(`capture/pivot_whole.py`, on `pivot_whole_base.xlsx`, built with xlcraft, its two pivot charts
written in as parts): a pivot table taken whole by deleting its rows or its columns, by Clear All and
by a paste of values over it, the platforms alike but for the file name a pivot chart's
`pivotSource` gives (the name the copy is saved under). The four give the same parts: the table and
its cache go (a cache another table uses stays), a slicer or timeline of the table stays, connected
to no table or to the others it filtered, a `GETPIVOTDATA` reading it becomes `#REF!`, and a pivot
chart stays as a chart without `pivotSource`: on the table's sheet its categories become a
`multiLvlStrRef` over the table's former item rows; on another sheet, its data became literals
(`numLit`). Deleting the table's sheet takes the sheet's slicer and its cache too. Deleting the sheet
`P1`, which holds a table whose slicer also filters a table on `P2` and a timeline, stopped Excel on
both platforms (Windows: `Worksheet.Delete` raised `0xE0000002`, then Excel was gone; the Mac: the
connection to Excel was lost): recorded as `not saved`.

`copy_script_mac.tsv` and `copy_keys_mac.tsv` (`capture/copy_accept.py mac script` and
`mac keys`, Excel for Mac 16.115, on `copy_base_mac.xlsx`): ranges copied and cut, and sheets
copied, by the object model (`copy range ... destination`; a cut by `cut range` then
`paste worksheet ... destination`; `copy worksheet`) and by a person's keys (Command+C or
Command+X, then Command+V), on the base with formatted merges and with the cases whose source
covers part of a merge.
Both routes give the same results but where a cell of a merge is selected: selecting it by hand
selects the whole merge. As a destination, the keys paste over the merge (unmerging it), where the
object model pastes at the cell, or refuses a copy there; as a source (its first cell, a cell it
covers, half of it cut), the keys copy or cut the whole merge, pasted as a merge, where the object
model copies the cell alone or refuses the cut. The keys route does the same on Windows, cell for
cell, the Normal font and a row's descent aside. Whole rows copied carry their height and whole
columns their width; a copy onto part of a legacy array or past the grid, and a cut of part of an
array, change nothing; a copy into a destination that is not a multiple of the source is pasted
at its first cell. A sheet copied is named `Data (2)`, made active, and keeps its sheet-level
names. A whole row cut onto another moves with its references; one holding part of a legacy
array (row 3, through `K1:K3`) is left unchanged, without an error, on both routes.

`copy_dialog_mac.txt` (`capture/copy_accept.py mac-dialog`, Excel for Mac 16.115): Edit > Sheet >
Move or Copy Sheet... with `Other` active and only Create a copy ticked puts the copy, `Other
(2)`, first among the sheets: before the first sheet the dialog lists.

`windows/copy_script.tsv` and `windows/copy_keys.tsv` (job in `windows/copy.job.json`, on
`windows/copy_base.xlsx`, which that manifest names by its earlier name `copy_base2.xlsx`: put it in
the job's `files/` under that name to run it again; Excel 16.0.20527): the same cases on Windows, by the object model
(`Range.Copy` and `Range.Cut` with a destination, `Worksheet.Copy`) and by keys (Ctrl+C or Ctrl+X,
Go To, Ctrl+V). They agree with the Mac's keys: a destination not a multiple of the block takes it
once at its top-left, by both routes; a cell inside a merge selects the whole merge by keys, where
the object model refuses the copy ("We can't do that to a merged cell"). Windows refuses, with a
message, what the Mac leaves unchanged: a copy onto part of an array or past the grid, and a cut
of part of an array, the whole row 3 included. `windows/copy_dialog.txt` (job in
`windows/copy_dialog.job.json`): Home > Format > Move or Copy Sheet... (Alt, H, O, M) with `Other`
made active by Ctrl+PageDown and only Create a copy ticked puts `Other (2)` first, as on the Mac.
The cases with a source covering part of a merge (both platforms, object model): a copy of the
merge's first cell alone pastes its value alone, unmerged; a copy of a cell the merge covers
pastes nothing; a cut of half the merge is refused ("We can't do that to a merged cell" on
Windows, an error on the Mac).

`structure_ui_mac.tsv` (`capture/structure_ui.py mac`, Excel for Mac 16.115, on the
`structure_accept` and `structure_more` bases): the same edits made as a person makes them,
through Insert > Rows, Columns or Cells..., Edit > Delete... (with Excel's shift dialog for cells),
Format > Sheet > Rename and Edit > Sheet > Delete Sheet, alerts on. They give the records the
object model gives, refusals included, but where the person's selection differs from the range
named: a cell inside a merge selects the whole merge, so cells shifted there move or delete the
whole merge where the object model cuts it; inside a table, Insert > Cells inserts a table row
(no dialog; the table grows) where the object model refuses; and the rename box takes 31
characters, so a 32nd typed is dropped and the sheet takes the first 31, where the object model
refuses the name. A sheet must be selected to act on it, so it is active afterwards.
Inside a table the menus offer no shift: Insert > Cells... inserts a table row and Edit >
Delete... deletes one, whatever the cells chosen. The object model deletes the table's row for
cells shifted up and its column for cells shifted left, inserts a table row for cells across the
table's width, and refuses a narrower insertion; both routes refuse cells partly inside a table.

### Pivot tables, slicers and edits over them

Captures made by this package's scripts, both platforms where a Mac recording is named.

| capture | script | what it holds |
|---|---|---|
| `windows/pivot_field_formats.tsv`, `pivot_field_formats.job.json` | `capture/pivot_field_formats.py` | A pivot table built through the object model (the sum of Amount; Units on the rows, the columns, a report filter or no axis; or Region, a text field, on the rows or the columns), then a field's number format set (`PivotField.NumberFormat`: Units, Amount, the data field's source, or Region): Excel gives a numeric field its format wherever it is (`numFmtId` on its `pivotField`) and refuses one on a text field ("Unable to set the NumberFormat property"). Windows only: Excel for Mac's AppleScript makes no pivot table |
| `windows/pivot_show_as_formats.tsv`, `pivot_show_as_formats.xlsx`, `pivot_show_as_formats.job.json`; `pivot_show_as_formats_mac.tsv` | `capture/pivot_show_as_formats.py` | A pivot table built through the object model per Show Values As form (`PivotField.Calculation`; 18 tables of one workbook, its Amount column `#,##0`), each data field's number format and its cells', then each refreshed on the Mac: every form that gives a percentage (nine) takes `0.00%` (10), over the source column's own format and one given before it; a difference, a running total, a rank and the index keep the field's; a format given after the form stays. A refresh on the Mac keeps each. |
| `windows/pivot_group_build.tsv`, `windows/pivot_group_build/`, `pivot_group_build.job.json`; `pivot_group_build_mac.tsv` | `capture/pivot_group_build.py` | A pivot table just built, its items grouped (Group Selection; 21 cases: by hand, two groups in turn, items apart, the blank, groups renamed, on the columns, numbers and dates; by months, by months, quarters and years, by 7 days, by quarters between bounds, on the columns, under another field; numbers by 10 and by 25 from 0 to 60). By hand: a field added (`Item2`) before its base on the same axis, its groups the values left alone in the cache's order, then `Group1`, `Group2` in the order made, each group's item where its first item was in the base's order, the base's own items unmoved; a renamed group keeps its text and takes a caption (`n`). One item selected alone makes no group, with no message (by the shortcut and by Data > Group; on the Mac the object model's `group` is an error, "Parameter error"); every item selected makes one. By periods: a field added for each (`Months (Date)`, `Quarters (Date)`, `Years (Date)`, finest first in the cache, coarsest first on the axis), the date itself off the axis. Numbers: grouped in place. The columns are fitted anew: a label with an expand or collapse button (every field's but the innermost) takes 13 pixels more on Windows, 12 points on the Mac. The platforms agree but for the short date in the groups' texts (`<11/20/2023`, on the Mac `<11/20/23`) |
| `windows/pivot_share_cache.tsv`, `pivot_share_cache.job.json`; `pivot_share_cache_mac.tsv` | `capture/pivot_share_cache.py` | Two pivot tables made over one source through Insert > PivotTable by a person's keys (8 cases, 7 on the Mac): over the same range or table Excel puts the second on the first's cache without asking, its groups included; over another range, or by the object model, on one of its own. After a value of the source changed in between, the cache shared holds the new value on Windows and the old one on the Mac |
| `windows/pivot_auto_refresh.tsv`, `pivot_auto_refresh.job.json`; `pivot_auto_refresh_mac.tsv` | `capture/pivot_auto_refresh.py` | A pivot table's source changed, in Excel and by xlcraft before Excel opens the file, with Auto Refresh on and off (11 cases, 10 on the Mac). With it on, Excel for Windows refreshes when a cell of the source is typed into, not on opening; with it on and the cache's mark `dataSourceClean` off or absent, as another program's edit may leave it, at the next edit of any cell, off the source too (`outside_on_unclean`, `outside_on_unmarked`); Excel for Mac never by itself: the table's cells, the cache's records and its marks after each act, a second table made through Insert > PivotTable among them |
| `windows/pivot_whole_columns.tsv`, `pivot_whole_columns.job.json`; `pivot_whole_columns_mac.tsv` | `capture/pivot_whole_columns.py` | The records a pivot table keeps of a source that ends below its data (19 cases, 18 on the Mac: whole columns, through the object model, Insert > PivotTable and a defined name; a range ending nine rows below, at row 65,536, or starting at row 3; a table with empty rows; data of two lengths; cells beside the range; formatted cells, columns and rows; a cell cleared), built, refreshed, and refreshed after rows were added or cleared. Excel keeps those down to the last used cell of the range's own columns, a formatted empty cell included, and one blank record more; of a table, every row |
| `windows/pivot_add_values.tsv`, `pivot_add_values.job.json` | `capture/pivot_add_values.py` | A field put among the values by the field list's menu, Add to Values, by keys (3 cases, Windows): one on the rows or the columns stays there too |
| `windows/pivot_headers.tsv`, `windows/pivot_headers/`, `pivot_headers.job.json`; `pivot_headers_mac.tsv` | `capture/pivot_headers.py` | The names of a pivot table's fields whose headers are numbers, dates, logicals or an error, in several number formats, as the table is built, refreshed, and refreshed after the headers' formats changed |
| `windows/pivot_label_widths.tsv`, `windows/pivot_label_widths/`, `pivot_label_widths.job.json`; `pivot_label_widths_mac.tsv` | `capture/pivot_label_widths.py` | The columns Excel fits to a pivot table, built and refreshed, by what is in them: 50 tables under each of eight Normal fonts (a long label at each depth of one to four row fields, in compact, outline and tabular form, merged labels, long headers, column fields, subtotals at the bottom, long General numbers), and the same tables' columns set wide by hand before a refresh |
| `windows/pivot_display_widths.tsv`, `pivot_display_widths.job.json`; `pivot_display_widths_mac.tsv` | `capture/pivot_display_widths.py` | The columns Excel fits to `pivot_label_widths`' tables (41 a workbook, under Calibri 11 and Arial 10) with a compact indent of 0, 2 or 5 characters, the expand buttons off, or the field headers hidden. A label has three spaces for each character of indent a level; the half button a level is there with an indent of 1 alone; without buttons a label has its spaces and no more; the header of one column field, hidden, still leaves its button's room on every item's column. Both platforms the same rules |
| `windows/pivot_set_filters.tsv`, `pivot_set_filters.xlsx`, `pivot_set_filters.job.json` | `capture/pivot_set_filters.py` | Label, value, Top 10 and date filters set on pivot tables through the object model (`PivotFilters.Add2`; 78 cases: each of the 68 kinds, wildcards, an inner field's, two fields', two on one field, filters cleared, the source changed first): the `filters` Excel writes, the filtered field's `measureFilter`, the cells. Where the table does not allow several filters a field, Excel refuses a second of one kind and takes a label and a value filter together, both applied. A Top 10 sum below 0 is taken and saved, in a file Excel does not open again (xlrecalc's `pivot_filter`). The filtered table holds the cache's records, not the source's cells changed since. Windows only: Excel for Mac's scripting sets no pivot filter |
| `windows/pivot_two_filters.tsv`, `pivot_two_filters.job.json` | `capture/pivot_two_filters.py` | Two filters set in turn on one field of a pivot table (32 cases: label, value and date filters in pairs, "Allow multiple filters per field" off and on, by the object model and by a person's keys in the field's menu). The object model does the same whatever the setting: a second filter of one kind is refused, a value filter beside a label or date filter is taken and both apply, and a field of dates takes no label filter. The menus follow the setting: off, a second filter of any kind replaces the first; on, a value filter and a label or date filter both stay, and a second of one kind still replaces the first. The file's `multipleFieldFilters` is `0` when it is off, absent when on |
| `overwrites_mac.tsv`, `overwrites_2_mac.tsv`, `overwrites_3_mac.tsv`, `overwrites_4_mac.tsv`, `overwrites_5_mac.tsv`, `overwrites_6_mac.tsv`, `overwrites_7_mac.tsv`, `overwrites_8_mac.tsv`, `overwrites_9_mac.tsv`; `windows/overwrites_base.xlsx`, `windows/overwrites.tsv`, `overwrites_2.tsv`, `overwrites_3.tsv`, `overwrites_4.tsv`, `overwrites_5.tsv`, `overwrites_6.tsv`, `overwrites_7.tsv`, `overwrites_8.tsv`, `overwrites_9.tsv`, `overwrites_old.tsv` (with their jobs); `files/table_headers_0_1_0.tar.xz` | `capture/overwrites.py` | edits over cells that hold something, each on a copy of one workbook: values, typed entries, Delete, the Clear menu's commands, pastes, copies, cuts, Ctrl+D, Ctrl+Shift+Enter, merges, tables and links on part, the whole and more than an array formula (E2:E4), a spill, and a pivot table with a report filter; tables made over a header row of formulas; cells cut onto filled cells, onto notes, links, rules, a merge and a table, and onto themselves; blocks dragged with the mouse (Mac); rows, columns and a sheet deleted that formulas read. `overwrites_2`: a table's header cells written over; `_3`: tables made over empty headers; `_4`: rows, columns and cells deleted over the pivot table, whole (it goes) and in part (refused); `_5` (Windows): what Excel asks before an edit made by a person's keys, and what it leaves: sorting part of a list asks (Sort Warning); a typed value a validation forbids is refused (Stop) or asked about (Warning, Information); cells inserted or deleted through a merge take the whole merge, asking nothing; deleting a name asks about the name, and a formula using it becomes `#NAME?`; a paste onto filled cells asks nothing; a deleted pivot table leaves `#REF!` in a `GETPIVOTDATA` formula; deleting the sheet of a table's source asks about the sheet only, the table and its cache stay, and the object model's refresh then changes nothing; closing with changes asks to save; the Mac twin (`overwrites mac-5`, Excel for Mac 16.115, the menus and shortcuts by System Events, the box backed out of and the entry then cancelled by Escape) records its boxes: the Warning box has Yes and No, the Information box OK (a person backing out keeps the value there, where the Windows recording keeps none), Sort Warning reads "Data outside your current selection won't be sorted", the close question names Save, Don't Save and Cancel; the name is deleted there by AppleScript (`delete named item`), the Name Manager's list not being scripted; `_6` (both platforms, the Mac's by `overwrites mac-6`, Excel for Mac 16.115; recordings that also show the pivot fields' names and the items' order): the pivot table's labels cleared or given another label's name, by the object model and by a person's keys: Delete over any label is refused (a box: "We can't make this change for the selected cells because it will affect a PivotTable"), an empty value too (Windows' object model: "Cannot enter a null value as an item or field name in a PivotTable report"; the Mac's changes nothing); another item's name, in any case, moves that item to the place typed over, the others moving down, on rows and columns; a column item's name, "Grand Total", a field's name or a number is an item's caption (the number's text); the value's caption given a field's name is refused ("PivotTable field name already exists": typed on Windows, the box leaves the cell in edit mode and the copy was not saved, the runner's step error); a field's name over a report filter's label moves that field to the report filters, before the filter typed over; the Row Labels header and the Grand Total take any text (`rowHeaderCaption`, `grandTotalCaption`), the Column Labels header too (`colHeaderCaption`); a report filter given no item of its own is refused ("'2030' is not an item of this field"; the Mac's changes nothing); `_7` (both platforms, the Mac's by `overwrites mac-7`, its tables through the Create Table dialog): tables made over headers of duplicates and empties, which Excel numbers with one count along the row (`a`, `a`, empty: `a`, `a2`, `Column3`; `a`, `a`, `b`, `b`, empty: `a`, `a2`, `b`, `b3`, `Column4`; empty, `a`, `a`: `Column1`, `a`, `a2`), the reason `overwrites`' `header_table` began at `Column3`; over texts of 255, 256 and 300 characters, and a table's header given them by the object model and by typing: Excel cuts both the column's name and the cell's text to 255 characters; on the Mac the dialog takes a first row of numbers as data, as in `_3`; `_8` (both platforms, the Mac's by `overwrites mac-8`): a table's cells cut or copied elsewhere: a header cell cut away, by the object model, by keys, to another sheet, with its whole column or into its own table's body, leaves its column named `Column1` (the next number free), written into the cell, and the table where it was; the whole header row cut gives `Column1` and `Column2`; a header cell cut onto another names that column and leaves its own `Column1`, formulas naming the columns following them; a body cell cut away and a header cell copied change nothing else; `_9` (Windows by the object model and Ctrl+T, the Mac by Ctrl+T; both alike): a table without a header row over the spill L2:L4, over those cells or from the empty one above: Excel moves the cells down a row, writes `Column1` above them, and the formula, now in L3, shows `#SPILL!`, as do the formulas reading it, which follow it (`SUM(L3:L5)`); the dialog guesses no header row for both ranges; `_old`: Excel for Windows opening tables xlcraft 0.1.0 left with header cells unlike their columns' names |
| `files/enter_validation_base.xlsx`; `windows/enter_validation.tsv` (with its job), `enter_validation_mac.tsv` | `capture/enter_validation.py` | values typed into cells that data validation rules check, one a copy of a base xlcraft makes (rules of every type and operator, lists inline and from ranges, another sheet and a name, bounds read from an empty cell, a rule over two areas whose corners differ, each alert style), with Excel's alerts on; a value given by the object model and pasted: the box Excel shows, or none, and the cell after a person backs out of the box. Both platforms agree on all 114 cases but one, the Mac's Information box (OK alone: the value stays). Whole numbers and decimals take numbers alone (text, logicals, errors refused), a typed formula judged by its result, percentages and dates as their numbers; a date with a time is compared whole (`12/31/2026 12:00` is past the last day), a time rule compares the whole serial (`1/2/2026 13:30` refused); text length counts the stored value's text (`1/2/26` is `46024`, five; `TRUE` four); a custom rule passes on TRUE, a nonzero number or the text TRUE, and reads the typed value through ranges (`COUNTIF`, case aside) and through formulas that depend on it, recomputed first; a bound read from an empty cell passes with Ignore blank and fails without; a list's typed value is completed to an item, as `_probe` shows (`A` is stored `a`; `2` became the date item the base shows as `2026-01-02`), and a list over a defined name took `q`, as `_more` explains; a Text-formatted cell's `5` is text, refused; Range.Value and a paste are not checked. The rule `=D40>0` over `D40:D41 B42:B43`, D42 holding -1, passes 5 typed at D40 and refuses it at B42; `_more` and `_areas` settle how such a rule reads its references. `_probe` (`enter_validation job-probe`, `mac-probe`; both platforms agree but on one case): typing into a list's cell completes the text to the first item it begins, case aside, as the item is shown (`ban` is `banana`, `1` is `12`, `A` is `a`; `2026` is the date item where Windows shows it `2026-01-02`, refused on the Mac, which shows `1/2/2026`), and a text no item begins is refused (`ana`), blank cells in the range or not; behind it the comparison heeds case (`B ` is refused against `a,b,c`) and an inline list's items are compared without the spaces after them (`b ` passes) where a range's are not (`a ` is refused); an all-empty range refuses everything. `_more` (`enter_validation job-more`, `mac-more`; both platforms agree on all 10 cases): a list given by a defined name for a range holding a blank cell takes anything with Ignore blank (`q`, `x`), the same name for a range without one refuses `q`, as the range given directly does; the rule `=D40>0` over `D40:D41 B42:B43`, with D42 -1, F41 -1 and D43 7, passes 5 typed at D40 and B43 and refuses it at D41 and B42: the rule reads from the corner of the box around both areas, B40, as a conditional format does, and at D40 reads F40, empty, which passes with Ignore blank. `_areas` (`enter_validation job-areas`, `mac-areas`; both platforms, all 16 cases alike): four rules over the same areas naming D40, E40, D41 and C39, -5 typed into each area's cells, pass everywhere, each reading the cell the box's corner gives (set to 7, the rest -1) |
| `slicer_settings_mac.tsv`; `windows/slicer_settings.tsv`, `slicer_settings.job.json`, `windows/slicer_settings/elsewhere.xlsx` | `capture/slicer_settings.py` | the Slicer Settings dialog turned over step by step: the marks of items without data taken off and given again, in one session and in the saved copy opened again, in their places and last; those items hidden and shown; the order, custom lists and deleted items; each setting with the pivot table's sheet protected and the slicer on another, and an item chosen then (Windows); the slicer's own sheet protected, its objects allowed or not |
| `pivot_drill_mac.tsv`; `windows/pivot_drill.tsv`, `pivot_drill.job.json` | `capture/pivot_drill.py` | Show Details (the object model's `Range.ShowDetail`) on cells of pivot tables Excel built: a value, a row's, a column's and the grand total, an empty value cell, two drills in turn; the source formatted, a source value changed without a refresh, drilling turned off, another default table style, sheets `Sheet1` and `Sheet3` there; a month and a quarter of grouped dates; a region under a report filter; a calculated field; the grand total with both axis fields sorted descending (the records' order); a cache whose numbers carry formats; for the widths, sources changed and refreshed first (short and long dates, long numbers, a long text); and 38 cases over tables with filtered, hidden or calculated items, refreshed first (xlrecalc's `pivot_filter`, xlio's `pivot_filters`, `pivot_slicers`, `pivot_calc_items` and `pivot_group`). Both platforms make the same sheet: the next free `SheetN` just before the pivot table's sheet, made active; a table `TableN` in the workbook's default table style over every source column in order; the cache's records (not the source's cells), sorted by every axis field's items in the table's order (the innermost row field first, then the row fields outside it, then the column fields), among equals those at the front of the cache in its order and those swapped in from its end last first; with the cache's number formats (dates 14, a date with a time 22 in its own cell; the table column names the form three or more of its last five dates have, or all of fewer); hidden items, a slicer's and a timeline's choice and label and date filters leave records out, value and Top 10 filters do not (a total of 130 gives all 20 records); a cell of the finest period filtered dates are grouped by gives the period's every record (`f_months*`, and February in `f_periods_cut`), one of a coarser period and the grand total the filtered ones; a calculated item's cells give the headers over one blank row, a total over one the other items' records; an empty value cell gives the headers over one blank row; drilling turned off is refused. Only the columns' widths differ (each platform's metrics: the columns widened to their contents, never narrowed). Recorded: each step's status, the sheets in order and the active one, each new sheet whole (cells with their number formats, columns, sheet view, its table parts), the defined names |
| `windows/pivot_drill_dates.tsv`, `pivot_drill_dates.job.json`, `pivot_drill_dates_mac.tsv` | `capture/pivot_drill_dates.py` | The format Show Details gives its table's date column: 96 columns of dates with and without a time of day (every one of one to five dates, 18 longer, 16 with blanks or texts), each the records of one name of a pivot table. The column takes the form (a date, or a date with a time) of three or more of its last five cells, or of all of them where fewer, a blank and a text counting as neither; none otherwise. A date's own cell shows `m/d/yyyy`, with its time if it has one; a text stays General. The same on both platforms |
| `windows/pivot_solve_order.tsv`, `pivot_solve_order.job.json` | `capture/pivot_solve_order.py` | Calculated items' solve order changed in its dialog, and calculated fields and items that others' formulas name deleted, or given formulas that name nothing or themselves (11 cases, by key presses). The dialog reorders the cache's `calculatedItems` alone: the items keep their places in the field's shared items and in the table, and where two meet the later one's formula gives the cell. A formula that names no field or item, or a calculated field by its own formula, is refused with a message; an item may name itself (`Region[EW]+1`). A field or item deleted leaves `#NAME?` in the formulas that named it. Windows only: Excel for Mac's AppleScript reaches none of the three dialogs |

### Captures imported from xlio and xlrecalc

Each is copied from the sibling package by the import step its row in "Regenerating the captures" names.

| capture | script | what it holds |
|---|---|---|
| `xlio/files/pivot_refresh/`, `xlio/files/pivot_spill/`, `xlio/pivot_refresh.tsv`, `xlio/pivot_spill.tsv`, `xlio/windows/pivot_refresh.tsv`, `xlio/windows/pivot_spill.tsv` | `capture/pivot_import.py` (xlio's `capture/pivot_refresh.py` and `capture/pivot_spill.py`) | xlio's captures of Excel refreshing a pivot table after its source range changes (13 cases: items changed, added, gone and back, aggregation over text, blanks and errors, nested and column fields, number formats, a table shrinking and growing; 3 more where it would grow over a value and is left as `#SPILL!`): each case's workbook before (Windows' build) and after (Windows' refresh), and both platforms' recordings of the cache, its records, the table part and sheet `Pivot`'s cells. `Sheet.refresh_pivot` is checked end to end against them (`tests/test_pivot.py`). Their headers name the job beside the file: the job manifests are xlio's, in its repository, and not copied here |
| `xlio/pivot_widths.tsv`, `xlio/windows/pivot_widths.tsv` | `capture/pivot_import.py` (xlio's `capture/pivot_widths.py`) | xlio's capture of the columns Excel fits for a pivot table ("autofit columns on update" on): built under a long text (Windows), refreshed with a long text above it, and refreshed from a narrower source (both platforms). Excel fits every column the table covers to the table's own cells, writing `bestFit` and `customWidth`, and leaves the width of a column the table no longer covers. `Sheet.refresh_pivot` is checked against the refresh cases (`tests/test_pivot_widths.py`). Their headers name the job beside the file: the job manifests are xlio's, in its repository, and not copied here |
| `xlio/files/pivot_tabular/`, `xlio/files/pivot_tabular_formats/`, `xlio/pivot_tabular*.tsv`, `xlio/windows/pivot_tabular*` (with their jobs) | `capture/pivot_import.py` (xlio's `capture/pivot_tabular.py` and `capture/pivot_tabular_formats.py`) | xlio's captures of Excel refreshing pivot tables in tabular form (6 cases: one, two and nested row fields, a column field, two data fields) and in tabular form with dates and numbers on the rows under number formats of their own (6 cases, a date's subtotal labeled `31-Dec-23 Total`), both platforms: each case's base (built by xlio's own module) and the range copied from `Next` over `Data` before the refresh, the recordings of the cache, its records, the table part and sheet `Pivot`'s cells. A cache field names a custom number format whose code is a built-in one's by the built-in's id (`d-mmm-yy` as 15, `0.00` as 2). `Sheet.refresh_pivot` is checked end to end against them (`tests/test_pivot_tabular.py`) |
| `xlio/files/pivot_options/`, `xlio/pivot_options.tsv`, `xlio/windows/pivot_options.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_options.py`) | xlio's capture of Excel refreshing pivot tables with values shown as another value, subtotals by function and items sorted by a data field's values, the values field's place and Excel's other data-field functions (139 cases, each a change to one of the tables Excel for Windows built), both platforms: each case's base (built by xlio's own module) and the recordings of the cache, its records, the table part and sheet `Pivot`'s cells, each cell's format resolved. `Sheet.refresh_pivot` is checked end to end against the cases xlio writes (`tests/test_pivot_options.py`) |
| `xlio/files/pivot_tabular_functions/`, `xlio/pivot_tabular_functions.tsv`, `xlio/windows/pivot_tabular_functions.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_tabular_functions.py`) | xlio's capture of Excel refreshing `pivot_options`' tables in tabular form with subtotals by one function or several (6 cases), both platforms: each case's base (built by xlio's own module) and the recordings, each cell's format resolved. In tabular form a function's subtotal is a line of its own below its group, named even when alone, the innermost field's in its own column. `Sheet.refresh_pivot` is checked end to end against them (`tests/test_pivot_options.py`) |
| `xlio/files/pivot_pages/`, `xlio/pivot_pages.tsv`, `xlio/windows/pivot_pages.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_pages.py`) | xlio's capture of Excel building pivot tables with page fields (report filters, every item shown) and refreshing them after a changed source is copied over theirs (4 cases: one page field, beside a column field, two page fields, beside two data fields), both platforms: each case's workbook before (Excel for Windows' build) and after the refresh (Windows), and the recordings. `Sheet.refresh_pivot` is checked end to end against them (`tests/test_pivot_areas.py`) |
| `xlio/files/pivot_shapes/`, `xlio/pivot_shapes.tsv`, `xlio/windows/pivot_shapes.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_shapes.py`) | xlio's capture of Excel refreshing pivot tables of further shapes (17 cases), both platforms: several items chosen on a page field (some leaving the data), tables without row or column fields, a format record on the grand column with the values on the rows, the values on the rows under two compact row fields. Each case's base (built by xlio's own module) and the recordings, each cell's format resolved. `Sheet.refresh_pivot` is checked end to end against them (`tests/test_pivot_areas.py`) |
| `xlio/files/pivot_group/`, `xlio/pivot_group.tsv`, `xlio/windows/pivot_group.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_group.py`) | xlio's capture of Excel refreshing pivot tables whose field Excel for Mac grouped (6 cases: dates by years, quarters and months, by 7 days, between fixed bounds; numbers by a step, between fixed bounds; three items grouped by hand), after a source with values outside every group is copied over theirs, both platforms: each grouped workbook and the recordings; and xlio's capture `pivot_autogroup` (`xlio/windows/pivot_autogroup.tsv`, with its job: Excel for Windows refreshing the grouping a date field ticked in the field list gets, `auto.grouped.xlsx`). `Sheet.refresh_pivot` is checked end to end against them (`tests/test_pivot_areas.py`) |
| `xlio/files/pivot_build_options/`, `xlio/pivot_build_options.tsv`, `xlio/windows/pivot_build_options.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_build_options.py`) | xlio's capture of Excel for Windows building a pivot table with one setting each (33 cases: layouts, grand totals, texts for empty cells and errors, merged labels, a style, the values field's place, page items, subtotals, repeated labels, blank lines, items without data, a caption, sorts, the data functions, Show Values As, a data field's number format, a formatted source) and both platforms refreshing it: Excel's builds (`<case>.before.xlsx`), each case's base (`<case>.base.xlsx`, built by xlio's own module) and the recordings. `Sheet.add_pivot_table` is checked against the builds (`tests/test_pivot_build.py`) |
| `xlio/files/pivot_source_change/`, `xlio/pivot_source_change.tsv`, `xlio/windows/pivot_source_change.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_source_change.py`) | xlio's capture of Excel refreshing pivot tables whose source renamed a header (a row, column, data or unused field, two swapped, an inner field, a change of case) or gained a column (in the middle, first, under a header already used), some with formats, both platforms (13 cases): each case's base (built by xlio's own module) and the recordings, each cell's format resolved. `Sheet.refresh_pivot` is checked end to end against them (`tests/test_pivot_source_change.py`) |
| `xlio/files/pivot_source/`, `xlio/pivot_source.tsv`, `xlio/windows/pivot_source.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_source.py`) | xlio's capture of Excel refreshing a pivot table whose source is a table (`Sales`) or a defined name (`Src`), the source changed before, both platforms: the pivot parts and the cells; the cache goes on naming its source |
| `xlio/files/pivot_remove/`, `xlio/pivot_remove.tsv`, `xlio/windows/pivot_remove.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_remove.py`) | xlio's capture of Clear All over a pivot table's whole range (16 cases, both platforms: alone on its cache, with report filters, beside tables on its cache and others, with slicers and timelines, calculated items, formats, merged labels, and under a validation, a link, a note and a conditional format): the package's parts, the pivot, slicer and timeline parts, and the cells |
| `xlio/files/pivot_values_form/`, `xlio/files/pivot_more_layouts/`, `xlio/files/pivot_page_columns/` (their recordings and jobs as the others') | `capture/pivot_import.py` (xlio's `capture/pivot_values_form.py`, `capture/pivot_more_layouts.py`, `capture/pivot_page_columns.py`) | xlio's captures of Excel refreshing pivot tables with the values field first, between or last on the rows in every form, in other rare layouts, and with report filters laid across columns, with formats of their own, both platforms: the pivot parts, the cells and their formats |
| `xlio/files/pivot_items_gone/`, `xlio/files/pivot_label_formats/`, `xlio/files/pivot_formats_rows/`, `xlio/files/pivot_source_driven/` (their recordings and jobs as the others') | `capture/pivot_import.py` (xlio's `capture/pivot_items_gone.py`, `capture/pivot_label_formats.py`, `capture/pivot_formats_rows.py`, `capture/pivot_source_driven.py`) | xlio's captures of Excel refreshing pivot tables, both platforms: one that names an item the refresh drops (a report filter's, a base item, a sort's); dates and numbers on the columns and the report filters in four number formats; formats of the table's own with the values field on the rows; a source with a header renamed or a column added beside groupings, filters, slicers, timelines, sorts, calculated fields and items, and values shown as another |
| `xlio/files/pivot_changes/` (`cases.tsv`: each case's workbook), `xlio/pivot_changes.tsv`, `xlio/windows/pivot_changes.tsv` and their `pivot_changes_refreshed` (with their jobs) | `capture/pivot_import.py` (xlio's `capture/pivot_changes.py`) | xlio's capture of an existing pivot table changed: 71 settings of the table, its fields and its values (Windows, the object model), 38 changes to its items, values and source (the Mac, AppleScript), computed from the records the cache holds; then each copy refreshed on the other platform |
| `xlio/files/pivot_moved/`, `xlio/pivot_moved.tsv`, `xlio/windows/pivot_moved.tsv` and its job | `capture/pivot_import.py` (xlio's `capture/pivot_moved.py`) | xlio's capture of a pivot table cut and pasted elsewhere (12 moves and one of merged labels, both platforms: beside itself, over its own place, higher, to another sheet, with report filters, a slicer, formats of its own) and renamed (3 names, the Mac) |
| `xlio/files/pivot_field_moves/` (`cases.tsv`: each case's workbook and steps), `xlio/windows/pivot_field_moves.tsv` and its job | `capture/pivot_import.py` (xlio's `capture/pivot_field_moves.py`) | xlio's capture of a pivot table's fields moved between the rows, the columns and the report filters, reordered, taken off and put back, and value fields added and removed, on tables with formats, hidden and renamed items, sorts, filters, a slicer and cells in the way (Windows) |
| `xlio/files/pivot_regroup/` (`cases.tsv`: each case's steps), `xlio/windows/pivot_regroup.tsv` and its job | `capture/pivot_import.py` (xlio's `capture/pivot_regroup.py`) | xlio's capture of a field grouped and ungrouped by a person's keys in one of two pivot tables on one cache (12 cases: dates, numbers and items by hand, the other table with the field on its columns, its report filters or on no axis), both tables recorded (Windows) |
| `xlio/files/pivot_group_changes/`, `xlio/pivot_group_changes.tsv`, `xlio/windows/pivot_group_changes.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_group_changes.py`) | xlio's capture of Excel refreshing grouped pivot tables whose source no longer fits the grouping (a blank, a text, a logical, an error or a plain number among grouped dates or numbers; a date grouped by hand gone), with formats, hidden, collapsed and sorted items, and beside slicers and filters, both platforms: the pivot parts and the cells |
| `xlio/files/pivot_slicers/`, `xlio/files/pivot_slicer_states/`, `xlio/files/pivot_calc_items/`, `xlio/<suite>.tsv`, `xlio/windows/<suite>.tsv` (with their jobs) | `capture/pivot_import.py` (xlio's `capture/pivot_slicers.py`, `capture/pivot_slicer_states.py` and `capture/pivot_calc_items.py`) | xlio's captures of Excel refreshing pivot tables that slicers and timelines filter (on the rows, the columns, report filters and no axis, two slicers, one connected to two tables, chosen items gone from the source, sort orders and cross-filter settings) and tables with calculated items, both platforms: the pivot, slicer and timeline parts and the cells |
| `xlio/files/pivot_slicer_edits/`, `xlio/files/pivot_slicer_filters/`, `xlio/windows/<suite>.tsv` (with their jobs) | `capture/pivot_import.py` (xlio's `capture/pivot_slicer_edits.py` and `capture/pivot_slicer_filters.py`) | xlio's captures of slicers and timelines added to pivot tables, removed, connected to a second table and disconnected (30 cases: the pivot, slicer, timeline and drawing parts, the lists and names beside them, the cells), and of Excel refreshing tables with a slicer beside a label, value, date or Top 10 filter (15 cases). Windows only: Excel for Mac's AppleScript reaches no slicer |
| `xlio/pivot_slicer_settings.tsv`, `xlio/windows/pivot_slicer_settings.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_slicer_settings.py`) | xlio's capture of Excel refreshing pivot tables whose slicers and timeline have settings of their own (15 cases, both platforms: the items descending, not by custom lists, those without data not marked, marked in their places or hidden, those gone from the source not shown; a slicer's and a timeline's captions, boxes, columns, button height, level and styles), each over a workbook of `pivot_slicers` |
| `xlio/files/pivot_grouped_slicers/` (`<case>.<step>.xlsx`: each workbook a step starts from), `xlio/pivot_grouped_slicers.tsv`, `xlio/windows/pivot_grouped_slicers.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_grouped_slicers.py`) | xlio's capture of slicers and timelines on grouped fields (dates by periods, numbers by a step, items by hand): added, chosen in, refreshed over a changed source, and the field grouped and ungrouped under them, step by step (Windows; the refreshes on the Mac too) |
| `xlio/files/pivot_conditions/`, `xlio/pivot_conditions.tsv`, `xlio/windows/pivot_conditions.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_conditions.py`) | xlio's capture of the conditional formats of a pivot table's fields: eight tables, each with color scales, data bars and rules on the cells' values given by the New Formatting Rule dialog's three "Apply Rule To" choices, then refreshed over the same, a grown and a shrunk source, fields moved, taken off and put back, values added and removed, the layout changed, a field grouped, the table moved: the pivot parts, the cells and the sheets' conditional formats after each step (Windows; the refreshes on the Mac too) |
| `xlio/files/pivot_chart_unlink/`, `xlio/pivot_chart_unlink.tsv`, `xlio/windows/pivot_chart_unlink.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_chart_unlink.py`) | xlio's capture of a pivot chart whose table's whole range is cleared or whose rows are deleted, both platforms: the chart stays as a plain chart. Where the file Excel opened held the chart's caches (the cases of `cached`, `saved`, `nested`, `formats`), its names, labels and values are fixed at the last ones, as literals; where it held none (the cases of `basic` and `nest`, whose workbooks here are Excel's saves of them, with caches), it has one of two forms, literals or its references as stored, by the sheet the workbook opened on. `tests/test_chart_references.py` makes the first as Excel does, and checks that a chart without caches keeps its references |
| `xlio/pivot_chart_moved.tsv`, `xlio/windows/pivot_chart_moved.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_chart_moved.py`) | xlio's capture of a pivot table with two pivot charts renamed and moved, on its sheet and to another, both platforms: each chart names the table and reads its cells where they are now, its caches as they were. `tests/test_pivot_chart_moved.py` makes those cases |
| `xlio/chart_additions.tsv`, `xlio/windows/chart_additions.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/chart_additions.py`) | xlio's capture of trendlines, error bars and gradient fills given to a chart's series, both platforms, on charts just inserted and on stored ones without a style part. `tests/test_chart_extras.py` makes every one `ChartSeries` and `Sheet.change_chart_series` can say, and names the rest |
| `xlio/chart_insert_bare.tsv`, `xlio/windows/chart_insert_bare.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/chart_insert_axis.py`, `bare_write`, `bare_mac`) | xlio's capture of Insert > Chart's stock charts without categories (values alone, with and without a header row), over a column of plain numbers under a blank top-left cell, and over one under a header row, which Excel refuses on both platforms (Windows' message; the Mac saves no chart); and pies and doughnuts of values alone. `tests/test_chart_kinds.py` makes each stock case on the same cells and compares its series' references and categories with Excel's |
| `xlio/chart_series_color.tsv`, `xlio/windows/chart_series_color.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/chart_series_color.py`) | xlio's capture of what each of Excel's commands colors of a line or scatter series, both platforms: the automatic color covers its line and its markers' fill and border. `tests/test_chart_series_color.py` reads each chart as saved, and gives it a color and the automatic one |
| `xlio/files/chart_copy_edges/`, `xlio/chart_copy_edges.tsv`, `xlio/windows/chart_copy_edges.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/chart_copy_edges.py`) | xlio's capture of which charts go with a block copied or cut, both platforms: one the block reaches to within one cell of each edge of, and none fixed to the sheet; its place, name and id, and the parts copied. `tests/test_block_drawings.py` makes every case |
| `xlio/drawing_move.tsv`, `xlio/windows/drawing_move.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/drawing_move.py`) | xlio's capture of pictures, shapes, a text box, a group and a chart under blocks copied on their sheet, copied to another and cut to another, both platforms: the same rule. `tests/test_block_drawings.py` makes every case |
| `xlio/files/pivot_calc_edits/`, `xlio/windows/pivot_calc_edits.tsv` (with its job) | `capture/pivot_import.py` (xlio's `capture/pivot_calc_edits.py`) | xlio's capture of calculated fields and items added, changed and deleted in Excel's Calculated Field and Calculated Item dialogs by key presses (16 cases: the first, beside another, on a cache two pivot tables share, an item on the columns and beside a slicer), not refreshed: the workbook before each edit, and the pivot and slicer parts and the cells after it. Windows only: Excel for Mac's AppleScript reaches neither dialog |
| `xlio/files/pivot_outline/`, `xlio/files/pivot_header_labels/`, `xlio/files/pivot_three_fields/`, `xlio/<suite>.tsv`, `xlio/windows/<suite>.tsv` (with their jobs) | `capture/pivot_import.py` (xlio's `capture/pivot_outline.py`, `capture/pivot_header_labels.py` and `capture/pivot_three_fields.py`) | xlio's captures of Excel refreshing pivot tables in outline form, with fields but no values, with outline, tabular and compact fields mixed (what the header cells name), and with three fields on an axis, both platforms |
| `xlio/files/<suite>/`, `xlio/<suite>.tsv`, `xlio/windows/<suite>.tsv` (with its job) for `pivot_totals`, `pivot_fields`, `pivot_filters`, `pivot_layouts`, `pivot_page_formats`, `pivot_values_first`, `pivot_values_rows`, `pivot_col_formats`, `pivot_combos`, `pivot_functions` | `capture/pivot_import.py` (xlio's `capture/<suite>.py`) | The rest of xlio's captures of Excel refreshing pivot tables after a changed source is copied over theirs, both platforms: grand totals and subtotals changed (`pivot_totals`), fields sorted by their items and other field settings (`pivot_fields`), items filtered out (`pivot_filters`), outline and other layouts with their formats (`pivot_layouts`), formats on page fields and a chosen page item leaving (`pivot_page_formats`), the values field before a column field (`pivot_values_first`), the values field anywhere among the row or column fields (`pivot_values_rows`, refreshed as they are), formats on tables with two column fields (`pivot_col_formats`, refreshed as they are): each case's base (built by xlio's own module) and the recordings; row, column and data field combinations (`pivot_combos`) and data functions (`pivot_functions`): Excel for Windows' workbooks before and after, and the recordings. `Sheet.refresh_pivot` is checked end to end against them (`tests/test_pivot_areas.py`) |
| `xlrecalc/files/pivot_calc/`, `xlrecalc/pivot_calc_mac.tsv`, `xlrecalc/windows/pivot_calc.tsv` (with its job); `xlrecalc/files/pivot_discrete/`, `xlrecalc/pivot_discrete_mac.tsv`, `xlrecalc/windows/pivot_discrete.tsv` (with its job) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_calc_probe.py`, `capture/pivot_discrete_probe.py`) | xlrecalc's captures of Excel refreshing pivot tables with calculated fields (`pivot_calc`, 24 cases) and with items grouped by hand (`pivot_discrete`: 17 grouped copies changed in file form, and 4 grouped copies refreshed after `Next` is copied over `Data`), both platforms: each case's workbook (built by xlrecalc's own `case_file` and `refresh_file`; the four grouped copies, Excel for Windows' templates, byte for byte) and the recordings, which hold every cell of `Pivot` among other rows. `Sheet.refresh_pivot` is checked end to end against their cells (`tests/test_pivot_recalc.py`) |
| `xlrecalc/files/pivot_filter/`, `xlrecalc/pivot_filter_mac.tsv`, `xlrecalc/windows/pivot_filter.tsv` (with its job) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_filter_probe.py`) | xlrecalc's capture of Excel refreshing pivot tables with field filters (124 cases, both platforms: label, value, Top 10 and date filters, alone and together, on row, column and other fields, over records changed), and the filters as Excel wrote them back; the recordings name the day the relative dates count from |
| `xlrecalc/files/pivot_whole_day/`, `xlrecalc/pivot_whole_day_mac.tsv`, `xlrecalc/windows/pivot_whole_day.tsv` (with its job) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_whole_day_probe.py`) | xlrecalc's capture of date filters with and without "Whole Days" (135 cases, both platforms, over dates at midnight and with times; 52 of the filters made by Excel for Windows itself, by its menus and its object model): the box is not ticked as the dialog opens, and without it the dates are compared with their times; the recordings name the day the relative dates count from |
| `xlrecalc/files/pivot_filter_axes/`, `xlrecalc/pivot_filter_axes_mac.tsv`, `xlrecalc/windows/pivot_filter_axes.tsv` (with its job) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_filter_axes_probe.py`) | xlrecalc's capture of filters on column fields, beside calculated items and written on a report filter (82 cases, both platforms): a column a value filter leaves without data keeps its place, empty; a filter written on a report filter filters nothing (`p_*`) |
| `xlrecalc/files/pivot_citem_dates/`, `xlrecalc/pivot_citem_dates_mac.tsv`, `xlrecalc/windows/pivot_citem_dates.tsv` (with its job) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_citem_dates_probe.py`) | xlrecalc's capture of date, value and label filters beside calculated items (47 cases, both platforms, refreshed); the recordings name the day the relative dates count from |
| `xlrecalc/files/pivot_group_filters/`, `xlrecalc/pivot_group_filters_mac.tsv`, `xlrecalc/windows/pivot_group_filters.tsv` (with its job) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_group_filters_probe.py`) | xlrecalc's capture of filters on grouped fields, refreshed (64 cases, both platforms): 52 that Excel for Windows' object model set on fields of periods, ranges and groups by hand and on the dates they group (the workbooks are its copies; it refuses a label filter on periods, ranges and their dates, and a date filter where there are no dates), and 12 written in file form. A date filter is stored on the dates, whichever field was asked |
| `xlrecalc/files/pivot_number_format/`, `xlrecalc/pivot_number_format_mac.tsv`, `xlrecalc/windows/pivot_number_format.tsv` (with its job) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_number_format_probe.py`) | xlrecalc's capture of label filters on fields of formatted numbers and dates and on renamed items, refreshed (293 cases, both platforms; 21 of the filters made by Excel for Windows itself): a filter tests the text the pivot table shows, in the pivot field's own number format; a criterion that reads as a number, a date, a logical or an error compares by value, but an equals held as a list of one text (`<filters><filter val>`) matches the text shown. Excel's dialog writes a comparison where the text typed reads as a number and a list otherwise, its object model a list always, wildcards apart (`menu_*`, `model_*`) |
| `xlrecalc/files/pivot_rest/`, `xlrecalc/pivot_rest_mac.tsv`, `xlrecalc/windows/pivot_rest.tsv` (with its job) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_rest_probe.py`) | xlrecalc's capture of grouped fields sorted, value filters by calculated fields and values shown as another, and filters on fields of mixed kinds, refreshed (56 cases, both platforms) |
| `xlrecalc/files/pivot_group_breaks/`, `xlrecalc/pivot_group_breaks_mac.tsv`, `xlrecalc/windows/pivot_group_breaks.tsv` (with its job) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_group_breaks_probe.py`) | xlrecalc's capture of refreshes that remove a grouping (22 cases, both platforms): a blank, a text, a logical or an error arriving in a field grouped by periods or ranges takes the fields of its groups off the table, without a message |
| `xlrecalc/files/pivot_group_kinds/`, `xlrecalc/pivot_group_kinds_mac.tsv`, `xlrecalc/windows/pivot_group_kinds.tsv`; `xlrecalc/files/pivot_gone/`, `xlrecalc/pivot_gone_mac.tsv`, `xlrecalc/windows/pivot_gone.tsv` (with their jobs) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_group_kinds_probe.py`, `capture/pivot_gone_probe.py`) | xlrecalc's captures, refreshed on both platforms: the kinds of values a grouped column holds before and after a refresh, which keep or remove the grouping (46 cases; blanks stay grouped where the column had some); items gone that the table names (a report filter's, a base item, a sort's), and count subtotals over errors |
| `xlrecalc/files/pivot_citem_build/`, `xlrecalc/pivot_citem_build_mac.tsv`, `xlrecalc/windows/pivot_citem_build.tsv` (with its job) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_citem_build_probe.py`) | xlrecalc's capture of calculated items added to pivot tables just built (18 cases over ten tables, whose workbooks are here: on one field or two, naming each other or places, in sorted fields, beside a report filter and two values; Windows by the Calculated Item dialog, the Mac by AppleScript's `make new calculated item`), then refreshed: both platforms the same |
| `xlrecalc/files/pivot_show_all/`, `xlrecalc/pivot_show_all_mac.tsv`, `xlrecalc/windows/pivot_show_all.tsv` (with its job) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_show_all_probe.py`) | xlrecalc's capture of Excel refreshing pivot tables with "Show items with no data" on (inner, outer and both row fields, subtotals at the bottom and off, items hidden, label and Top 10 filters, values gone, columns, months and ranges) and grouped fields sorted descending (22 cases, both platforms): an item with no data has its line, with empty values |
| `xlrecalc/files/pivot_grand_totals/rc.xlsx`, `xlrecalc/pivot_grand_totals_mac.tsv`, `xlrecalc/windows/pivot_grand_totals.tsv` (with its job) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_grand_totals_probe.py`) | xlrecalc's capture of which Grand Total line each of Excel's controls turns off: on Windows by key presses, PivotTable Design > Grand Totals' four choices and the PivotTable Options dialog's two check boxes, and the object model's `RowGrand` and `ColumnGrand`; on the Mac its scripting dictionary's `row grand` and `column grand`. All agree: grand totals *for rows* are the Grand Total column at the right (the file's `colGrandTotals`), *for columns* the row at the bottom (`rowGrandTotals`) |
| `xlio/pivot_fit.tsv`, `xlio/windows/pivot_fit.tsv` | `capture/pivot_import.py` (xlio's `capture/pivot_fit.py`) | xlio's capture of the columns Excel fits refreshing that table with longer labels (both platforms): unchanged, in the styles `PivotStyleMedium9`, `PivotStyleDark2` and `PivotStyleLight1`, with row and column headers off, and in tabular form; and building it on them (Windows). Other styles fit as `PivotStyleLight16` does (header rows and the grand total row bold, the label cells with their drop-down button); with headers off the header rows are measured unbolded (both flags were turned off together). `Sheet.refresh_pivot` and `Sheet.add_pivot_table` are checked against every case but tabular (`tests/test_pivot_widths.py`) (`FIT_CHANGES` in `capture/pivot_import.py` imports the style and header cases; the tabular one is not imported). Their headers name the job beside the file: the job manifests are xlio's, in its repository, and not copied here |
| `xlio/files/copies/`, `xlio/copies.tsv`, `xlio/note_copy.tsv`, `xlio/windows/copies.tsv`, `xlio/windows/note_copy.tsv` (with their jobs) | `capture/copies_import.py` (xlio's `capture/copies.py` and `capture/note_copy.py`) | xlio's captures of Excel copying ranges by keys and by the object model (10 copies: a whole table, part of one and a table pasted twice; a note and a threaded comment, a picture and a text box, on the same sheet and to another; everything at once; and five note boxes at several offsets and sizes copied on the sheet and to another): the bases as xlio builds them, and both platforms' recordings of each sheet's formulas, tables, notes, threads, note boxes and drawings. `Sheet.copy_range` is checked end to end against them (`tests/test_copies_xlio.py`) |
| `xlrecalc/files/sort_order.xlsx`, `xlrecalc/sort_order.tsv`, `xlrecalc/windows/sort_order.tsv` (with its job) | `capture/sort_order_import.py` (xlrecalc's `capture/sort_probe.py`) | xlrecalc's capture of Data > Sort through the object model (`Worksheet.Sort`; AppleScript's `sort`), a sheet per case: every type of value ascending and descending, case-sensitive both ways, a custom list, two keys, a header row, left to right, and a sheet of formulas in and around the sorted range: the workbook before the sort and both platforms' recordings of each cell's formula and value after it. `Sheet.sort_range` is checked end to end against them (`tests/test_sort_order.py`) |
| `xlrecalc/filter_codes.tsv`, `xlrecalc/windows/filter_codes.tsv` (with its job) | `capture/pivot_recalc_import.py` (xlrecalc's `capture/filter_codes_probe.py`) | xlrecalc's capture of an AutoFilter by 28 comparisons with texts such as `5 A` and `Mar/2026`, some of which read as times or dates, over cells holding such texts, times and numbers: "equals" keeps the cells that show the text itself (`5 A` and not `5 AM`), the other comparisons what `COUNTIF` counts, the same on both platforms (`tests/test_autofilter.py`) |
| `xlrecalc/german_pivot_numbers_mac.tsv`, `spanish_hours_mac.tsv`, `mexican_hours_mac.tsv`, `german_kept_groups_mac.tsv`, each in `windows/` too (with its job); `xlrecalc/files/pivot_hours` | `capture/pivot_recalc_import.py` (xlrecalc's `capture/pivot_numbers_probe.py`) | xlrecalc's captures of pivot tables grouped by dates and refreshed under a region's settings: hours are `00` to `23` in Germany, `0` to `23` in Spain, `12 a. m.` to `11 p. m.` in Mexico (`a.m.` on the Mac); of tables an en-US Excel saved with a group hidden and one moved to the front, refreshed under Germany's, months stay so, and hours and days, known by their names, start again (`tests/test_region_groups.py`). The Windows jobs name their region (the job format's [`region`](https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md)) |

### What `enter_accept` shows

- Typing and pasting, as xlcraft's `enter` and `write_text` do them, give Excel's cells, but for the
  differences listed in `tests/test_captures.py` (`ENTER_EXPECTED`).
- With Excel's alerts off, as the job runs, Excel accepts the correction it offers for a typed
  formula it does not take: `=1+` and `==1` become `=1`, `-5-` the number -5 (a typed `+` or `-`
  starts a formula; `5-` stays text, capture `trailing_breaks`). With alerts on, Excel asks.
  Pasted, `=1+` stays the text `=1+`.
- A quote prefix is never taken away by an entry: typing a plain text or pasting a number into a
  marked cell, General or Text, keeps the mark.
- A paste fills a rectangle: a line with fewer fields than the longest empties the cells it does
  not reach. A quoted field's line break turns the cell's wrapping on.
- Typing `123456789012` widened column B (`bestFit`, `customWidth`), and typing a line break
  refit its row's height.
- Excel's CSV clipboard format (which `read_text` does not follow) quotes a field holding a comma, a tab or a line break, doubling
  its quotes; a field holding only quotes is written as it is. It is in the ANSI code page: a
  character the code page lacks becomes `?`.

### What `entry.tsv` and `refit.tsv` show, and what they cannot

- Through the object model, `formula` and `value` give the same result for every input in
  `entry.tsv`, a formula's text included.
- The object model is not the keyboard. Entered this way, `+1+1` stays a text where typing it
  makes a formula, and a date, time or percentage entered into a cell formatted `0.00` or
  `m/d/yyyy` keeps the cell's format. What typing itself does is not captured here.
- Rows follow scripted edits: a font size raised or lowered, wrapping turned on or off, or a text
  with a line break refits a row whose height was not set by hand (`customHeight` stays 0); a
  height set by hand stays; clearing a cell keeps its format, so the row keeps its height.
- Columns do not widen for a value written through the object model, whatever its format: the cell
  shows `####`. Applying a number format to a number already in the cell widens the column, saved
  with `bestFit` and `customWidth` set.

`table_dxf_mac.tsv` (Excel for Mac 16.115) and `windows/table_dxf.tsv` with the job in
`windows/table_dxf.job.json`: xlio's capture `table_dxf`, copied unchanged and read by
`tests/test_table_formats.py`. A table at B2:E7 whose empty `Total` column's cells carry
number formats of their own (the typed cell and the first data row different, the typed cell
bold, a built-in format, every row the same), and a formula typed into one of them. Excel fills
the column; each filled cell without a number format of its own takes the typed cell's number
format and nothing else of its format, a cell with its own keeps it, and the column records the
typed cell's number format as its data format (`dataDxfId`, written through xlio's
`Sheet.set_calculated_column`). The package's fill gives the same cells and the same data format
on both platforms.

`table_convert_calc_mac.tsv` with `table_calc_{number,general,own}_mac.xlsx` (Excel for Mac 16.115,
`capture/table_convert_calc.py mac`), and `windows/table_convert_calc.tsv` with the Windows bases and
the job in `windows/table_convert_calc.job.json`: Convert to Range on a table whose `Total` column a
typed formula filled, so the column records a calculated formula and a data format (`dataDxfId`).
The bases are the package's own: the typed cell formatted `0.00`, unformatted, and formatted with
one filled cell set back to General after the fill. Excel removes the table; the formulas name the
cells (`Data!$B2*Data!$C2`, `SUM(Data!$D$2:$D$5)`); every cell keeps its own number format, the
column's data format not drawn into the General one; and its save drops the `dxf` no record uses
any more.

### The columns Excel fits to a pivot table

`windows/pivot_label_widths.tsv` and `pivot_label_widths_mac.tsv`, the same on both platforms (a
unit is a pixel on Windows, a point on the Mac), with a style that draws its headers, its grand
total row and its first two levels of outer row labels in bold (`PivotStyleLight16`):

- **Compact form:** the labels' column is fitted to its header with its button and to each label.
  With two row fields or more a label takes room on its left that grows with its depth, the same
  step a level, whether or not it has an expand or collapse button: 13, 26, 39 and 52 pixels
  under Calibri 11 (the Mac: 12, 22, 33, 43 points), 14, 31, 48 and 66 under Arial 10. A subtotal at
  the bottom takes only its indent (none for the outermost field, 10 pixels a level below under
  Calibri 11).
- **Outline and tabular form:** only the innermost row field's column and those after it are
  fitted. The outer row fields' columns are never fitted, neither by the refresh nor when the form
  is chosen, whatever their headers and labels: in a table just built the first keeps the width
  the compact form gave it, and one set by hand keeps that.
- **Headers** in those forms are fitted with the drop-down button (16 pixels, 15 points), with twice
  its room where labels are merged and centered. With one column field its header's width goes to
  every item's column; with more, each header's to the column it is in.
- **Column labels:** an outer field's takes the button's room (13 pixels under Calibri 11), its
  totals and the innermost field's none.
- **Long General numbers** are no rule of pivot tables: AutoFit gives a cell of its own the same
  width, the decimal point counted as wide as a digit.

### The columns Show Details fits

`windows/pivot_drill.tsv` and `pivot_drill_mac.tsv` (the width cases), with items 120 to 122 of xlformat's
[`CAPTURING.md`](https://github.com/sheetmill/xlformat/blob/357bbb69d100a3646e7e463f961054ac39d11d8d/CAPTURING.md) for the measures: Excel fits a new sheet's table in one of two passes. When a text is wider than
the sheet's default column by itself, or a date with its padding (it would show `####`), every
column takes AutoFit's width: its header bold with the filter button, its values (a General number
shows shrunk to the column), and never less than the default width and a device unit, marked best
fit. Otherwise only a column whose header with the button is wider than the default is widened to
that: on the Mac the header in its own font, on Windows the header in bold, less a pixel (xlformat's
CAPTURING item 122: 121 of 121 columns under five Normal fonts). Excel for Mac leaves a header in the last
column out of the first test (`h_units_long`).

## Known deviations

What xlcraft writes differently from Excel, each with its evidence:

- **Widths and heights of text xlformat does not measure are estimates.** A font Excel does not have
  is measured in the face it draws in its place (`xlformat.fallback_font`, from xlformat's captures).
  Where that face is not measured (on the Mac an italic of a font Excel does not have, Geneva), where
  a row's font is above 72 points, and for wrapped or turned text on Windows outside about 8 to 24
  points, or turned by other angles than 90 degrees, a column or row fitted beside an edit takes an
  estimate: Arial's width, or a measured size's scaled, or between the level and the upright
  text's. So does the room beside a pivot table's labels under the Mac's Normal fonts below 14 points
  whose button is not captured (`xlformat.pivot_label_width`): Calibri's. Excel fits it exactly when it is next fitted there. `autofit_columns` and `autofit_rows`
  raise `LookupError` for a font drawn in a face that is not measured, and change nothing.

- **A number typed after one shown with an exponent.** Excel for Windows widens a column for some
  numbers typed straight after an entry shown with an exponent that it leaves alone anywhere else:
  `1234567.891` after `1.23457E+13`, to ten characters (`windows/layout.tsv`, column M; xlformat's
  capture `typed_repeats`, its CAPTURING item 127). xlcraft widens by the number alone.

- **A cell-color filter names its color twice.** Excel's own record for a cell-color filter
  holds the color as the fill's foreground with a white background (`windows/autofilter_match.tsv`,
  `o_cellcolor`); Excel reading such a record back reads the background, white, as No Fill
  (case `g_cell_red_excel`, both platforms). xlcraft writes the color in both slots, which Excel
  reapplies to that color (case `k_cell`), so the file filters the same rows when Excel opens it.
  For white the two forms are one: Excel's object model writes white in both slots too
  (`windows/autofilter_more.tsv`, `o_white`). No Fill and Automatic are written without a format
  (`<colorFilter/>`, `<colorFilter cellColor="0"/>`), as Excel saves such a record again
  (`g_cell_nofill`, `g_font_auto`); Excel's object model gives them a format of their own (a
  `none` pattern; an `auto` foreground: `o_nofill`, `o_autofont`), which keeps the same rows.

- **Two caches of a chart just inserted.** Under two rows of names whose outer one is blank over the second
  series (`Q1`, blank, above `Jan`, `Feb`), Excel caches that series' name with the outer name to its left
  (`Q1`, `Feb`), and in one case (`data_rows_corner_both`) a blank outer name with the last series'; xlcraft
  caches the cell's own (`Feb`). Where every label is a formula's empty text, Excel
  writes the labels' reference without a cache; xlcraft writes one without points. The references are Excel's
  (capture `chart_label_blanks`, `empty_labels`, and `_more`, `two_names_grouped`, both platforms).
- **A chart cache's numbers are spelled from the value.** Excel writes a number into a chart's
  cache as its cell stores it, and the cell keeps how the value came in: the same number is stored
  at 17 digits (`295.83999999999997`) or the shortest way (`0.6`), and a constant may be either.
  xlcraft writes 17 significant digits, in Excel's exponent form below 0.1 (`3.5000000000000003E-2`).
  A number Excel's cell holds the shortest way is then spelled otherwise than in Excel's cache; the
  number is the same.

- **A chart cache's number formats are written as the file spells them.** Excel writes a cache's
  `formatCode` in the spelling of the system it runs on: where digits are grouped by a space,
  `#,##0.0` is `#\ ##0.0`. xlcraft writes the format as the file's styles hold it (escaped as every
  cache's is).

- **No printer settings.** Excel writes a printer settings part and its default printer's paper
  size, orientation and resolutions with every page setup (`windows/page_setup.tsv`: A4 from the
  capture machine's printer); they describe the machine, not the workbook, and xlcraft writes
  neither the part nor a paper size the caller did not give.

- **A font made on the Mac keeps its family.** Excel for Mac's object model writes a font it
  adds (bold, italic, a size, on whole columns or rows) without `<family val="2"/>`, where the
  font it starts from has one (`whole_lines_mac.tsv`); xlio's format keeps the family, as Excel
  for Windows and both platforms' Cell Styles gallery write it (`windows/whole_lines.tsv`,
  `cell_styles_mac.tsv`). Whether the Mac's Format Cells dialog drops it too is not captured.

- **A typed formula missing its closing parenthesis is refused.** Excel's formula bar closes
  `=SUM(A1:A3` itself; `enter` and `set_formula` raise `FormulaError` for it, as for every
  formula Excel would complete or offer to correct, and change nothing.

- **A cell format left unused is kept.** When an edit changes cells' formats, a cell format no
  cell uses any more stays in `styles.xml`; Excel drops it when it saves, renumbering the later
  ones (xlio's capture `style_apply`, case `restyle`). It goes at the file's next save in Excel;
  no cell refers to it.

- **A differential format left unused is kept.** After Convert to Range on a table with a
  calculated column, the column's data format (a `dxf`) stays in `styles.xml`; Excel's save drops
  it (capture `table_convert_calc`, both platforms). No record refers to it.

- **A shared string left unused is kept.** When an edit replaces the last cell holding a text,
  the text stays in `sharedStrings.xml`; Excel drops it when it saves, renumbering the later
  ones (xlio's capture `string_apply`). No cell refers to it, and it goes at the file's next
  save in Excel.

- **The calculation chain is not rebuilt.** `xl/calcChain.xml` is Excel's record of the order
  it last calculated in. xlcraft drops it after an edit that moves cells or renames a sheet (rows,
  columns or cells inserted, deleted, copied or moved; a sheet renamed, copied or deleted), and
  a formula xlcraft adds gets no entry; Excel
  writes a full chain at every save (its saved captures here carry one:
  `windows/structure_objects_excel.xlsx`, `clear_mac_base.xlsx`). Excel rebuilds the chain
  when it next calculates; values do not depend on it.

- **A formula xlcraft cannot compute is left to Excel.** Excel's save computes every formula.
  One xlrecalc cannot compute (a function it lacks, a link to another file it cannot read)
  keeps its cached value, is marked for Excel to recompute when it opens the file (`ca="1"`),
  and is reported in a `values.left_to_excel` notice and `SaveReport.recalculation`.

- **The folder a workbook is saved to is never written.** Excel writes it into each save
  (`x15ac:absPath` in `workbook.xml`, removed from the committed captures by the rule above);
  xlcraft never writes a path from the machine it runs on. A new workbook has none, and an
  opened one keeps the one Excel last wrote.

- **A validation rule set over a rule's whole range is written last.** Excel's Data Validation
  dialog keeps the new rule in the old rule's place among the sheet's `<dataValidation>`
  elements; xlcraft cuts the old rule and appends the new one (captures `dv_overlap`, both
  platforms, case `same_range`). Every cell's validation is the same; only the elements' order
  differs, which Excel does not show.

- **A marked picture keeps its bytes.** Excel's dialog marks a picture for print when it is shown
  at 220.5 ppi or more, across or down, and stores a copy resampled to about 220 ppi (a JPEG or a
  smaller PNG) where that is smaller than the file given. xlcraft writes the mark and keeps the
  bytes as given (`docs/pictures.md`; captures `picture_dialog` here, `picture_dpi`,
  `picture_routes`, `picture_marks`, `picture_bands` and `picture_edges` in xlio); the size,
  place and mark are Excel's.

- **A WMF on Windows is sized by its own inches.** Excel for Windows sizes it through the
  screen's reported resolution, which differs between machines (capture `windows/wmf_sweep.tsv`).

- **A number format given to an axis is written as given.** Excel stores a format in its own spelling,
  `d-mmm` as `d\-mmm` (capture `chart_axis_more`, both platforms); xlcraft writes the text the call gives,
  as it writes a cell's format. A format given in Excel's spelling gives Excel's part.

- **A replacement that breaks a formula changes nothing.** Excel's Replace All has changed the cells before it
  when it stops at such a formula (`region_edits`, `replace_comma`, both platforms); `Sheet.replace_all` refuses the
  whole (`replace.formula`).
- **Under Spain's and Mexico's settings** (`region_edits_es`, `region_edits_mx`, `region_more`):
  - A comparison typed as `2.5` in Spain, a text there, hides every number in Excel until the filter is reapplied;
    xlcraft filters by what the file then says, two and a half (`box_gt_point` on Windows, `om_gt` on the Mac).
  - Excel for Mac takes `1.5` typed for an inline list's item `1.5` in Spain, stores the number and refuses `1,5`;
    xlcraft takes both, and stores `1.5` as the text it is there (`checked`).
  - A time's `p. m.` holds a narrow space on the Mac: a fitted column is one pixel narrower than Excel's
    (`fit`).
  - `A1.A2` in a formula is a field of a data type in Excel (`#FIELD!`), and a name to xlcraft (`#NAME?`;
    `replace_comma` in Mexico, both platforms).
- **A slicer's choice among groups of dates, in a file of another region or of the other platform's Excel:**
  - The refresh is refused (`pivot.slicer`) where the settings name the groups otherwise than the file and records would
    be lost with the choice: of months, days and hours where the names differ, between regions or between the platforms
    in one region (`Mrz` and `Mär`); and of the groups before and after the bounds, whose names hold the short date,
    where they were chosen and hold records. A blank date is a record of the group before, with automatic bounds too.
    Of months Excel keeps the choice (`region_more`, `slicer_months`, both platforms); what it does with days, hours and
    the groups at the ends is not captured. Opened with the settings of the region and the platform that saved the file,
    the table is refreshed and the choice kept. A file whose names are those the settings give is never refused so.
  - A slicer over groups of several days (`05.01.2026 - 11.01.2026`) is refused (`pivot.slicer`) except in en-US for
    Windows, whose dates xlio writes its groups by; not captured.
- **A cell a calculated column makes** beside a column of dates takes their format; in Excel it is General
  (`region_more`, `table_formula`, both platforms; without a region's settings too).
- **A label filter's text that reads as a value in en-US** (`50%`, `1/5/2024`, `12:00`), given to a comparison over texts
  or dates in another region, is written as the refresh of Excel writes it, that value; the dialog writes it as typed
  until then (`region_labels`, `digits_10`, `dated_4`, `dated_7`, `dated_8`, `dated_10` and `mixed_4`, both platforms). `1/2` on the Mac is a half, as to
  a refresh, where the dialog takes it for 2 January (`plain_15`). "Equals" by a text matches the text shown, where Windows' dialog
  compares a number typed (`plain_1`).
- **On the Mac, a label filter that puts texts in order is refused** (`pivot.filter`) where the order rests on a sign or a
  letter whose place in Excel for Mac's comparisons is not known to xlrecalc: two signs met (`1.234,5` typed for "greater
  than" over numbers in Germany, `region_labels`, `plain_12`), or a name with `ñ` in the field (`nz` for "greater than" in
  Spain, `region_more`, `label_gtname`). Excel applies both.
