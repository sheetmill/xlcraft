# What an edit keeps

xlcraft edits a workbook part by part. It does not read the file into a model of its own and
write a new file from that model, so whatever it does not understand is not lost. This is what
an edit keeps, and what it changes.

## Parts an edit does not change

They are copied as stored, their compressed bytes included: charts, drawings, pictures, pivot
tables and their caches, form controls, embedded objects, the theme, extensions and any part
xlcraft knows nothing about. No part is dropped.

## Parts an edit changes

They are patched, not rewritten:

- **A sheet:** the cells the edit sets change. As Excel's save does, a row's `spans` hint is
  dropped when its cells change, `<dimension>` is kept current, and a row the edits leave with
  no cell and no attribute of its own is dropped. Every other element and attribute stays as
  written, including ones xlcraft does not know.
- **Shared strings:** a new text is appended, and the part's other entries keep their bytes. A
  workbook without the part gains it, with its relationship and content type.
- **Styles:** a new format is appended, and the records already there stay as they were.

## What every save changes

The modified time in `docProps/core.xml`, and the last author when `author=` is given, as
Excel's save writes them.

## What recalculation changes

With `save(recalculate="excel")`, the default, the cached values of the formulas it recomputes,
on any sheet. A formula it cannot compute keeps its value and is marked for Excel to recompute
when it opens the file. With `"off"`, the workbook asks Excel to recompute every formula when it
opens the file.

## Edits that move or rename

Rows, columns and cells inserted, deleted, copied or moved; sheets renamed, copied or deleted;
tables converted or renamed, and their columns renamed. These change every part that refers to
what they move or rename, as Excel does:

- formulas on every sheet and in defined names;
- conditional formats, data validation, notes, hyperlinks, drawings and charts;
- tables, pivot tables and their caches, and form controls;
- the sheet titles in `docProps/app.xml`.

After these edits, other than a table's, the calculation chain is dropped, and Excel rebuilds
it.

## What cannot be kept is refused

Some edits would have to change a part xlcraft does not rewrite yet: renaming a sheet a slicer,
query table or connection names, for example. Those edits raise
{class}`xlcraft.UnsupportedError` before anything changes, and the workbook stays as it was. An
edit Excel itself refuses raises {class}`xlcraft.RefusedError`, also before any change.

## Known deviations

Excel's save drops the shared strings and cell formats no cell uses any more, and renumbers the
rest. xlcraft keeps them, so the file holds a few records Excel would not, and reads the same.
The calculation chain is not rebuilt, a formula xlcraft cannot compute is left for Excel to
recompute, and the folder a file is saved to is never written. A picture Excel would store
resampled keeps its bytes ({doc}`pictures`). A new chart caches a series' name under a blank outer
name, and labels that are all empty texts, otherwise than Excel does, and an axis's number format is
written as given, where Excel stores its own spelling of it. A formula that fills a table's column
gives the cells it makes beside a column of dates the dates' format, where Excel leaves them General.
Each deviation is listed,
with its evidence, under "Known deviations" in
[`CAPTURING.md`](https://github.com/sheetmill/xlcraft/blob/main/CAPTURING.md).

## How it is tested

`tests/test_keeps.py` opens every workbook in the test captures (most saved by Excel on Windows
or the Mac, holding charts, drawings, pictures, pivot tables and caches, tables, notes, form
controls, an embedded workbook and a calculation chain). It saves each one unedited, and again
after each of four edits of one cell: a number, a text, a format and a formula. Every part but
those listed above must keep its stored bytes. In the edited sheet, everything but the edited
cell and the hints above must stay as it was.
