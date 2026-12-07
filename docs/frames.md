# Data frames

{meth}`xlcraft.Workbook.write_dataframe` writes a pandas or Polars data frame into a workbook,
with the cells pandas' `DataFrame.to_excel` would write. Everything else in the workbook is
kept ({doc}`keeping`). pandas' own append mode (`ExcelWriter(mode="a")`) rewrites the whole
file through openpyxl, and
[its documentation](https://pandas.pydata.org/docs/reference/api/pandas.ExcelWriter.html) warns
that what the engine cannot represent "is silently lost".

```python
import pandas as pd
import xlcraft

frame = pd.DataFrame({"Region": ["West", "East"], "Sales": [1200, 1350]})
with xlcraft.open("report.xlsx") as workbook:
    workbook.write_dataframe(frame, "Data", if_sheet_exists="replace", index=False)
    workbook.save()
```

{meth}`xlcraft.Sheet.write_dataframe` writes one at a given cell of a sheet.

## The same cells as pandas

The cells are those pandas 3.1 writes, and the tests compare them with pandas' own output cell
by cell:

- the header row is unstyled: the index's name (or `index_label`) over the index, then the
  column labels;
- a missing value (`None`, `NaN`, `NaT`, `NA`) is `na_rep`, empty by default;
- an infinity is `inf_rep` (`inf`) or `-inf`;
- a date takes the format `YYYY-MM-DD`, a date and time `YYYY-MM-DD HH:MM:SS`, and a duration is
  its days under the format `0`;
- a time, a category and any other value is its text.

`startrow`, `startcol`, `index`, `header`, `na_rep`, `inf_rep`, `index_label` and `columns`
mean what they mean in `to_excel`. A frame is read through its own public methods; neither
pandas nor Polars is imported by xlcraft. A Polars frame has no index.

## Where xlcraft differs from pandas

- **A text starting with `=` stays a text**, as {meth}`xlcraft.Sheet.set` stores it. pandas'
  writers store it as a formula, so data in a frame can turn into live formulas (formula
  injection). Write formulas with {meth}`xlcraft.Sheet.set_formula`.
- **`if_sheet_exists="replace"` clears the sheet in place**, as Excel's Clear All does. pandas
  deletes the sheet and adds another; in Excel, deleting a sheet turns the formulas that name it
  into `#REF!`, while xlcraft keeps the sheet, so those formulas keep working.
- **A new sheet goes after the last one and does not become active**, as pandas adds it.
  `if_sheet_exists="new"` names it as pandas' openpyxl engine does (`Data1`).

## Not taken

- `float_format`: it rounds the stored numbers. To show fewer digits, give the cells a number
  format with {meth}`xlcraft.Sheet.format`, which keeps the value.
- A frame with several levels of columns or index, which pandas writes with merged cells, is
  refused (`frame.multi_index`); so `merge_cells` is not taken either.
- `freeze_panes` and `autofilter` wait for the file layer to write a sheet's panes and filter as
  Excel writes them.
