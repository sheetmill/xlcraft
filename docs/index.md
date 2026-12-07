# xlcraft

xlcraft edits existing xlsx files through Python calls, as Excel makes the same edits: references
move as Excel moves them, formats are added and reused as Excel adds them, everything an edit
does not concern stays as it was, and formula results are recomputed. It is pure Python, built on
[xlio](https://github.com/sheetmill/xlio) (the file's parts),
[xlrecalc](https://github.com/sheetmill/xlrecalc) (formulas and recalculation) and
[xlformat](https://github.com/sheetmill/xlformat) (formatted values, widths and heights).

**Status: alpha.** The API below is built, except named cell styles (`apply_style`),
which raise `NotImplementedError`. {doc}`keeping` states what an edit keeps of the file.

```python
import xlcraft
from xlcraft import Font

with xlcraft.open("q3-sales.xlsx") as workbook:
    data = workbook["Data"]
    data.insert_rows(8)
    data.set_values("A8", [["West", 1200, 1350, 1410]])
    data.set_formula("E8", "=SUM(B8:D8)")
    data.format("A1:E1", font=Font(bold=True))
    workbook.rename_sheet("Data", "Sales data")
    workbook.save("q3-sales-final.xlsx")
```

```{toctree}
:maxdepth: 2

api
keeping
frames
pictures
changelog
```
