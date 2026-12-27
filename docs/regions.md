# Working under another region's settings

Excel reads what a person types, and shows numbers, dates and money, by the regional settings of the
computer it runs on. xlcraft does too when it is told which: `regional_settings=` on `xlcraft.open` and
`xlcraft.new` takes an `xlformat.RegionalSettings`. Without it, everything is as in the United States.
The computer's own settings are never read unless you ask for them, so a script gives the same file on
every machine.

```python
import xlcraft
from xlformat import RegionalSettings

with xlcraft.new(regional_settings=RegionalSettings("de-DE")) as workbook:
    sheet = workbook["Sheet1"]
    sheet.enter("A1", "1.234,50 €")
    sheet.enter("A2", "24.12.2026")
    sheet.cells("A1:A2")[0][0].text     # '1.234,50 €'
    workbook.save("rechnung.xlsx")
```

`RegionalSettings("de-DE")` is Germany as each platform's Excel has it; a field given beside it differs
(`RegionalSettings("de-DE", currency="CHF")`), and `RegionalSettings.from_system()` reads this
computer's settings. `workbook.regional_settings` tells which settings an open workbook follows, with every
field filled in: `workbook.regional_settings.list_separator` is `;` here.

## What follows the region, and what doesn't

| By the region, as a person at that computer | The same in every region |
|---|---|
| `enter`, `enter_values`, `write_text`: a text typed or pasted | `set`, `set_values`: a value as given |
| `find_all`, `replace_all`: what is looked for, and what replaces it | `set_formula`, and a rule's or a name's formula: in English, with `.` and `,` |
| a filter's texts (`filters.Compare("greater_than", "2,5")`) | a filter's numbers (`filters.Compare("greater_than", 2.5)`) |
| the texts read (`CellView.text`, `read_text`), fitted widths, charts' cached labels | `CellView.value`, `CellView.formula` |
| results that are texts (`=A1&""`, `TEXT`, `FIXED`), once recalculated | number formats given to `format`, in English letters (`"yyyy-mm-dd"`) |
| the order of texts, in a sort and in a filter (`ñ` after `n` in Spanish) | the first day of a filter's "this week", a Sunday |
| a pivot table's groups of dates (`Mai`, `07. Jan`, the hour `13`), when it is made or refreshed | what the file stores: formulas, numbers and format codes |

## What to look out for

Each of these is what Excel does, without a warning.

- **`enter("1.5")` is the first of May.** A period separates the parts of a date in Germany, and one and a
  half is `1,5` (capture `region_edits`, both platforms). A program that has a number should give it to
  `set`, which takes `1.5` as 1.5 in every region.
- **A typed `=SUM(1,2)` becomes `=SUM(1.2)`,** which is 1.2 and not 3: the comma is the decimal separator,
  and `;` separates arguments (xlio's capture `region_keys_de`, both platforms). `set_formula` takes the
  English form whatever the region: `set_formula("A1", "=SUM(1,2)")` is 3.
- **An amount keeps its currency for everyone.** `5 €` typed under Germany's settings stores a format that
  names the euro and puts it after the number, and a reader in the United States sees `5 €`; `$5` stored in
  the United States stays dollars when it is read in Germany (xlio's captures `currency_ids_de` and
  `currency_ids_en`, both platforms). Only the separators are the reader's. And an amount typed over a cell
  that already has a currency format takes that cell's: `5 €` typed into a cell of dollars shows `$5`
  (capture `region_edits`).
- **A filter for an exact value belongs to the region it was made in.** "Equals 1.5" is saved as the text the
  cells show, `1,5` in Germany. Reapplied where 1.5 is shown as `1.5`, it finds nothing and hides every row.
  "Greater than" and the other comparisons are saved as numbers and work in every region (capture
  `region_edits`).
- **A pivot table's label filter may compare texts where you mean numbers.** Under Germany's settings
  `PivotFilter("label_greater_than", "1,5")` compares with one and a half only as Excel for Windows' dialog
  does: on a field whose items are numbers alone. Where one item is a text or a date, and in Excel for Mac on
  any field, `1,5` is a text, compared with the texts shown: -3 and `abc` come after it in Excel for Windows,
  and 15 lies between `0,5` and `2,5` (capture `region_labels`, both platforms). `PivotFilter("label_greater_than", 1.5)`
  compares numbers in every region. "Contains" and its kin match the text shown: a text as given, a number as
  the region shows it.
- **Texts computed earlier stay as they are.** The result of `=A2&A1`, stored in one region, is kept in another
  until something it reads changes, or the workbook is recalculated in full (capture `region_open`, both platforms).
- **A pivot table's months change their names at a refresh:** `May`, made in the United States, is `Mai`
  after a refresh under Germany's settings. An item hidden before stays hidden (capture `region_edits`).

## Where xlcraft still differs from Excel

Found by the captures under Germany's, Spain's and Mexico's settings; the evidence of each is under "Known deviations"
in [`CAPTURING.md`](https://github.com/sheetmill/xlcraft/blob/main/CAPTURING.md).

- **A comparison typed in another region's form:** `2.5` given to a filter's "greater than" in Spain is a text there, and
  Excel hides every number until the filter is reapplied. xlcraft filters by what the file then says, two and a half.
- **An inline list's number on the Mac:** in Spain, Excel for Mac takes `1.5` typed for a list's item `1.5`, stores the
  number and refuses `1,5`. xlcraft takes both, and stores `1.5` as the text it is there.
- **A slicer that chose among months, days or hours** which these settings name otherwise (`Mai`, `07. Jan`, `13`), in a
  file saved in another region: the refresh is refused (`pivot.slicer`), and nothing is changed. So it is for a file
  of the other platform's Excel where the two write a region's names differently (`Mrz` in Windows and `Mär` on the Mac);
  in the United States they are alike. Of months Excel keeps the choice; what it does with days and hours is not captured.
  Open the file with the settings of the region that saved it, `regional_settings=RegionalSettings("de-DE")` for `Mai`,
  and with its `platform=`: the refresh keeps the choice.
- **The groups before and after the bounds of a grouping by dates** have the short date in their names, `<3/1/2025` in
  Windows and `<3/1/25` on the Mac. Where a slicer chose one that holds records, a file from another region or from the
  other platform's Excel is refused in the same way, in the United States too. A blank date is a record of the group
  before, whether the bounds are stated or automatic. Without a record in them they refuse nothing:
  the refresh goes on, and a chosen one leaves the slicer's choice, so that records added to it later are left out until
  the slicer's buttons are chosen again.
- **A slicer over groups of several days** (`05.01.2026 - 11.01.2026`) is refused too (`pivot.slicer`), except
  under the United States' settings for Windows.
- **A pivot table's label filter** by a text that reads as a value in the United States (`50%`, `1/5/2024`), on a field
  that holds texts or dates: xlcraft writes the value, as Excel's refresh does, where its dialog writes the text. On
  the Mac, a comparison with some letters (`ñ`) and signs is refused (`pivot.filter`).
- **`A1.A2` in a formula** is a field of a data type to Excel (`#FIELD!`), and a name to xlcraft (`#NAME?`). Replacing `,`
  by `.` makes one of `SUM(A1,A2)`. This is so in every region.
- **A column fitted to times with `a. m.` and `p. m.` on the Mac** is a pixel narrower than Excel's.
