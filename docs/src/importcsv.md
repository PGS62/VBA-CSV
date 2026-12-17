# CSVRead or IMPORTCSV

In 2026 Excel added `IMPORTCSV`, its own function for reading a CSV file into a worksheet. This page compares it with `CSVRead`. For speed, see [Performance](performance.md): on large files the add-in's `CSVRead` is about four times as fast as `IMPORTCSV`, while the VBA module's `CSVRead` and `IMPORTCSV` take about as long as each other.

`IMPORTCSV`'s great advantage is that it's built in: there's nothing to install and no macros to allow. `CSVRead`'s is control: `IMPORTCSV` takes few arguments and decides most things for itself, while `CSVRead`'s arguments let you decide. The table shows what we found when we tried `IMPORTCSV` on small test files, in Excel build 16.0.20625 with Windows' regional settings for the UK. `IMPORTCSV` was then a preview function, so it may change.

## Differences

| | `CSVRead` | `IMPORTCSV` |
|:--|:--|:--|
| Installing | The add-in must be installed on each PC that uses the workbook. Alternatively, the VBA module can go in the workbook, which must then be saved as `.xlsm`, and its users must allow macros. | Nothing to install. It's part of Excel, so a workbook that uses it works for anyone with a version of Excel that has it. |
| Delimiter | Any string, given as `Delimiter`, or guessed from the file. | Comma only. A semicolon-delimited file is returned as a single column, and a tab-delimited line of `1`, `2` and `3` came back as the date 1 February 2003. |
| Encoding | Recognises UTF-8 and UTF-16 files that have a byte order mark, and otherwise assumes ANSI; set `Encoding` for other files. | Assumes UTF-8, so in an ANSI file it drops characters such as `é` without warning. |
| Which fields are converted | Chosen with `ConvertTypes`, for the whole file or column by column. Quoted fields are left as text unless you ask. | Every field that looks like a number, date or Boolean, quoted or not. `"007"` becomes `7`, `"1-2"` becomes 1 February of the current year, and `50%` becomes `0.5`, with no way to keep them as text. |
| Numbers with a decimal comma | `DecimalSeparator` reads `1,5` as one and a half. | `"1,5"` came back as 15. `IMPORTCSV` has a `locale` argument, but every value we tried, including `"de-DE"` and `"en-US"`, gave `#VALUE!`. |
| Dates | In the format given by `DateFormat`, or ISO 8601. | In the formats of Windows' regional settings: `31/01/2024` became a date and `01/31/2024` stayed text. ISO 8601 dates, with or without a time, were read too. |
| Excel errors in the file, such as `#N/A` | Returned as error values if you ask (`ConvertTypes` `E`). | Left as text. |
| Booleans | `TrueStrings` and `FalseStrings` say what counts as `TRUE` and `FALSE`. | `TRUE` and `true` (and `FALSE` and `false`) only. |
| Missing values | Empty fields, and strings given as `MissingStrings`, are returned as `ShowMissingsAs`: in a formula, an empty string (`""`) by default, or perhaps `#N/A`. | Empty fields, and the padding for short lines, are empty strings (`""`). |
| Lines longer than the first | Returned in full; the result is as wide as the longest line. | The extra fields are lost: they become a single `#VALUE!` in the column after the first line's last. |
| Rows | `SkipToRow`, `NumRows`, plus `HeaderRowNum`, `Comment` and `IgnoreEmptyLines`. | `skip_rows` and `take_rows`, which can also count from the end of the file. |
| Columns | `SkipToCol` and `NumCols`, by number or by header. | All columns. |
| When something is wrong | An error message that says what, such as that the file was not found. | `#VALUE!`. |
| Formatting | You format the cells. | Dates and times are shown as dates and times, though the cells' number format is still General. |
| From VBA | Yes. | No. It isn't in `WorksheetFunction`, and `Application.Evaluate` returned `#VALUE!`. |
| Where it works | Excel for Windows: 64-bit for the add-in, 64-bit or 32-bit for the VBA module, which also works in Word and PowerPoint. | Excel for Microsoft 365, as a preview function in the Beta Channel at the time of writing. |

So text doesn't survive a round trip through `IMPORTCSV`. `CSVWrite` quotes every string, and `CSVRead(FileName, TRUE)` leaves quoted fields as text, so strings come back as strings. `IMPORTCSV` reads `"007"` as the number 7 and `"1-2"` as a date, so product codes, account numbers and the like can come back changed.

## When the file changes

`CSVRead` reads the file whenever Excel recalculates it, as for any other function. `IMPORTCSV` reads it again only when one of its arguments changes value, on Data > Refresh All (Ctrl+Alt+F5), on a full recalculation with Ctrl+Alt+Shift+F9, and when the workbook is opened. Recalculating with F9 or Ctrl+Alt+F9 isn't enough.

This matters when a worksheet writes a file and reads it back. Suppose that:

- A1 holds `=CSVWrite(RANDARRAY(100,1),"c:\temp\test.csv")`, which writes the file afresh at each recalculation and returns its name;
- B1 holds `=CSVRead(A1)`;
- C1 holds `=IMPORTCSV(A1)`.

Then each recalculation gives new numbers in column B, but column C keeps the numbers it read the first time, because the file's name in A1 hasn't changed.
