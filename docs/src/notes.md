# Notes
## Line endings
`CSVRead` automatically detects a file's line endings, whether they be Windows (`CRLF`), Unix (`LF`) or (pre-OSX) Mac (`CR`). Files with mixed line-endings are handled by taking any instance of either `CRLF`, `CR` or `LF` (outside quoted regions) to indicate a line ending.

## Fractional seconds in dates and times
During type conversion, `CSVRead` accepts dates and times where the number of seconds includes a decimal fraction. For example the time`10:13:20.500` is half a second later than the time `10:13:20`. This contrasts with the VBA function [`CDate`](https://docs.microsoft.com/en-us/office/vba/language/concepts/getting-started/type-conversion-functions) where executing
`CDate("10:13:20.500")` results in an error.

## Two-digit years
Avoid them if you can: write dates with four-digit years, and there is nothing to decide.

When `CSVRead` converts a date with a two-digit year, such as `26/08/21`, it reads 00 to 29 as 2000 to 2029, and 30 to 99 as 1930 to 1999. That is the same in the add-in and in the VBA module.

Only the VBA module lets you change this, by editing two constants at the top of `modCSVReadWrite`:
```vba
'The two constants below set the range of years to which date strings with two-digit years are converted.
Private Const m_2DigitYearIsFrom As Long = 1930
Private Const m_2DigitYearIsTo As Long = 2029
```
The add-in's range is fixed.

## Array lower bounds
Called from VBA, `CSVRead` returns an array with lower bounds of one, from the add-in and from the VBA module alike. (In a worksheet the question doesn't arise.)

Only the VBA module lets you change this: to have lower bounds of zero, edit the constant `m_LBound` at the top of `modCSVReadWrite` to be 0 rather than 1. The add-in's lower bounds are fixed at one.  
[source](https://github.com/PGS62/VBA-CSV/blob/main/vba/VBA-CSV.xlsm/VBA/modCSVReadWrite.bas)

## Excel limits on string length
There is a [limit](https://support.microsoft.com/en-us/office/excel-specifications-and-limits-1672b34d-7043-467e-8e27-269d656771c3) on the total number of characters that an Excel cell can contain of 32,767. Therefore, when `CSVWrite` is called from a worksheet formula with the `FileName` argument omitted, the function will return an error string if the return would otherwise be longer than 32,767 characters. Similarly `CSVRead`, when called from a worksheet formula, will return an error string if any individual field to be returned is longer than 32,767.
