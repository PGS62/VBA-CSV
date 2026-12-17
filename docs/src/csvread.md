# CSVRead
Returns the contents of a CSV file, a file at a URL, or a string of CSV text, as an array.

```
CSVRead([FileName], [ConvertTypes], [Delimiter], [IgnoreRepeated], [DateFormat], [Comment],
        [IgnoreEmptyLines], [HeaderRowNum], [SkipToRow], [SkipToCol], [NumRows], [NumCols],
        [TrueStrings], [FalseStrings], [MissingStrings], [ShowMissingsAs], [Encoding],
        [DecimalSeparator], [HeaderRow])
```

|Argument|Description|
|:-------|:----------|
|`FileName`|The full name of the file, including the path; or the URL of a file (`http://` or `https://`); or a string of CSV text. Call `CSVRead` with no arguments to see which version you have (the add-in or the VBA module, and its version number) and the address of this documentation.|
|`ConvertTypes`|Which fields to convert from strings to numbers, dates, Booleans or errors. Give a string of letters from `NDBETQK`, in any order:<br/>1) `N` numbers, returned as Doubles.<br/>2) `D` dates that match `DateFormat`, returned as Dates.<br/>3) `B` fields that match `TrueStrings` or `FalseStrings`, returned as Booleans.<br/>4) `E` Excel errors, such as `#N/A` and `#VALUE!`, returned as error values.<br/>5) `T` leading and trailing spaces trimmed (spaces inside quotes are kept).<br/>6) `Q` quoted fields converted too (otherwise only unquoted fields are). Needs at least one of `NDBE`.<br/>7) `K` quoted fields returned with their quotes. Cannot be combined with `Q`.<br/><br/>`TRUE` means `NDB`; `FALSE` (the default) means no conversion.<br/><br/>To convert columns differently, give an array or range with two columns (or two rows): columns on the left (or top) and letters on the right (or bottom). Identify each column by number, by header (this needs `HeaderRowNum`), or as 0 for all other columns. From VBA, an array of pairs also works: `Array(Array(0,"N"),Array(3,""),Array("Phone",""))` converts numbers in every column except column 3 and the column headed "Phone".|
|`Delimiter`|The string that separates fields. It may have several characters, but cannot start with a double quote, line feed or carriage return.<br/><br/>If omitted, the delimiter is the first comma, tab, semicolon, colon or pipe found outside quotes in the first 10,000 characters, skipping the `DecimalSeparator` and any colons in a date-with-time first field. If there is none, it is comma, or semicolon if `DecimalSeparator` is a comma.<br/><br/>Enter `FALSE` to read the file as plain text, as a text editor shows it: one line per element, split at every line break, inside quotes or not.|
|`IgnoreRepeated`|If `TRUE`, delimiters at the start or end of a line, or straight after another delimiter, are ignored. Useful for fixed-width files padded with delimiters. Defaults to `FALSE`.|
|`DateFormat`|The format of dates in the file, used by `ConvertTypes` `D`: `Y-M-D` (the default), `D-M-Y` or `M-D-Y`, with `-`, `/` or a space between the parts (letters may be repeated, as in `DD/MM/YYYY`). Dates may include a time.<br/><br/>Alternatively, `ISO` converts ISO 8601 dates-with-time without a time zone, such as `2021-08-26T09:11:30`, and `ISOZ` those with one, such as `2021-08-26T13:11:30+05:00`, returned in UTC.|
|`Comment`|Lines that start with this string are skipped.|
|`IgnoreEmptyLines`|If `TRUE`, empty lines are skipped. If `FALSE` (the default), each empty line gives a row of `ShowMissingsAs` values.|
|`HeaderRowNum`|The row that contains headers, or 0 (the default) if there are none. Header fields are trimmed but never type-converted.<br/><br/>By default `SkipToRow` is the row after `HeaderRowNum`, so the header row is not returned; from VBA, it is available through `HeaderRow`. If `SkipToRow` equals `HeaderRowNum`, the header row is the first row of the return.<br/><br/>`ConvertTypes` can identify columns by header only if `HeaderRowNum` is set.|
|`SkipToRow`|The first row of the file to return. Defaults to `HeaderRowNum` + 1, which is row 1 if there is no header row. Rows are counted after skipping lines removed by `Comment` or `IgnoreEmptyLines`; `HeaderRowNum` is counted the same way.|
|`SkipToCol`|The first column to return: a number, or a string matching a header (in row `HeaderRowNum`, or row 1 if `HeaderRowNum` is 0). Defaults to 1.|
|`NumRows`|The number of rows to return. If omitted or 0, all rows from `SkipToRow` to the end of the file are returned. If the file has fewer rows, the return is padded with `ShowMissingsAs`.|
|`NumCols`|The number of columns to return, or a string matching a header (as for `SkipToCol`) to return columns up to that one. If omitted or 0, all columns from `SkipToCol` are returned. If the file has fewer columns, the return is padded with `ShowMissingsAs`.|
|`TrueStrings`|The strings that represent `TRUE` in the file: a string, an array or a range. A string with commas, such as `"Yes,Y"`, gives several. Defaults to `TRUE`, `True` and `true`. Allowed only when `ConvertTypes` includes `B`.|
|`FalseStrings`|The strings that represent `FALSE` in the file: a string, an array or a range. A string with commas, such as `"No,N"`, gives several. Defaults to `FALSE`, `False` and `false`. Allowed only when `ConvertTypes` includes `B`.|
|`MissingStrings`|The strings that represent missing values in the file, given as for `TrueStrings`. Fields that match them are returned as `ShowMissingsAs`, as are empty fields.|
|`ShowMissingsAs`|The value returned for missing fields: empty fields, fields that match `MissingStrings`, and the padding added for short lines or when `NumRows` or `NumCols` exceed the file's size. In a worksheet formula it defaults to the empty string; from VBA it defaults to Empty. `#N/A` is a common alternative.|
|`Encoding`|`ASCII`, `ANSI`, `UTF-8` or `UTF-16`. `ANSI` means the Windows ANSI code page, which `CSVWrite` also uses: [`Windows-1252`](https://en.wikipedia.org/wiki/Windows-1252) on Western-locale PCs. Usually best omitted: `CSVRead` recognises UTF-8 and UTF-16 files by their byte order mark and otherwise assumes ANSI. Give `UTF-8` or `UTF-16` for a file in that encoding that has no byte order mark.|
|`DecimalSeparator`|The character used as the decimal point in the file's numbers, such as a comma in `3,14`. Defaults to the Windows regional setting. When it is a comma, comma is not considered when detecting the `Delimiter`.|
|`HeaderRow`|For use from VBA only (the add-in's worksheet function doesn't have this argument): a variable passed by reference that receives the header row (row `HeaderRowNum`), trimmed and unquoted but not type-converted. Set to Empty if `HeaderRowNum` is 0.|

## Declaration in VBA

```vba
Public Function CSVRead(Optional ByVal FileName As Variant, Optional ByVal ConvertTypes As Variant = False, _
          Optional ByVal Delimiter As Variant, Optional ByVal IgnoreRepeated As Variant = False, _
          Optional ByVal DateFormat As Variant = "Y-M-D", Optional ByVal Comment As Variant = "", _
          Optional ByVal IgnoreEmptyLines As Variant = False, Optional ByVal HeaderRowNum As Variant = 0, _
          Optional ByVal SkipToRow As Variant = 0, Optional ByVal SkipToCol As Variant = 1, _
          Optional ByVal NumRows As Variant = 0, Optional ByVal NumCols As Variant = 0, _
          Optional ByVal TrueStrings As Variant, Optional ByVal FalseStrings As Variant, _
          Optional ByVal MissingStrings As Variant, Optional ByVal ShowMissingsAs As Variant, _
          Optional ByVal Encoding As Variant, Optional ByVal DecimalSeparator As Variant = "", _
          Optional ByRef HeaderRow As Variant) As Variant
```

Source: [VBA](https://github.com/PGS62/VBA-CSV/blob/main/vba/VBA-CSV.xlsm/VBA/modCSVReadWrite.bas) · [C#](https://github.com/PGS62/VBA-CSV/blob/main/dotnet-addin/CSVReadWrite.AddIn/src/Core/CsvRead.cs)
