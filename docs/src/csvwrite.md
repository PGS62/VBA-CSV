# CSVWrite
Writes `Data` to a CSV file, overwriting any existing file, and returns `FileName`; or, if `FileName` is omitted, returns `Data` as CSV text. If it fails, returns an error string starting with `#` and ending with `!`.

```
CSVWrite([Data], [FileName], [QuoteAllStrings], [DateFormat], [DateTimeFormat], [Delimiter],
         [Encoding], [EOL], [TrueString], [FalseString])
```

|Argument|Description|
|:-------|:----------|
|`Data`|The data to write: an array, a range or a single value. Elements may be strings, numbers, dates, Booleans, Empty, Excel errors or Null (written as `NULL`). Errors are written with their English names, such as `#N/A`. A one-dimensional array is written as a single column. Call `CSVWrite` with no arguments to see which version you have (the add-in or the VBA module, and its version number) and the address of this documentation.|
|`FileName`|The full name of the file to write, including the path. Any existing file is overwritten. If omitted, `CSVWrite` returns the CSV text instead of writing a file.|
|`QuoteAllStrings`|How strings are quoted. Other values (numbers, dates, Booleans and errors) are never quoted.<br/>1) `TRUE` (the default): every string is quoted.<br/>2) `FALSE`: only strings containing `Delimiter`, a double quote, a line feed or a carriage return are quoted.<br/>3) `"Raw"`: no string is quoted, and double quotes are not doubled, so the file may not be valid CSV.<br/><br/>With `TRUE` or `FALSE`, double quotes within strings are doubled.|
|`DateFormat`|The format for dates without a time, as a VBA `Format` string. Defaults to `yyyy-mm-dd`, which `ISO` also means. Dates with a time use `DateTimeFormat`.|
|`DateTimeFormat`|The format for dates with a time. Defaults to `ISO`, which writes `yyyy-mm-ddThh:mm:ss`, plus the milliseconds if they aren't zero, as in `2021-08-23T08:47:20.920`. `ISOZ` is the same, followed by the PC's offset from UTC at the time `CSVWrite` runs, such as `+01:00` for British summer time. That one offset is added to every date and time, and the times aren't converted. So if you write in July, a January time also gets `+01:00`, although Britain is then on UTC. Otherwise, a VBA `Format` string, such as `dd-mmm-yyyy hh:mm`. For fractions of a second, put `.0`, `.00` or `.000` after `ss`, as in `yyyy-mm-dd hh:mm:ss.000`. Those digits are written correctly, though VBA's own `Format` writes them as zeros.|
|`Delimiter`|The string that separates fields. Defaults to a comma, or to a semicolon where the Windows decimal separator is a comma. It may have several characters, but cannot start with a double quote, line feed or carriage return.<br/><br/>Numbers are written with the Windows decimal separator and are not quoted, so the delimiter cannot start with that separator.|
|`Encoding`|`ANSI` (the default); `UTF-8` or `UTF-16`, written with a byte order mark; or `UTF-8NOBOM` or `UTF-16NOBOM`, without one. With `ANSI`, `Data` must contain only characters in the system's ANSI code page (Windows-1252 on Western-locale PCs), or `CSVWrite` returns an error.|
|`EOL`|The line ending: `Windows` (CR LF), `Unix` (LF) or `Mac` (CR); `CRLF`, `LF`, `CR` or the characters themselves also work. Defaults to `Windows` when writing a file and `Unix` when returning text. Every line, including the last, ends with it.|
|`TrueString`|How `TRUE` is written. Defaults to `True`. It must not be empty, contain `Delimiter` or a line break, or look like a number or a date, and may contain double quotes only at its start and end.|
|`FalseString`|How `FALSE` is written. Defaults to `False`. It must not be empty, contain `Delimiter` or a line break, or look like a number or a date, and may contain double quotes only at its start and end.|

## Declaration in VBA

```vba
Public Function CSVWrite(Optional ByVal Data As Variant, Optional ByVal FileName As Variant = "", _
          Optional ByVal QuoteAllStrings As Variant = True, Optional ByVal DateFormat As Variant = "YYYY-MM-DD", _
          Optional ByVal DateTimeFormat As Variant = "ISO", Optional ByVal Delimiter As Variant = "", _
          Optional ByVal Encoding As Variant = "ANSI", Optional ByVal EOL As Variant = "", _
          Optional ByVal TrueString As Variant = "True", Optional ByVal FalseString As Variant = "False") As String
```

Source: [VBA](https://github.com/PGS62/VBA-CSV/blob/main/vba/VBA-CSV.xlsm/VBA/modCSVReadWrite.bas) · [C#](https://github.com/PGS62/VBA-CSV/blob/main/dotnet-addin/CSVReadWrite.AddIn/src/Core/CsvWrite.cs)
