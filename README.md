# VBA-CSV
Fast and convenient CSV reading and writing for VBA (Excel, Word, PowerPoint) and Excel spreadsheets, inspired by R's [fread](https://www.rdocumentation.org/packages/data.table/versions/1.14.0/topics/fread), and [Julia](https://julialang.org/)'s [CSV.jl](https://csv.juliadata.org/stable/).

If you like this code please give it a star. I like stars.

# Contents  
[Installation](#installation)  
[Acknowledgements](#acknowledgements)  
[Examples](#examples)  
[Documentation](#documentation)  
&nbsp;&nbsp;&nbsp;&nbsp;[CSVRead](#csvread)  
&nbsp;&nbsp;&nbsp;&nbsp;[CSVWrite](#csvwrite)  
[Errors](#errors)  
[Testing](#testing)  
[Notes](#notes)  
[Compatibility](#compatibility)  
[About](#about)  

# Installation
1. Download `modCSVReadWrite.bas` from the [latest release](https://github.com/PGS62/VBA-CSV/releases).
2. Import `modCSVReadWrite.bas` into your project (Open VBA Editor, `Alt + F11`; File > Import File).
3. Add three references (In VBA Editor Tools > References)
   * `Microsoft Scripting Runtime`  
   * `Microsoft VBScript Regular Expressions 5.5`  
   * `Microsoft ActiveX Data Objects 6.1 Library`  
   &nbsp;&nbsp;  
   
   <img src="https://user-images.githubusercontent.com/18028484/202697906-283c287f-9c8c-49cb-8818-cde58c1d9bb0.png" width=60% height=60%>

4. If you plan to call the functions from worksheet formulas then you might like to tell Excel's Function Wizard about them by adding calls to `RegisterCSVRead` and `RegisterCSVWrite` to the project's `Workbook_Open` event, which lives in the `ThisWorkbook` class module.
```vba
Private Sub Workbook_Open()
    RegisterCSVRead
    RegisterCSVWrite
End Sub
```
5. Alternatively (or in addition), install [Excel-DNA Intellisense](https://github.com/Excel-DNA/IntelliSense) and copy the worksheet `_Intellisense_` from `VBA-CSV-Intellisense.xlsx` (in the [latest release](https://github.com/PGS62/VBA-CSV/releases)) into the same workbook into which you copied `modCSVReadWrite`.

# Acknowledgements
I re-worked the parsing code of `CSVRead` after examining [sdkn104](https://github.com/sdkn104)'s code available [here](https://github.com/sdkn104/VBA-CSV); my approach is now similar to the one employed there, and the performance is similar too.

The documentation borrows freely from that of Julia's [CSV.jl](https://csv.juliadata.org/stable/), though sadly VBA is not capable of Julia's extremely high performance. <!--- More on performance [here](#performance). --> For testing `CSVRead`, I also use many of the test files that the authors of CSV.jl have created [here](https://github.com/JuliaData/CSV.jl/tree/main/test/testfiles).

# Examples

### Read from URL

[Rdatasets](https://vincentarelbundock.github.io/Rdatasets/) provides 1,752 csv files including one containing names of passengers on the Titanic, their sex, age and passenger class, and whether or not they survived the sinking. In this file, missing data is indicated by the two characters `NA`.

To see the data in a worksheet, enter this formula<sup>[1](#myfootnote1)</sup>:
`=CSVRead("https://vincentarelbundock.github.io/Rdatasets/csv/carData/TitanicSurvival.csv",TRUE,,,,,,,,,,,,,"NA",NA())`

![example3](images/CSVReadTitanic.gif)

To load the data into an array in VBA:
```vba
Sub Demo()
    Dim TitanicData
    TitanicData = CSVRead(FileName:="https://vincentarelbundock.github.io" & _
                  "/Rdatasets/csv/carData/TitanicSurvival.csv", _
                  ConvertTypes:=True, MissingStrings:="NA")
End Sub
```
### Write and Read "round-tripping"

In the GIF below, strings, numbers, dates and Booleans in the input `Data` range are written to file with the formula `=CSVWrite(A2:D8,"C:\Temp\Test.csv")` at cell F2, and the file is read back with the formula `=CSVRead(F2,TRUE)` at cell J2, so that the original types of the fields are recovered. The formula `=CSVRead(F2,,FALSE)` at H2 demonstrates how `CSVRead` can display the "raw" contents of a text file by passing `Delimiter` as `FALSE`. Refresh your browser (F5) to replay the GIF.

![CSVReadWrite](images/CSVReadWrite.gif)

-----------------------------
<a name="myfootnote1">Footnote 1</a>: Assumes you're using Excel 365 or Excel 2021 with [dynamic array formulas](https://support.microsoft.com/en-us/office/dynamic-array-formulas-and-spilled-array-behavior-205c6b06-03ba-4151-89a1-87a7eb36e531). If you're using an older version of Excel, [this page](https://support.microsoft.com/en-us/office/create-an-array-formula-e43e12e0-afc6-4a12-bc7f-48361075954d) explains how to enter a formula that returns an array.

# Documentation
#### _CSVRead_
Returns the contents of a CSV file, a file at a URL, or a string of CSV text, as an array.
```vba
Public Function CSVRead(ByVal FileName As String, Optional ByVal ConvertTypes As Variant = False, _
          Optional ByVal Delimiter As Variant, Optional ByVal IgnoreRepeated As Boolean, _
          Optional ByVal DateFormat As String = "Y-M-D", Optional ByVal Comment As String, _
          Optional ByVal IgnoreEmptyLines As Boolean, Optional ByVal HeaderRowNum As Long, _
          Optional ByVal SkipToRow As Long, Optional ByVal SkipToCol As Variant = 1, _
          Optional ByVal NumRows As Long, Optional ByVal NumCols As Variant = 0, _
          Optional ByVal TrueStrings As Variant, Optional ByVal FalseStrings As Variant, _
          Optional ByVal MissingStrings As Variant, Optional ByVal ShowMissingsAs As Variant, _
          Optional ByVal Encoding As Variant, Optional ByVal DecimalSeparator As String, _
          Optional ByRef HeaderRow As Variant) As Variant
```

|Argument|Description|
|:-------|:----------|
|`FileName`|The full name of the file, including the path; or the URL of a file (`http://` or `https://`); or a string of CSV text.|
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
|`ShowMissingsAs`|The value returned for missing fields: empty fields, fields that match `MissingStrings`, and the padding added for short lines or when `NumRows` or `NumCols` exceed the file's size. Defaults to Empty; the empty string or `#N/A` are common alternatives.|
|`Encoding`|`ASCII`, `ANSI`, `UTF-8` or `UTF-16`. `ANSI` means the Windows ANSI code page, which `CSVWrite` also uses: [`Windows-1252`](https://en.wikipedia.org/wiki/Windows-1252) on Western-locale PCs. Usually best omitted: `CSVRead` recognises UTF-8 and UTF-16 files by their byte order mark and otherwise assumes ANSI. Give `UTF-8` or `UTF-16` for a file in that encoding that has no byte order mark.|
|`DecimalSeparator`|The character used as the decimal point in the file's numbers, such as a comma in `3,14`. Defaults to the Windows regional setting. When it is a comma, comma is not considered when detecting the `Delimiter`.|
|`HeaderRow`|For use from VBA only: a variable passed by reference that receives the header row (row `HeaderRowNum`), trimmed and unquoted but not type-converted. Set to Empty if `HeaderRowNum` is 0.|


[source](https://github.com/PGS62/VBA-CSV/blob/c318365294420006e60f6dca3ca264eab3b02904/vba/VBA-CSV.xlsm/modCSVReadWrite.bas#L53-L552)

#### _CSVWrite_
Writes `Data` to a CSV file, overwriting any existing file, and returns `FileName`; or, if `FileName` is omitted, returns `Data` as CSV text. If it fails, returns an error string starting with `#` and ending with `!`.
```vba
Public Function CSVWrite(ByVal Data As Variant, Optional ByVal FileName As String, _
          Optional ByVal QuoteAllStrings As Variant = True, Optional ByVal DateFormat As String = "YYYY-MM-DD", _
          Optional ByVal DateTimeFormat As String = "ISO", Optional ByVal Delimiter As String, _
          Optional ByVal Encoding As String = "ANSI", Optional ByVal EOL As String = vbNullString, _
          Optional TrueString As String = "True", Optional FalseString As String = "False") As String
```

|Argument|Description|
|:-------|:----------|
|`Data`|The data to write: an array, a range or a single value. Elements may be strings, numbers, dates, Booleans, Empty, Excel errors or Null (written as `NULL`). Errors are written with their English names, such as `#N/A`. A one-dimensional array is written as a single column.|
|`FileName`|The full name of the file to write, including the path. Any existing file is overwritten. If omitted, `CSVWrite` returns the CSV text instead of writing a file.|
|`QuoteAllStrings`|How strings are quoted. Other values (numbers, dates, Booleans and errors) are never quoted.<br/>1) `TRUE` (the default): every string is quoted.<br/>2) `FALSE`: only strings containing `Delimiter`, a double quote, a line feed or a carriage return are quoted.<br/>3) `"Raw"`: no string is quoted, and double quotes are not doubled, so the file may not be valid CSV.<br/><br/>With `TRUE` or `FALSE`, double quotes within strings are doubled.|
|`DateFormat`|The format for dates without a time, as a VBA `Format` string. Defaults to `yyyy-mm-dd`, which `ISO` also means. Dates with a time use `DateTimeFormat`.|
|`DateTimeFormat`|The format for dates with a time. Defaults to `ISO`, which writes `yyyy-mm-ddThh:mm:ss`, plus the milliseconds if they aren't zero, as in `2021-08-23T08:47:20.920`. `ISOZ` is the same, followed by the PC's offset from UTC at the time `CSVWrite` runs, such as `+01:00` for British summer time. That one offset is added to every date and time, and the times aren't converted. So if you write in July, a January time also gets `+01:00`, although Britain is then on UTC. Otherwise, a VBA `Format` string, such as `dd-mmm-yyyy hh:mm`. For fractions of a second, put `.0`, `.00` or `.000` after `ss`, as in `yyyy-mm-dd hh:mm:ss.000`. Those digits are written correctly, though VBA's own `Format` writes them as zeros.|
|`Delimiter`|The string that separates fields. Defaults to a comma, or to a semicolon where the Windows decimal separator is a comma. It may have several characters, but cannot start with a double quote, line feed or carriage return.<br/><br/>Numbers are written with the Windows decimal separator and are not quoted, so the delimiter cannot start with that separator.|
|`Encoding`|`ANSI` (the default); `UTF-8` or `UTF-16`, written with a byte order mark; or `UTF-8NOBOM` or `UTF-16NOBOM`, without one. With `ANSI`, `Data` must contain only characters in the system's ANSI code page (Windows-1252 on Western-locale PCs), or `CSVWrite` returns an error.|
|`EOL`|The line ending: `Windows` (CR LF), `Unix` (LF) or `Mac` (CR); `CRLF`, `LF`, `CR` or the characters themselves also work. Defaults to `Windows` when writing a file and `Unix` when returning text. Every line, including the last, ends with it.|
|`TrueString`|How `TRUE` is written. Defaults to `True`. It must not be empty, contain `Delimiter` or a line break, or look like a number or a date, and may contain double quotes only at its start and end.|
|`FalseString`|How `FALSE` is written. Defaults to `False`. It must not be empty, contain `Delimiter` or a line break, or look like a number or a date, and may contain double quotes only at its start and end.|


[source](https://github.com/PGS62/VBA-CSV/blob/c318365294420006e60f6dca3ca264eab3b02904/vba/VBA-CSV.xlsm/modCSVReadWrite.bas#L3481-L3670)

# Errors
You can call `CSVRead` and `CSVWrite` both from spreadsheets (best with Excel 365 and [dynamic array formulas](https://support.microsoft.com/en-us/office/dynamic-array-formulas-and-spilled-array-behavior-205c6b06-03ba-4151-89a1-87a7eb36e531)) and from VBA. When an error occurs, the functions return a string starting with `#` and ending with `!` which gives an explanation of what went wrong.

So, to get robust error handling from VBA, you should wrap calls to `CSVRead` and `CSVWrite` inside calls to a function `ThrowIfError`:
```vba
FileContents = ThrowIfError(CSVRead("c:\path\filename.csv"))
```
[source](https://github.com/PGS62/VBA-CSV/blob/0dd19a63aa25f0fc1bad6e0aff8aaf0e5bcb249a/vba/VBA-CSV.xlsm/modCSVReadWrite.bas#L3481-L3670)

An alternative approach is to change the constant `m_ErrorStyle` (at the top of module `modCSVRead`) from , `es_ReturnString` to `es_RaiseError`, but in that case calls from spreadsheet formulas will return `#VALUE!` if any error happens, with no description provided.

# Testing
`CSVRead` is tested prior to release against a large collection of [test files](https://github.com/PGS62/VBA-CSV/tree/main/testfiles) with comparisons carried out between expected and observed results. You can look at the test code [here](https://github.com/PGS62/VBA-CSV/blob/main/vba/VBA-CSV.xlsm/modCSVTest.bas), or run it yourself if you download and unzip the source code from the [latest version](https://github.com/PGS62/VBA-CSV/releases), open the workbook VBA-CSV.xlsm from the workbooks folder, and click the "Run Tests" button on the "Tests" worksheet. The tests cover almost 100% of the code in modCSVReadWrite.bas.

<!---
# Alternatives
Other CSV parsers are available for VBA:  
https://github.com/ws-garcia/VBA-CSV-interface  
https://github.com/sdkn104/VBA-CSV  
https://github.com/Senipah/VBA-Better-Array (method [FromCSVFile](https://senipah.github.io/VBA-Better-Array/api/methods/FromCSVFile.html))  
https://github.com/pchemguy/CSVParser  
-->

# Notes
### Line endings
`CSVRead` automatically detects a file's line endings, whether they be Windows (`CRLF`), Unix (`LF`) or (pre-OSX) Mac (`CR`). Files with mixed line-endings are handled by taking any instance of either `CRLF`, `CR` or `LF` (outside quoted regions) to indicate a line ending.

### Fractional seconds in dates and times
During type conversion, `CSVRead` accepts dates and times where the number of seconds includes a decimal fraction. For example the time`10:13:20.500` is half a second later than the time `10:13:20`. This contrasts with the VBA function [`CDate`](https://docs.microsoft.com/en-us/office/vba/language/concepts/getting-started/type-conversion-functions) where executing
`CDate("10:13:20.500")` results in an error.

### Two-digit years
If you use `CSVRead` to parse files that represent dates with only two digits for the year then you might wish to change the values of two constants in
`modCSVReadWrite` that determine how such dates are interpreted:
```vba
'The two constants below set the range of years to which date strings with two-digit years are converted.
Private Const m_2DigitYearIsFrom As Long = 1930
Private Const m_2DigitYearIsTo As Long = 2029
```

### Array lower bounds
The return from `CSVRead` is an array with lower bounds of one. If you prefer array lower bounds to be zero, then edit the constant `m_LBound` (at the top of `modCSVReadWrite.bas`) to be 0 rather than 1.  
[source](https://github.com/PGS62/VBA-CSV/blob/f9cabb4f2038fdf79ded33e872d5f886fb9f0a72/src/modCSVReadWrite.bas#L44-L45)

### Excel limits on string length
There is a [limit](https://support.microsoft.com/en-us/office/excel-specifications-and-limits-1672b34d-7043-467e-8e27-269d656771c3) on the total number of characters that an Excel cell can contain of 32,767. Therefore, when `CSVWrite` is called from a worksheet formula with the `FileName` argument omitted, the function will return an error string if the return would otherwise be longer than 32,767 characters. Similarly `CSVRead`, when called from a worksheet formula, will return an error string if any individual field to be returned is longer than 32,767.

<!---
# Performance
On a test machine<sup>[3](#myfootnote3)</sup> `CSVRead` parses files at speeds of up to 14Mb per second, so a 140Mb file might take 10 seconds to parse. However, parse time is determined by factors such as the number of rows, number of columns, field length and contents, and the arguments to `CSVRead`, such as whether type conversion is to be carried out.

The workbook VBA-CSV.xlsm in the workbooks folder includes [code](src/modCSVPerformance.bas) to benchmark `CSVRead` against the first two of the alternative CSV parsers mentioned above and also against [CSV.jl](https://csv.juliadata.org/stable/), a high-performance multi-threaded CSV parser written in [Julia](https://julialang.org/) (so not easily available from VBA). It generates plots of parse time as a function of number of rows, number of columns and field length.

The first plot shows the influence of the number of rows on parsing time. The files examined all had a single column of twenty-character fields with embedded line breaks. Take care interpreting the plot – both axes are on log scale. For the largest file plotted, CSVRead was about 10 times faster than ws_garcia and about 16 times slower than CSV.jl. In this case the file had 1,048,576 rows and was 27.3Mb in size, parse times were: CSVRead 5.2 seconds; ws_garcia 55.8 seconds; and CSV.jl 0.32 seconds.
![chart3](images/Chart_3_Time_v_Rows.jpg)

A second plot shows the influence of the number of columns on parsing time. The files examined all had eight rows and the number of columns varied from 1 to 8,192. All fields were an unquoted 16-character string. The code of ws_garcia can be seen to perform relatively badly on files with a very large number of columns. The largest file in the test had 8,192 columns and was 1.1Mb in size. parse times were: CSVRead 0.13 seconds; ws_garcia 64.4 seconds; and CSV.jl 0.08 seconds.
![chart5](images/Chart_5_Time_v_Cols.jpg)

A third plot shows the influence of field length on parsing time. The files examined all had 1,024 rows and eight columns. In each file, all fields were identical and were the character "x" repeated some number `L` times. `L` varied fom 1 in the first file to 16,384 in the last. This test shows ws_garcia performing best of the three VBA parsers for `L` between 64 and 2,048.
![chart6](images/Chart_6_Time_v_FieldLength.jpg)
    
The files used to generate the plots above each had every field identical. So, for a more realistic measure of comparative speed we studied the parse times for the 20 largest files provided in [Rdatasets](https://vincentarelbundock.github.io/Rdatasets/). The test code is in [modCSVTestRDatasets.bas](src/modCSVTestRDatasets.bas) of the workbook VBA-CSV.xlsm. Here are the results, which show `CSVRead` to have very similar speed to sdkn104, and to be about twice as fast as ws_garcia.

|File Name|Size (Mb)|CSVRead<br/>parse time<br/>(seconds)|sdkn104<br/>parse time<br/>(seconds)|ws_garcia<br/>parse time<br/>(seconds)|
|---------|---------|-------------------|------------------|--------------------|
|military.csv|75.8|21.4|20.7|34.1|
|Birthdays.csv|17|5.9|6|10.3|
|wvs_justifbribe.csv|13.9|4.1|4.2|8.2|
|flights.csv|36.7|12|12.7|32.9|
|wvs_immig.csv|12.5|4.1|4.3|7.4|
|Fertility.csv|13.1|4.4|4.7|9.2|
|avandia.csv|6.8|1.7|1.8|2.4|
|AthleteGrad.csv|7|1.6|1.7|2.9|
|mortgages.csv|7.4|2.2|2.3|4.4|
|mammogram.csv|2.2|0.7|0.7|1.1|
|InstEval.csv|3|1|1.1|2|
|gss_abortion.csv|5.4|1.8|1.9|5.2|
|TV16.csv|7.5|2.1|2.1|6.1|
|gss_wages.csv|6|1.4|1.4|2.6|
|CPSSW8.csv|2.6|0.7|0.7|1.1|
|eq_passengercars.csv|7.2|1|1|1.4|
|movies.csv|6.1|2|2.1|7.3|
|diamonds.csv|3.2|1|1.1|2.2|
|gov_transfers_density.csv|1.1|0.3|0.3|0.5|
|seattlepets.csv|4.1|0.9|1|1.4|
|**Total**|**238.6**|**70.4**|**71.6**|**142.8**|

In summary, the performance tests show:
- `CSVRead` and `sdkn104` have very similar parse times.
- `CSVRead` is generally (but not always) faster than `ws_garcia`.
- For realistic structures of input files, such as those provided by Rdatasets, `CSVRead` is about twice as fast as `ws_garcia`. 
- All three VBA parsers are much slower than a parser written in a compiled language such as Julia. If your data files are of GB size, then VBA and Excel might be the wrong tool for the job.
-->

--------------------------------
<!---
<a name="myfootnote3">Footnote 3</a>: Surface Book 2, Intel(R) Core(TM) i7-8650U CPU @ 1.90GHz 2.11 GHz, 16GB RAM
-->

# Compatibility
VBA-CSV works on Windows, but not on Mac, iOS or Android. The host application must be either Excel, Word or PowerPoint. It has been tested on modern (Microsoft 365) versions of these applications, both 64-bit and 32-bit, and on Excel 2013, 32 bit. It _should_ work on all other Office versions (2007 or later) but has not been tested on them. 

# About
Author: Philip Swannell  
Licence: MIT  
[![Github All Releases](https://img.shields.io/github/downloads/PGS62/VBA-CSV/total.svg)]()


