# Changelog

## [v1.0.3] - 2026-12-17

### Changed

- **The add-in is installed from a zip again, as in 1.0.0 and 1.0.1, rather than with the setup program that 1.0.2 introduced.** Microsoft Defender flagged `CSVReadWrite-Setup-1.0.2.exe` as `Trojan:Win32/Bearfoos.B!ml`. That is a false positive: the `!ml` means a guess by Defender's machine-learning model, the files it installs are the same as in the zip and pass Defender's scan, and it is built reproducibly from the public source code. But Defender deletes the download, so the setup program has been withdrawn. To install, download `CSVReadWrite-<version>.zip`, extract it and double-click `Install.cmd`: see [Installing the C# add-in](https://pgs62.github.io/VBA-CSV/stable/install-addin/). This replaces an installation made with the 1.0.2 setup program. Otherwise 1.0.3 is the same as 1.0.2.

## [v1.0.2] - 2026-12-17

### Changed

- **In a worksheet formula, `CSVRead`'s `ShowMissingsAs` now defaults to an empty string instead of Empty.** Empty fields, and the padding added to short lines, used to show as 0, and functions such as `AVERAGE` counted them: for a spilled column holding 1, a missing value and 3, `=AVERAGE(A1#)` gave 1.33 rather than 2. They now show as empty cells, which `AVERAGE`, `SUM` and `COUNT` ignore. A blank cell given as `ShowMissingsAs` also means the empty string. This applies to both the add-in and the VBA module. Called from VBA, the default is still Empty. Formulas that do arithmetic on a missing value, such as `=B2+1`, now give `#VALUE!` there; to get the old results, give `ShowMissingsAs` as 0.
- **`=CSVRead()` and `=CSVWrite()`, with no arguments, say which version you have,** for example `CSVReadWrite 1.0.2 (C# add-in). Documentation: https://pgs62.github.io/VBA-CSV/stable/`, or `(VBA module)` for the VBA version. They used to return an empty string (the add-in) or `#VALUE!` (the VBA module). Only a missing argument does this: a blank cell or `""` behaves as before. From VBA, the add-in's `CSVReadWrite.ComServer` object has a `Version` method that returns the same line, and the VBA module's `CSVRead()` and `CSVWrite()` do too, since `FileName` and `Data` are now optional.
- **The add-in has a proper installer.** Download `CSVReadWrite-Setup-<version>.exe` and run it, instead of extracting a zip and running `Install.cmd`. It installs as before, for you alone and with no administrator rights, asks you to close Excel if it's running, and uninstalls from Settings > Apps. It replaces an installation made with the zip. Like the add-in, it is reproducible: see [Security](https://pgs62.github.io/VBA-CSV/stable/security/).
- **The project is now called CSVReadWrite,** the name the add-in already had, rather than VBA-CSV. The repository and the documentation's addresses are unchanged.

## [v1.0.1] - 2026-12-16

### Changed

- **The add-in's worksheet function `CSVRead` no longer has a `HeaderRow` argument.** `HeaderRow` receives the header row in VBA, which a worksheet formula can't do, so on a worksheet it was ignored; it no longer appears in the Function Wizard or in IntelliSense. VBA code that calls the add-in still has it, as does the VBA module.
- **An argument of the wrong type gives an error that says which argument and what it was, instead of `#VALUE!`.** For example, `CSVRead` with `NumRows` as `#NAME?` used to show `#VALUE!` and now returns `#CSVRead: NumRows must be a whole number, but is #NAME?!`. This applies to the worksheet functions of both the add-in and the VBA module. For the VBA module, the arguments that had been declared `String`, `Boolean` or `Long` are now declared `Variant` and checked inside the function, so VBA code that passes one of the wrong type gets an error string back, which [`ThrowIfError`](https://pgs62.github.io/VBA-CSV/stable/errors/) turns into an error, rather than a "Type mismatch" error at the call. VBA code that calls the add-in is unchanged: the add-in's COM class keeps its typed arguments, and VBA converts values to those types as before.
- **Arguments are no longer converted from one type to another.** A number given for a string argument such as `Comment` or `DateFormat`, a number or a string for a TRUE/FALSE argument such as `IgnoreRepeated`, or a string, TRUE/FALSE or a number with a fractional part for a whole-number argument such as `NumRows`, is now an error. Before, as VBA does, `IgnoreRepeated` of 100 meant TRUE, `NumRows` of `"2"` meant 2, and `NumRows` of 2.5 was rounded to 2, which could hide a mistake. An omitted argument or a blank cell still means the default.
- Some existing error messages now say what the argument was too: `Delimiter`, `SkipToCol` and `NumCols`, and a `TrueStrings`, `FalseStrings` or `MissingStrings` that isn't a string.

### Fixed

- The `QuoteAllStrings` error message said "no strings are not quoted"; it now says "no strings are quoted".

### Documentation

New pages: [Performance](https://pgs62.github.io/VBA-CSV/stable/performance/), timing the add-in, the VBA module and Excel's `IMPORTCSV`, and [CSVRead or IMPORTCSV](https://pgs62.github.io/VBA-CSV/stable/importcsv/), comparing what they do. The `CSVRead` and `CSVWrite` pages show the syntax in Microsoft's style, and the Errors page covers calling the add-in from VBA.

## [v1.0.0] - 2026-12-15

Version 1.0 makes `CSVRead` and `CSVWrite` available as a C# add-in, which is faster on large files and is now the main way to use them. The VBA module is still available, and is the place to start if you can't install add-ins or want to stay with VBA. This release also fixes a number of bugs in the VBA, most of them found while writing the C# version or in a review afterwards. Most of the fixes are for unusual combinations of arguments. The ones you are most likely to notice are listed first.

### New: a C# add-in

`CSVRead` and `CSVWrite` are now available as a C# add-in (Excel-DNA, 64-bit Excel only):

- From a worksheet, as `CSVRead` and `CSVWrite`, with the same arguments as the VBA functions.
- From VBA, through the COM class `CSVReadWrite.ComServer`, either late-bound (`CreateObject("CSVReadWrite.ComServer")`) or early-bound (Tools > References > CSVReadWrite).

On large files the add-in's `CSVRead` is about three to four times faster than the VBA's. For example, it reads a 327 MB file of numbers in about 6 seconds, where the VBA takes 22. Its `CSVWrite` writes numbers about twice as fast.

**If you use the VBA module and install the add-in, remove the module** (or unload the `.xlam` that holds it). Worksheet formulas then call the add-in, which has the same function names. While both are loaded, which one a formula calls depends on how and when it was entered. Formulas saved in a workbook while the functions came from an `.xlam` show `#NAME?` once the `.xlam` is gone: remove the `.xlam`'s path in front of the function name, for example with Find and Replace. VBA code that calls the module's functions is not affected.

The add-in passes the same tests as the VBA, apart from a few deliberate differences, described in full in [Add-in or VBA module](https://pgs62.github.io/VBA-CSV/stable/differences/):

- **`CSVWrite` writes every number at full precision**, using the fewest digits that read back as exactly the same number. VBA's `CStr` keeps 15 significant digits. So the add-in writes `0.1 + 0.2` as `0.30000000000000004`, where the VBA writes `0.3`.
- **`CSVRead` reads numbers more strictly**, and rounds them correctly. Thousands separators (`1,000`), a `D` exponent (`1D3`), a trailing sign (`1-`), and tabs around the number are no longer read as numbers. The VBA's `CDbl` accepts these, but what it makes of them depends on the PC's regional settings.
- **From a worksheet, a result too big for Excel is an error that says so.** Excel shows `#VALUE!` for an array of more than 53,687,091 cells.
- **From VBA, pass `""` rather than `vbNullString`.** `vbNullString`, and a `String` variable that has never been assigned, reach the add-in as if the argument had been omitted. This matters for `ShowMissingsAs`.

To install it, download `CSVReadWrite-1.0.0.zip` from this release, extract it, and double-click `Install.cmd`. See [Installing the C# add-in](https://pgs62.github.io/VBA-CSV/stable/install-addin/) and, for what the installer does and how to check the download, [Security](https://pgs62.github.io/VBA-CSV/stable/security/).

### New in CSVWrite

- **Milliseconds.** With `DateTimeFormat` `ISO` or `ISOZ`, times are written with milliseconds when they aren't zero, as in `2021-08-23T08:47:20.920`. In a `Format` string of your own, `.0`, `.00` or `.000` after the seconds now writes tenths, hundredths or thousandths of a second. VBA's `Format` writes those digits as zeros.
- **The default delimiter is a semicolon on PCs whose decimal separator is a comma.** Numbers are written with the Windows decimal separator, so on such PCs a comma delimiter made the file ambiguous: `3,14` read back as two fields. A `Delimiter` that starts with the decimal separator is now an error.
- **`SQL DECIMAL` values,** such as ADO returns, are written in full. Previously the VBA gave an error.

### Fixes most likely to matter

- **`CSVWrite` with `DateTimeFormat` `ISOZ` wrote a colon after the `T`,** as in `2021-08-23T:08:47:20+01:00`, which isn't a valid ISO 8601 date-time.
- **`RegisterCSVRead` and `RegisterCSVWrite` did nothing in Excel,** because of a typo, so Excel's Function Wizard showed no help for the functions.
- **PCs whose decimal separator is a comma:**
  - When `CSVRead` guessed the delimiter, it could pick the comma. It now uses the Windows decimal separator by default before guessing, so the comma is never chosen.
  - Times with fractions of a second, such as `08:47:20.920`, were not read as times. They were left as text, without an error.
- **PCs whose ANSI code page isn't Windows-1252,** such as Greek, Cyrillic, Central European or Japanese PCs: `CSVRead` read `Encoding` `ANSI` (and files without a byte order mark) as Windows-1252, so it garbled non-Latin characters, including in files that `CSVWrite` or Excel had saved. It now uses the PC's code page, as `CSVWrite` does.
- **`CSVWrite` of cells formatted as currency,** for example `£#,##0.00`, wrote them to only four decimal places. Excel passes such cells to VBA as the `Currency` type, which has only four. They are now written at full precision.
- **`CSVWrite` with `Encoding` `ANSI`** silently replaced characters that the PC's code page can't represent. For example, the Greek letter beta became the German sharp s. It now returns an error instead.

### Fixes that some users may notice

- `CSVRead` ignored `MissingStrings` when `ConvertTypes` was `FALSE`.
- With `ConvertTypes` given column by column (as an array):
  - The header row was converted along with the data, so a header `1` came back as a number.
  - `TrueStrings` or `FalseStrings` always gave an error.
  - Padding was converted again: `ShowMissingsAs` `#N/A` gave "Type mismatch".
  - A `T` (trim) in one column trimmed every column after it.
  - Naming the columns by their headers failed when `SkipToCol` was more than 1.
- `SkipToCol` or `NumCols` given as a header name failed for a non-ASCII header in a UTF-8 file without a byte order mark.
- Reading with `NumRows` became very slow on large files: 13 seconds instead of 1.4 for 1,000 rows of a 327 MB file. A large `SkipToRow` with `NumRows` held the whole skipped part of the file in memory.
- An empty file gave "File is empty" only for some values of `Encoding`. A UTF-8 file of one or two bytes gave "Invalid procedure call".

### Edge-case fixes

Each of these needs an unusual file or combination of arguments. A user meeting them would have seen an error or a wrong result.

- Reading with `NumRows`:
  - A delimiter of two or more characters, such as `::`, could occasionally be missed, so that two fields were read as one.
  - Skipped comment lines or empty lines could lose characters.
  - `IgnoreRepeated` could misread repeated delimiters.
  - A file with an unmatched double quote gave an error or wrong rows.
  - A file shorter than a multi-character delimiter gave an error.
  - A header row beyond the end of the file gave "Type mismatch".
  - A very wide first line with a large `NumRows` overflowed.
- `IgnoreRepeated`:
  - With a multi-character delimiter, repeated delimiters at the start of a line weren't skipped.
  - When the empty last field of a line was dropped, the quoted field before it kept its quotes.
- An unmatched double quote didn't mark the file as ragged, so short rows weren't padded with `ShowMissingsAs`.
- `Delimiter` `FALSE` with a `SkipToRow` beyond about half of the file's lines gave an error or empty strings.
- With `SkipToCol` more than 1 and `HeaderRowNum` given, a `NumCols` beyond the header row gave "Subscript out of range".
- A field starting with the decimal separator, such as `,5` with `DecimalSeparator` `,`, wasn't read as a number.
- When `MissingStrings` and another argument both defined a string, the "conflicting definition" message failed with "Type mismatch" if the definition was an error value.
- `CSVRead` checked `DecimalSeparator` against the whole `Delimiter`, not its first character, and accepted a lone carriage return as `Comment`.
- A URL with its scheme in capitals (`HTTPS://`) was read as CSV text, not downloaded.
- `CSVWrite`:
  - `CSVWrite(Array())` gave "Subscript out of range"; it now returns `""`.
  - `Encoding` `UTF8NOBOM`, without the hyphen, wrote UTF-16.
  - With `DateTimeFormat` `ISOZ`, the offset from UTC is now rounded to the nearest 15 minutes, which removes floating-point noise from the figure Windows gives.
  - A time very close to half-way between two milliseconds could be rounded the wrong way. In the C# add-in, a date passed in a VBA array can still be, because .NET rounds it before the add-in sees it.

### Documentation

The documentation has moved from the README to a [documentation site](https://pgs62.github.io/VBA-CSV/), with new pages on installing the add-in and the VBA module, how the add-in and the VBA module differ, testing and security.

The help text for both functions has been rewritten, in the VBA code, on the site, in Excel's Function Wizard and in the IntelliSense. In the Function Wizard, "Help on this function" now opens the function's page on the site, for the add-in and for the VBA module (once `RegisterCSVRead` and `RegisterCSVWrite` have run). In the add-in's IntelliSense, the function's name links to the same page.

## [v0.33] - 2026-08-26

Performance work aided by Claude Sonnet 5, improving `CSVRead` by around 6% on a large, mostly-numeric file (tested on a 113Mb file, 1,462 rows x 5,742 columns, `ConvertTypes:=TRUE`):

- Reduced per-field overhead in type conversion.
- Internal buffers used while parsing now start closer to their final size (estimated from the file size, or from `NumRows` directly for a bounded read), needing fewer incremental reallocations while growing.

## [v0.32] - 2025-09-10

This release fixes some edge-cases:

- If `NumRows` is larger than the number of rows in the file then the additional rows of the return from `CSVRead` are padded with `ShowMissingsAs` rather than `Empty` as before.
- Ditto for large values of `NumCols`.
- Supplying `CSVRead`'s arguments `SkipToCol` and `NumCols` as `Empty` or a blank cell is now equivalent to omitting those arguments.

## [v0.31] - 2024-06-26

Previously VBA-CSV only worked if the host application was Excel. It now works for Word and PowerPoint too.

## [v0.30] - 2023-12-02

`CSVWrite` now accepts an `Encoding` argument of `UTF-8NOBOM` and `UTF-16NOBOM` in which case the file created does not contain a [byte order mark](https://en.wikipedia.org/wiki/Byte_order_mark).

## [v0.29] - 2023-10-26

This release introduces new possibilities for handling quoted fields in which `CSVRead` never removes leading and trailing quotes from fields and `CSVWrite` never appends them. See the new `K` option for the `ConvertTypes` argument to `CSVWrite` and the new `Raw` option for the `QuoteAllStrings` argument to `CSVRead`.

## [v0.28] - 2023-03-02

In this version, `CSVRead` throws a more informative error message than previously when the file is larger than 2GB.

## [v0.27] - 2023-02-24

- Two constants now control the parsing of dates with two-digit years, as described [here](https://pgs62.github.io/VBA-CSV/stable/notes/#Two-digit-years).
- Fixes a bug in `CSVRead` where a string such as "1-May-2023" (date order `D-M-Y`) would be read as a date even if `DateFormat` was set to `M-D-Y`.

## [v0.26] - 2023-02-06

- `CSVRead`'s argument `SkipToCol`, which determines the first column read from the file, can now be passed as a string matching an element of the file's header row.
- `CSVRead`'s argument `NumCols` can now be specified as a string matching an element of the file's header row, and this determines the rightmost column read from the file.

## [v0.25] - 2022-11-28

Improved performance of `CSVWrite`.

For test data (from [this file](https://github.com/vincentarelbundock/Rdatasets/blob/master/csv/openintro/military.csv)) with 1.4 million rows and 7 columns, time to execute `CSVWrite` falls from 24 seconds to 11 seconds.

## [v0.24] - 2022-11-24

In this release `CSVWrite` has changed behaviour on PCs for which the VBA display language is not English. Error values are written to file using their English language representation, such as `#NAME?`, `#DIV/0!`, `#SPILL!` etc. This change ensures that "round-tripping" between `CSVWrite` and `CSVRead` is preserved.

## [v0.23] - 2022-11-18

Earlier versions did not work correctly if the [Office Display language](https://support.microsoft.com/en-us/office/change-the-language-office-uses-in-its-menus-and-proofing-tools-f5c54ff9-a6fa-4348-a43c-760e7ef148f8) was not English. This version fixes that.

## [v0.22] - 2022-11-09

This release has improved performance for large files.

`CSVRead` execution time is reduced by approximately 35% for large files in this release. This results from switching from using `Scripting.TextStream` to using `ADODB.Stream` for the low-level task of reading data from disk into a string variable (and working around the [performance shortcoming](https://mskb.pkisolutions.com/kb/280067) of the latter). The relevant method is [`ReadAllFromStream`](https://github.com/PGS62/VBA-CSV/blob/d890c91b18a9a66723bf9fa1c4592dbc934608c3/vba/VBA-CSV.xlsm/modCSVReadWrite.bas#L565).

The largest file in [RDatasets](https://github.com/vincentarelbundock/Rdatasets) is 76Mb in size and has 1.4 million rows and seven columns. Time to execute `CSVRead("C:\Projects\RDatasets\csv\openintro\military.csv")` falls from 22 seconds using v0.4 to 14 seconds using v0.22.

## [v0.20] - 2022-11-04

Improved code to "guess" the delimiter in a csv file when the `Delimiter` argument is not provided. Specifically, the code now handles better the case of the first field in the first row of the file being a date-with-time such as `2022-11-04T14:41:01`. Previously the code would have guessed the delimiter to be `:`, which would likely have been incorrect.

## [v0.19] - 2022-11-03

This release fixes some "edge cases", with appropriate tests added.

- Fixed bug in `CSVWrite` when argument `QuoteAllStrings` was `FALSE` and argument `Delimiter` was not a comma.
- Fixed bug in `CSVRead` when handling "ragged" files with varying number of fields per line and argument `ShowMissingAs` is provided.
- `CSVWrite` now recognises `"ISO"` as its `DateFormat` argument for ISO8601 date format (yyyy-mm-dd).

## [v0.18] - 2022-10-31

Comments at the top of the module modCSVReadWrite.bas mention how to provide intellisense help using https://github.com/Excel-DNA/IntelliSense.

## [v0.17] - 2022-10-24

- `CSVRead`: Improved handling of files in which Boolean values are represented by quoted strings. For example, [this file](https://vincentarelbundock.github.io/Rdatasets/csv/carData/TitanicSurvival.csv) represents Booleans with quoted strings `"yes"` and `"no"`. In this version v0.17 the following formula now correctly converts those strings to Booleans.
```
=CSVRead("https://vincentarelbundock.github.io/Rdatasets/csv/carData/TitanicSurvival.csv",TRUE,,,,,,,,,,,"""yes""","""no""")
```

## [v0.16] - 2022-10-21

- Bug fix: Function `CSVRead` errored (type-mismatch) if arguments `SkipToRow` and `HeaderRow` were equal and greater than 1 and argument `ConvertTypes` was not `False`.
- `CSVRead` now supports `DateFormat` such as "D M Y" i.e. with space character separator.
- `CSVWrite` has additional arguments `TrueString` and `FalseString`.

## [v0.15] - 2021-10-14

- Improved performance when `ConvertTypes` is not `FALSE`.
- Bug fix to handling of non RFC4180-compliant files.
- `CSVWrite` now accepts `Data` argument with zero or one dimension(s). In the case of one dimension, the file created has a single column, one field per row.

## [v0.14] - 2021-09-30

Performance improvement for ragged files.

## [v0.13] - 2021-09-28

Now provide modCSVReadWrite.bas as if it were a binary file. This makes the GitHub API for download-counting work correctly.

## [v0.12] - 2021-09-27

Argument `DateFormat` to `CSVRead` now defaults to `Y-M-D` if omitted, rather than being read from Windows Regional Settings.

## [v0.11] - 2021-09-24

Added tests relating to 32K field size limit.

## [v0.10] - 2021-09-24

Handle field length >32K.

## [v0.9] - 2021-09-23

Late bind to ADODB.

## [v0.8] - 2021-09-23

`CSVWrite` can now write `UTF-8` files.

## [v0.7] - 2021-09-22

Refactoring and more tests.

## [v0.6] - 2021-09-21

Improved performance when Delimited = False.

## [v0.5] - 2021-09-20

Corrected handling of files that use UTF-8 encoding, by using ADODB.Stream in place of Scripting.TextStream for such files.

## [v0.4] - 2021-09-09

Improved performance of type conversion.

## [v0.3] - 2021-09-05

Candidate for first public release.

## [v0.2] - 2021-09-01

Now compiles and passes tests on 32 bit Excel 365.

## [v0.1] - 2021-08-30

First release, tested on 64-bit Excel 365. Not yet tested on other versions of Excel.
