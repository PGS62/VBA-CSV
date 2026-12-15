# VBA-CSV
Fast and convenient CSV reading and writing for VBA (Excel, Word, PowerPoint) and Excel spreadsheets, inspired by R's [fread](https://www.rdocumentation.org/packages/data.table/versions/1.14.0/topics/fread), and [Julia](https://julialang.org/)'s [CSV.jl](https://csv.juliadata.org/stable/).

**Documentation: https://pgs62.github.io/VBA-CSV/**

If you like this code please give it a star. I like stars.

## Installation
Download `modCSVReadWrite.bas` from the [latest release](https://github.com/PGS62/VBA-CSV/releases), import it into your VBA project (`Alt + F11`; File > Import File), and add three references (Tools > References): `Microsoft Scripting Runtime`, `Microsoft VBScript Regular Expressions 5.5` and `Microsoft ActiveX Data Objects 6.1 Library`. See [Installation](https://pgs62.github.io/VBA-CSV/stable/installation/) for how to make the functions known to Excel's Function Wizard and IntelliSense.

## Example
To see the Titanic's passenger list in a worksheet, with the file's `NA` shown as `#N/A`:
```
=CSVRead("https://vincentarelbundock.github.io/Rdatasets/csv/carData/TitanicSurvival.csv",TRUE,,,,,,,,,,,,,"NA",NA())
```
![example3](images/CSVReadTitanic.gif)

Or, to load it into an array in VBA:
```vba
TitanicData = CSVRead(FileName:="https://vincentarelbundock.github.io" & _
              "/Rdatasets/csv/carData/TitanicSurvival.csv", _
              ConvertTypes:=True, MissingStrings:="NA")
```

## Documentation
* [CSVRead](https://pgs62.github.io/VBA-CSV/stable/csvread/) and [CSVWrite](https://pgs62.github.io/VBA-CSV/stable/csvwrite/): every argument.
* [Examples](https://pgs62.github.io/VBA-CSV/stable/examples/), including writing a range and reading it back.
* [Errors](https://pgs62.github.io/VBA-CSV/stable/errors/): how the functions report them, and handling them from VBA.
* [Notes](https://pgs62.github.io/VBA-CSV/stable/notes/): line endings, dates, two-digit years, array lower bounds and Excel's limits.
* [Changelog](https://pgs62.github.io/VBA-CSV/stable/changelog/).

## Compatibility
Windows only (not Mac, iOS or Android), in Excel, Word or PowerPoint. Tested on Microsoft 365, 64-bit and 32-bit, and on Excel 2013, 32-bit.

## About
Author: Philip Swannell  
Licence: MIT  
[![Github All Releases](https://img.shields.io/github/downloads/PGS62/VBA-CSV/total.svg)](https://github.com/PGS62/VBA-CSV/releases)
