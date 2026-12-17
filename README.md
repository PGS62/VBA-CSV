# CSVReadWrite
[![docs stable](https://img.shields.io/badge/docs-stable-blue.svg)](https://pgs62.github.io/VBA-CSV/stable/) [![docs dev](https://img.shields.io/badge/docs-dev-blue.svg)](https://pgs62.github.io/VBA-CSV/dev/)

Fast and convenient CSV reading and writing for Excel spreadsheets and VBA, inspired by R's [fread](https://www.rdocumentation.org/packages/data.table/versions/1.14.0/topics/fread), and [Julia](https://julialang.org/)'s [CSV.jl](https://csv.juliadata.org/stable/). The documentation is [here](https://pgs62.github.io/VBA-CSV/stable/). CSVReadWrite was previously called VBA-CSV.

Two functions, `CSVRead` and `CSVWrite`, come in two versions with the same arguments:
* **An Excel add-in**, written in C#, for 64-bit Excel on Windows. It is the faster of the two, and you install it once for all your workbooks.
* **A VBA module**, `modCSVReadWrite.bas`, which you import into your own workbook or add-in. It also works in 32-bit Excel, Word and PowerPoint, and needs no installing.

If you like this code please give it a star. I like stars.

## Installation
Install either the add-in or the VBA module, not both. They have the same function names, so with both installed a worksheet formula might call either one.

**The add-in:** close Excel, download `CSVReadWrite-<version>.zip` from the [latest release](https://github.com/PGS62/VBA-CSV/releases/latest), extract it, and double-click `Install.cmd`. No administrator rights are needed. See [Installing the C# add-in](https://pgs62.github.io/VBA-CSV/stable/install-addin/), and [Security](https://pgs62.github.io/VBA-CSV/stable/security/) for what the installer does and how to check the download.

**The VBA module:** download `modCSVReadWrite.bas` from the [latest release](https://github.com/PGS62/VBA-CSV/releases/latest), import it into your VBA project (`Alt + F11`; File > Import File), and add three references (Tools > References): `Microsoft Scripting Runtime`, `Microsoft VBScript Regular Expressions 5.5` and `Microsoft ActiveX Data Objects 6.1 Library`. See [Installing the VBA module](https://pgs62.github.io/VBA-CSV/stable/install-vba/).

If you use the VBA module and move to the add-in, see [Moving from the VBA version](https://pgs62.github.io/VBA-CSV/stable/install-addin/#Moving-from-the-VBA-version).

## Example
To see the Titanic's passenger list in a worksheet, with the file's `NA` shown as `#N/A`:
```
=CSVRead("https://vincentarelbundock.github.io/Rdatasets/csv/carData/TitanicSurvival.csv",TRUE,,,,,,,,,,,,,"NA",#N/A)
```
![example3](images/CSVReadTitanic.gif)

Or, to load it into an array in VBA, with the add-in (and a reference to `CSVReadWrite` in Tools > References):
```vba
Dim CSV As New CSVReadWrite.ComServer
TitanicData = CSV.CSVRead(FileName:="https://vincentarelbundock.github.io" & _
              "/Rdatasets/csv/carData/TitanicSurvival.csv", _
              ConvertTypes:=True, MissingStrings:="NA")
```
or with the VBA module, the same call without `CSV.` in front.

## Documentation
* [Installing the C# add-in](https://pgs62.github.io/VBA-CSV/stable/install-addin/), including calling it from VBA and moving from the VBA version, and [Installing the VBA module](https://pgs62.github.io/VBA-CSV/stable/install-vba/).
* [Add-in or VBA module](https://pgs62.github.io/VBA-CSV/stable/differences/): how the two versions differ.
* [CSVRead](https://pgs62.github.io/VBA-CSV/stable/csvread/) and [CSVWrite](https://pgs62.github.io/VBA-CSV/stable/csvwrite/): every argument.
* [Examples](https://pgs62.github.io/VBA-CSV/stable/examples/), including writing a range and reading it back.
* [Errors](https://pgs62.github.io/VBA-CSV/stable/errors/): how the functions report them, and handling them from VBA.
* [Notes](https://pgs62.github.io/VBA-CSV/stable/notes/): line endings, dates, two-digit years, array lower bounds and Excel's limits.
* [Security](https://pgs62.github.io/VBA-CSV/stable/security/): what the add-in and its installer do, checking a download, and building the add-in yourself.
* [Changelog](https://pgs62.github.io/VBA-CSV/stable/changelog/).

## Compatibility
Windows only (not Mac, iOS or Android).
* **The add-in:** 64-bit Excel, on Windows 10 (version 1903 or later) or Windows 11. Tested on Microsoft 365.
* **The VBA module:** Excel, Word or PowerPoint, 64-bit or 32-bit. Tested on Microsoft 365, 64-bit and 32-bit, and on Excel 2013, 32-bit.

## About
Author: Philip Swannell  
Licence: MIT  
[![Github All Releases](https://img.shields.io/github/downloads/PGS62/VBA-CSV/total.svg)](https://github.com/PGS62/VBA-CSV/releases)
