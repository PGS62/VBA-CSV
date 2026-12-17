# CSVReadWrite
Fast and convenient CSV reading and writing for Excel spreadsheets and VBA, inspired by R's [fread](https://www.rdocumentation.org/packages/data.table/versions/1.14.0/topics/fread), and [Julia](https://julialang.org/)'s [CSV.jl](https://csv.juliadata.org/stable/). CSVReadWrite was previously called VBA-CSV.

The code, issues and releases are on [GitHub](https://github.com/PGS62/VBA-CSV).

Two functions, [`CSVRead`](csvread.md) and [`CSVWrite`](csvwrite.md), read a CSV file into an array and write an array to a CSV file. In a worksheet formula or in VBA, `CSVRead` returns the file's contents as an array, converting numbers, dates and Booleans as you choose.

![The Titanic's passenger list read into a worksheet with CSVRead](assets/images/CSVReadTitanic.gif)

## Two versions

The functions come in two versions, with the same arguments:

* **An Excel add-in**, written in C# with [Excel-DNA](https://excel-dna.net/), for 64-bit Excel on Windows. It reads large files three to four times as fast as the VBA, and you install it once for all your workbooks. Call it from worksheet formulas, or from VBA through an object it provides. This is the version to use unless one of the reasons below for the VBA version applies.
* **The VBA module**, `modCSVReadWrite.bas`, which you import into your own workbook or add-in. It also works in 32-bit Excel, and in Word and PowerPoint, and needs no installing, so it suits PCs where you can't install add-ins. It is the version that VBA-CSV offered up to v0.33.

They give the same results, apart from a few deliberate differences listed in [Add-in or VBA module](differences.md); the most visible is that the add-in's `CSVWrite` writes numbers with up to 17 significant figures, enough to read back as exactly the same number, where the VBA module writes at most 15.

See [Installing the C# add-in](install-addin.md), which also covers moving from the VBA version, or [Installing the VBA module](install-vba.md). [Security](security.md) says what the add-in and its installer do, and how to check that what you install was built from the published source code.

## Compatibility
Windows only (not Mac, iOS or Android).
* **The add-in:** 64-bit Excel, on Windows 10 (version 1903 or later) or Windows 11. Tested on Microsoft 365.
* **The VBA module:** Excel, Word or PowerPoint, 64-bit or 32-bit. It has been tested on modern (Microsoft 365) versions of these applications, both 64-bit and 32-bit, and on Excel 2013, 32-bit. It _should_ work on all other Office versions (2007 or later) but has not been tested on them.

## Acknowledgements
I re-worked the parsing code of the VBA `CSVRead` after examining [sdkn104](https://github.com/sdkn104)'s code available [here](https://github.com/sdkn104/VBA-CSV); my approach is now similar to the one employed there, and the performance is similar too.

The documentation borrows freely from that of Julia's [CSV.jl](https://csv.juliadata.org/stable/), though sadly VBA is not capable of Julia's extremely high performance, one reason for the C# add-in. For testing `CSVRead`, I also use many of the test files that the authors of CSV.jl created.

The add-in is built with [Excel-DNA](https://excel-dna.net/), by Govert van Drimmelen, and uses Excel-DNA IntelliSense to show the functions' help as you type a formula.

## Use of AI

I wrote versions 0.1 to 0.32 myself, between July 2021 and September 2025. After a gap of nearly a year, I came back to the VBA code to see whether it could read large files faster. Claude Sonnet 5 judged the code already well optimised, but still found an improvement of about 6%, released as version 0.33. It had long been clear to me that a port to C# would be much faster, and equally clear that it would take more time than I was willing to give to an open-source project, but AI changes what is worth attempting. Version 1.0 is less "AI-assisted" than written by AI, using Claude Code, under my close oversight. I had spent an inordinate amount of time testing the VBA code, yet Claude found a number of bugs in it, almost all of them in edge cases.

## About
Author: Philip Swannell  
Licence: MIT  
[![Github All Releases](https://img.shields.io/github/downloads/PGS62/VBA-CSV/total.svg)](https://github.com/PGS62/VBA-CSV/releases)
