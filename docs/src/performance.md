# Performance

How long does it take to read a CSV file into a worksheet? This page compares the two versions of `CSVRead` with `IMPORTCSV`, the function that Excel added in 2026.

![Time to read a CSV file into a worksheet, for each method, against rows and against columns](assets/images/Performance.svg)

The add-in reads large files about four times as fast as either the VBA module or `IMPORTCSV`. The VBA module and `IMPORTCSV` are close: `IMPORTCSV` is a little faster on long files, and the VBA module is faster on wide ones. For the other ways in which `CSVRead` and `IMPORTCSV` differ, see [CSVRead or IMPORTCSV](importcsv.md).

## Results

Best of three runs, in seconds:

| Rows      | Columns | File size | Add-in | VBA module | `IMPORTCSV` |
|----------:|--------:|----------:|-------:|-----------:|------------:|
| 1,000     | 10      | 0.2 MB    | 0.014  | 0.025      | 0.070       |
| 10,000    | 10      | 2 MB      | 0.048  | 0.18       | 0.20        |
| 100,000   | 10      | 20 MB     | 0.35   | 1.8        | 1.6         |
| 1,000,000 | 10      | 201 MB    | 4.1    | 16.7       | 15.7        |
| 1,000     | 100     | 1.9 MB    | 0.034  | 0.15       | 0.21        |
| 1,000     | 1,000   | 19 MB     | 0.31   | 1.1        | 1.5         |
| 1,000     | 10,000  | 189 MB    | 2.7    | 11.4       | 16.4        |

For small files, all three are quick enough that the difference hardly matters. The first `IMPORTCSV` call after Excel starts takes several seconds longer than later ones (4.3 seconds for the smallest file, against 0.07 later); the table leaves that out.

## How the timings were made

**The files** are time series: a header row, then a first column `Date` of consecutive dates (`2000-01-01`, `2000-01-02`, ...), and columns `Col_1`, `Col_2`, ... of random numbers between 0 and 1, each written in full (about 17 significant digits). So a file's size, and the time to read it, depend only on its numbers of rows and columns.

**The formulas** were entered in cell A1 of an empty worksheet:

- `=CSVRead(FileName, TRUE)`, for each version. `TRUE` converts numbers, dates and Booleans, so the dates are returned as dates, as `IMPORTCSV` returns them. (So that both versions could be loaded at once, the timing workbook called them by other names: `CSVRead_VBA`, a wrapper for the VBA module's function, and `CSVRead_DNA`, the add-in's hidden second name for its own.)
- `=IMPORTCSV(FileName)`.

**Each time** runs from entering the formula to the result being in the cells, so it includes Excel's own work of filling them. `IMPORTCSV` works in the background, showing `#BUSY!` until it has finished, so the timing macro notes the time when Excel reports that calculation has finished and the cell holds the result. It times the `CSVRead`s in the same way. Each file was read once beforehand, so every run found it in Windows' file cache, and the three methods took turns, three runs each.

**The PC** had a 12th Gen Intel Core i7-12700 and 16 GB of memory, running Windows 11 and 64-bit Microsoft 365 Excel, build 16.0.20625, with add-in version 1.0.0. `IMPORTCSV` was then a preview function, in Excel's Beta Channel, so its speed may change.

The code, and the results of each run, are in the [performance](https://github.com/PGS62/VBA-CSV/tree/main/performance) folder. `Run-Timings.ps1` makes the files and runs the timings in an Excel of its own; `New-TimingsChart.ps1` draws the chart.
