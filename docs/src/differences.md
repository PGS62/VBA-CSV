# Add-in or VBA module

The add-in and the VBA module have the same functions with the same arguments, and the add-in
passes the same tests as the VBA. This page lists where they differ: where they run, how you call
them from VBA, and the few places where they deliberately give different results.

## Where they run

|                          | Add-in                               | VBA module                                    |
|:-------------------------|:-------------------------------------|:----------------------------------------------|
| Applications             | Excel                                | Excel, Word, PowerPoint                       |
| Excel                    | 64-bit                               | 64-bit or 32-bit                              |
| Installing               | Once per PC, with the installer      | Imported into each workbook or add-in that uses it |
| Help as you type a formula | Built in                           | Needs `RegisterCSVRead`, `RegisterCSVWrite` or Excel-DNA IntelliSense (see [Installing the VBA module](install-vba.md)) |
| Speed, reading large files | Three to four times as fast        |                                               |
| Speed, writing numbers   | About twice as fast                  |                                               |

For example, the add-in reads a 327 MB file of numbers in about 6 seconds, where the VBA takes
22.

A workbook whose formulas use the add-in needs the add-in on every PC that opens it. A workbook
holding the VBA module carries the functions with it, but must be saved as a macro-enabled
workbook (`.xlsm`), and its users must allow its macros to run.

## Calling them from VBA

With the VBA module, `CSVRead` and `CSVWrite` are functions in your project:

```vba
Data = CSVRead("C:\Temp\data.csv", True)
```

With the add-in, they are methods of an object, `CSVReadWrite.ComServer`, so you create the
object first (see [Calling the add-in from VBA](install-addin.md#Calling-the-add-in-from-VBA)):

```vba
Dim CSV As New CSVReadWrite.ComServer
Data = CSV.CSVRead("C:\Temp\data.csv", True)
```

Two other differences:

* **`vbNullString`.** To give the add-in an empty string, pass `""`. `vbNullString`, and a
  `String` variable that has never been assigned, reach the add-in as if the argument had been
  left out. This matters for `ShowMissingsAs`: given `vbNullString`, the add-in shows missing
  fields as its default, Empty, rather than as an empty string.
* **Settings you can change by editing the code.** The VBA module has constants that you can
  edit: the lower bound of the arrays `CSVRead` returns (`m_LBound`, 1 unless you change it), and
  the years that two-digit years stand for (1930 to 2029). See [Notes](notes.md). The add-in uses
  the module's defaults, and they can't be changed: arrays returned to VBA start at 1, and
  two-digit years are 1930 to 2029.

## Different results

### CSVWrite writes up to 17 significant figures

The add-in writes each number with the fewest digits that read back as exactly the same number.
The VBA writes numbers as VBA's `CStr` does, with at most 15 significant digits, which isn't
always enough to say exactly which number was meant:

| Number          | Add-in                 | VBA                 |
|:----------------|:-----------------------|:--------------------|
| `0.1+0.2`       | `0.30000000000000004`  | `0.3`               |
| `1/3`           | `0.3333333333333333`   | `0.333333333333333` |
| `0.1`           | `0.1`                  | `0.1`               |

So a file the add-in writes reads back as exactly the numbers that were written, which isn't
always so with the VBA. The price is that some numbers, such as `0.1+0.2`, show digits you may
not have expected. They are the digits Excel itself keeps, though it shows at most 15 of them.

### CSVRead is stricter about what is a number

When `ConvertTypes` asks for numbers, the add-in reads as a number only text of the usual form:
an optional sign, digits with an optional decimal separator, an optional exponent such as `E3`,
and optionally spaces before and after. The VBA uses VBA's `CDbl`, which also accepts some other
forms, and reads them in ways that depend on the PC's regional settings. The add-in leaves these
as text:

* thousands separators, as in `1,000`;
* a `D` exponent, as in `1D3`;
* a sign at the end, as in `1-`;
* tabs, rather than spaces, around the number;
* with `DecimalSeparator` `,`, a full stop as the decimal separator, as in `3.14`.

The add-in also converts each number to the nearest one that Excel can hold, so that it reads
back exactly the numbers that its `CSVWrite` wrote.

### Results too big for a worksheet

Excel accepts at most 53,687,091 cells from a function. A larger result from the VBA's
`CSVRead` shows as `#VALUE!`. The add-in returns an error that says how big the result would
have been and how to read part of the file instead, and returns it before building the
result. From VBA, where arrays have no such limit, the two behave the same.
