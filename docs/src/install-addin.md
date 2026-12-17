# Installing the C# add-in

The add-in is the faster of the two versions of `CSVRead` and `CSVWrite`, and you install it once
for all your workbooks. It needs 64-bit Excel on Windows. If you use 32-bit Excel, or can't install add-ins,
use the [VBA module](install-vba.md) instead; it also works in Word and PowerPoint.

Install either the add-in or the VBA module, not both. They have the same function names, so
with both installed a worksheet formula might call either one. If you already use the VBA
module, see [Moving from the VBA version](#Moving-from-the-VBA-version) below.

## Requirements

* Windows 10 (version 1903 or later) or Windows 11, which come with the .NET Framework 4.8 that the add-in needs.
* 64-bit Excel, the usual version of Microsoft 365. To check, in Excel choose File > Account >
  About Excel: the first line ends "64-bit" or "32-bit".
* No administrator rights: the add-in is installed for you alone.

## Installing

1. Close Excel.
2. Download `CSVReadWrite-<version>.zip` from the
   [latest release](https://github.com/PGS62/VBA-CSV/releases/latest).
3. If you like, check the download: in PowerShell, run `Get-FileHash` on the zip, and compare the
   result with the hash in the release notes. The [Security](security.md) page explains this,
   and what the installer and the add-in do.
4. Extract the zip: right-click it and choose Extract All.
5. In the extracted folder, double-click `Install.cmd`. Windows may ask whether to run it,
   because it was downloaded and isn't signed by a publisher it knows. A window shows the
   installer's progress, ending "CSVReadWrite ... is installed".
6. Start Excel. To check that the add-in is working, enter `=CSVRead()` in a cell. It shows the
   version you have, for example `CSVReadWrite 1.0.3 (C# add-in). Documentation: ...`. (In a
   workbook that still holds the VBA module, it may say `(VBA module)` instead: see
   [Moving from the VBA version](#Moving-from-the-VBA-version).)

The installer copies the add-in to `%APPDATA%\Microsoft\AddIns\CSVReadWrite` and tells Excel to
load it whenever Excel starts. It needs 64-bit Excel, and stops with a message if it finds 32-bit
Excel.

To update to a later version, install it in the same way: it replaces the earlier one. This works
too if you installed version 1.0.2 with the setup program (`CSVReadWrite-Setup-1.0.2.exe`) that
that release offered.

## Uninstalling

In Windows' Settings > Apps > Installed apps, find CSVReadWrite and choose Uninstall. This removes
the add-in's files and everything the installer added to the registry.

## Calling the add-in from VBA

From VBA, the functions are methods of an object, `CSVReadWrite.ComServer`, with the same
arguments as the worksheet functions. Either create the object with `CreateObject`:

```vba
Dim CSV As Object, Data As Variant
Set CSV = CreateObject("CSVReadWrite.ComServer")
Data = CSV.CSVRead("C:\Temp\data.csv", True)
CSV.CSVWrite Data, "C:\Temp\copy.csv"
```

or, to have the VBA editor show the arguments as you type, add a reference to `CSVReadWrite`
(in the VBA editor, Tools > References) and declare the object by its type:

```vba
Dim CSV As New CSVReadWrite.ComServer, Data As Variant
Data = CSV.CSVRead("C:\Temp\data.csv", True)
CSV.CSVWrite Data, "C:\Temp\copy.csv"
```

To give an argument as an empty string, pass `""`, not `vbNullString`. `vbNullString`, and a
`String` variable that has never been assigned, reach the add-in as if the argument had been
left out. This matters for `ShowMissingsAs`.

## Sharing workbooks

A workbook whose formulas call `CSVRead` or `CSVWrite` needs the add-in on every PC that opens
it. Elsewhere, the cells keep their last values until Excel recalculates them, and then show
`#NAME?`.

## Moving from the VBA version

The add-in's worksheet functions have the same names as the VBA functions, so existing formulas
call the add-in without being changed. Excel can't have both versions answering to one name,
though:

* **Remove `modCSVReadWrite` from your workbooks,** or, if you put it in an add-in (`.xlam`) of
  your own, stop loading that add-in (File > Options > Add-ins > Manage Excel Add-ins). While a
  workbook still has the module, a formula entered in it may call the VBA rather than the add-in
  until the workbook is closed and reopened. To see which one a workbook's formulas call, enter
  `=CSVRead()` in a cell: it says `(C# add-in)` or `(VBA module)`.
* **If formulas show `#NAME?` once the `.xlam` is gone,** look at one of them. Excel may have
  saved it with the `.xlam`'s path in front of the function name, as in
  `='C:\AddIns\MyFunctions.xlam'!CSVRead(A1)`. Remove the path from every formula with Find and
  Replace (Ctrl+H): put `'C:\AddIns\MyFunctions.xlam'!`, as it appears in your formulas, in
  "Find what", leave "Replace with" empty, and choose Options > Look in: Formulas, Within:
  Workbook, then Replace All.
* **VBA code** that calls `CSVRead` or `CSVWrite` calls the module, and is unaffected by the
  add-in while the module stays in its project. To move it to the add-in, remove the module,
  create a `CSVReadWrite.ComServer` object as above, and put that object's name in front of each
  call: `CSV.CSVRead(...)`.

The add-in gives the same results as the VBA, apart from a few deliberate differences, listed in
[Add-in or VBA module](differences.md). The one you are most likely to notice is that
the add-in's `CSVWrite` writes numbers with up to 17 significant figures, enough to read back
as exactly the same number, where the VBA module writes at most 15.
