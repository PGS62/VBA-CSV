# Security

An Excel add-in is a program. Once installed, it runs inside Excel every time Excel starts, with
the same access to your files and network that you have, and none of the restrictions Excel puts
on macros. Add-ins of this kind (`.xll` files) have been used to spread malware, so it is right to
be careful about installing one, and some organisations don't allow it at all.

This page sets out what the CSVReadWrite add-in and its installer do, and how you can check that
the files you install are the ones built from the public source code. If you would rather not
install an add-in, use the VBA version instead: it is a single module of readable source code
that you import into a workbook yourself, and needs no installer.

The add-in is not digitally signed, so Windows and Excel can't tell you who published it. The
checks below are the alternative.

## What the installer does

The installer, [`Install.ps1`](https://github.com/PGS62/VBA-CSV/blob/main/dotnet-addin/installer/Install.ps1),
is a PowerShell script of about 400 lines that you can read before running. (`Install.cmd`, which
you double-click, just runs it.) It needs no administrator rights and changes nothing outside your
own Windows user profile:

* It copies three files, `CSVReadWrite.AddIn64-packed.xll`, `CSVReadWrite.AddIn.dll` and
  `CSVReadWrite.AddIn.tlb`, to `%APPDATA%\Microsoft\AddIns\CSVReadWrite`, together with a copy of
  itself (used to uninstall) and a `version.txt`.
* It unblocks the copies it makes. Windows marks a downloaded file, and the files extracted from a
  downloaded zip, as coming from the internet, and the copies keep that mark. Excel won't load an
  add-in so marked, so the installer removes the mark from its copies (not from the files you
  downloaded). That is why it is worth checking the hashes before running the installer.
* It tells Excel to load the add-in when it starts, by adding an `OPEN` value under
  `HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\Excel\Options` (the same setting Excel writes
  when you tick an add-in in File > Options > Add-ins).
* It registers the add-in so that VBA can use it, under `HKEY_CURRENT_USER\Software\Classes`: the
  keys `CSVReadWrite.ComServer`, `CLSID\{ec7e0c5e-5b80-472e-b6f9-5ae6df450855}` and
  `TypeLib\{d85ebf58-dede-433e-ad43-c40752fce507}`.
* It lists the add-in in Windows' Settings > Apps, under
  `HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Uninstall\CSVReadWrite`.
* If version 1.0.2 was installed with the setup program that that release offered, it runs that
  installation's uninstaller first.
* It reads where `EXCEL.EXE` is, from the registry, to check that Excel is 64-bit, and starts
  Excel briefly, without showing it, to find out Excel's version.

Uninstalling, from Settings > Apps or by running `Install.ps1 -Uninstall`, removes all of the
above, and the file `CSVReadWrite.AddIn64-packed.intellisense.xml` that the add-in writes (see
below).

## What the add-in does

The add-in's source code is in
[`dotnet-addin/CSVReadWrite.AddIn/src`](https://github.com/PGS62/VBA-CSV/tree/main/dotnet-addin/CSVReadWrite.AddIn/src).
When it runs, it:

* reads the files you pass to `CSVRead`, and writes the files you pass to `CSVWrite`;
* connects to the internet only when the `FileName` you give `CSVRead` is a web address, to
  download that file to `%TEMP%\VBA-CSV\Downloads`;
* reads your Windows date settings (`HKEY_CURRENT_USER\Control Panel\International`), to
  interpret dates in the way Excel does;
* writes one file, `CSVReadWrite.AddIn64-packed.intellisense.xml`, next to itself, holding the
  function descriptions shown as you type a formula.

It sends no data anywhere, checks for no updates and collects no usage statistics. Apart from the
.NET Framework that comes with Windows, it uses one library, [Excel-DNA](https://excel-dna.net/)
(version 1.9.0, with Excel-DNA IntelliSense), which is open source and widely used to write Excel
add-ins in C#.

## Checking your download

Each release lists, in its release notes on the
[releases page](https://github.com/PGS62/VBA-CSV/releases), the SHA-256 hash of the zip you
download and of each of the three add-in files in it. A hash is a fingerprint of a file: change a
single byte of the file and the hash changes completely. To check the zip, run this in PowerShell
in the folder you downloaded it to (with the right version number), and compare the result with
the release notes:

```powershell
Get-FileHash CSVReadWrite-1.0.3.zip
```

and to check the add-in files, run this in the folder you extracted:

```powershell
Get-FileHash CSVReadWrite.AddIn64-packed.xll, CSVReadWrite.AddIn.dll, CSVReadWrite.AddIn.tlb
```

Matching hashes show that your files are the ones published, and weren't damaged or altered on
the way to you. They don't by themselves show that the published files were built from the
published source code. The next section does.

## Building the add-in yourself

The build is reproducible: built from the same source code with the same tools, the add-in comes
out byte for byte the same on any computer. Every change to the repository is rebuilt this way by
an [automated check](https://github.com/PGS62/VBA-CSV/actions/workflows/reproducible-addin.yml),
which fails unless the result is identical to the files in the repository. So you can build the
add-in from source and then either install your own build, or compare its hashes with the release
notes.

You need [Git for Windows](https://git-scm.com/download/win) and the .NET SDK version
**8.0.427** exactly (from Microsoft's
[.NET 8.0 downloads](https://dotnet.microsoft.com/download/dotnet/8.0); a different version may
produce a different, though equally valid, file). Excel isn't needed for the build. Then, in
PowerShell, with `v1.0.3` replaced by the release you want:

```powershell
git config --global core.autocrlf true
git clone --branch v1.0.3 https://github.com/PGS62/VBA-CSV.git
cd VBA-CSV\dotnet-addin\CSVReadWrite.AddIn
dotnet build -c Release
cd ..
git status --short dist
Get-FileHash dist\*
```

The build replaces the files in `dotnet-addin\dist` with its own. If `git status` prints nothing,
your build is identical to the published one, and the hashes match the release notes. The first
line gives the source files Windows line endings (Git for Windows' usual setting), which the
published build was made with.

To install your own build, close Excel and run:

```powershell
powershell -ExecutionPolicy Bypass -File installer\Install.ps1
```
