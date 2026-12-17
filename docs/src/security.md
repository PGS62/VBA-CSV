# Security

An Excel add-in is a program. Once installed, it runs inside Excel every time Excel starts, with
the same access to your files and network that you have, and none of the restrictions Excel puts
on macros. Add-ins of this kind (`.xll` files) have been used to spread malware, so it is right to
be careful about installing one, and some organisations don't allow it at all.

This page sets out what the CSVReadWrite add-in and its installer do, and how you can check that
the files you install are the ones built from the public source code. If you would rather not
install an add-in, use the VBA version instead: it is a single module of readable source code
that you import into a workbook yourself, and needs no installer.

The add-in and its installer are not digitally signed, so Windows and Excel can't tell you who
published them, and Windows may warn you before running the installer ("Windows protected your
PC"). The checks below are the alternative.

## What the installer does

The installer, `CSVReadWrite-Setup-<version>.exe`, is made with [Inno Setup](https://jrsoftware.org/isinfo.php),
a free and widely used tool for building Windows installers, from a script,
[`CSVReadWrite.iss`](https://github.com/PGS62/VBA-CSV/blob/main/dotnet-addin/installer/CSVReadWrite.iss),
that you can read. It needs no administrator rights and changes nothing outside your own Windows
user profile:

* It copies three files, `CSVReadWrite.AddIn64-packed.xll`, `CSVReadWrite.AddIn.dll` and
  `CSVReadWrite.AddIn.tlb`, to `%APPDATA%\Microsoft\AddIns\CSVReadWrite`, together with
  `LICENSE.txt` and its uninstaller, `unins000.exe`.
* It tells Excel to load the add-in when it starts, by adding an `OPEN` value under
  `HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\Excel\Options` (the same setting Excel writes
  when you tick an add-in in File > Options > Add-ins).
* It registers the add-in so that VBA can use it, under `HKEY_CURRENT_USER\Software\Classes`: the
  keys `CSVReadWrite.ComServer`, `CLSID\{ec7e0c5e-5b80-472e-b6f9-5ae6df450855}` and
  `TypeLib\{d85ebf58-dede-433e-ad43-c40752fce507}`.
* It lists the add-in in Windows' Settings > Apps, under
  `HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Uninstall\{3F6D2A8E-5C41-4B7E-9A0D-8E2B7C1F4A63}_is1`.
* If version 1.0.0 or 1.0.1 was installed with the zip and `Install.cmd` that those releases
  offered, it removes that installation's Settings > Apps entry and the two files it left
  (`Install.ps1` and `version.txt`).

To decide what to do, it reads where `EXCEL.EXE` is, from the registry, and that file's version
and whether it is 64-bit. It checks whether Excel is running.

Uninstalling, from Settings > Apps, removes all of the above, and the file
`CSVReadWrite.AddIn64-packed.intellisense.xml` that the add-in writes (see below).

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
[releases page](https://github.com/PGS62/VBA-CSV/releases), the SHA-256 hash of the installer
you download and of each of the three add-in files it installs. A hash is a fingerprint of a file:
change a single byte of the file and the hash changes completely. To check the installer, run
this in PowerShell in the folder you downloaded it to (with the right version number), and
compare the result with the release notes:

```powershell
Get-FileHash CSVReadWrite-Setup-1.0.2.exe
```

and to check the add-in files once installed:

```powershell
cd $env:APPDATA\Microsoft\AddIns\CSVReadWrite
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
PowerShell, with `v1.0.2` replaced by the release you want:

```powershell
git config --global core.autocrlf true
git clone --branch v1.0.2 https://github.com/PGS62/VBA-CSV.git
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

To install your own build, close Excel and run the development installer, a PowerShell script
that installs the add-in in the same way as the setup program:

```powershell
powershell -ExecutionPolicy Bypass -File installer\Install.ps1
```

The installer is reproducible too. To rebuild it, install [Inno Setup](https://jrsoftware.org/isdl.php)
version **6.7.3** exactly (for example with `winget install JRSoftware.InnoSetup --version 6.7.3 --scope user`),
then, still in `dotnet-addin`:

```powershell
powershell -ExecutionPolicy Bypass -File New-ReleaseSetup.ps1 -OutFolder .
```

It prints the hashes of the add-in files and of the `CSVReadWrite-Setup-<version>.exe` it built,
which match the release notes.
