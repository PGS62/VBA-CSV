# CSVReadWrite add-in (C#/Excel-DNA)

A port of `modCSVReadWrite.bas` to C#, as an Excel-DNA add-in. Work in progress on the
`dev` branch.

CSVReadWrite has two entry points into the same code:

- **Worksheet functions**, from the packed `.xll`.
- **VBA**, through the COM class `CSVReadWrite.ComServer`. VBA code can use it late-bound
  (`CreateObject("CSVReadWrite.ComServer")`) or early-bound (Tools > References > CSVReadWrite).

From VBA, `vbNullString` (and a `String` variable that has never been assigned) reaches the COM
class as if the argument were omitted, not as `""`, because .NET can't tell a null string from
Empty. Where an empty string matters, as for `ShowMissingsAs`, pass `""` instead.

## Build

Needs the .NET SDK version pinned in `global.json`, exactly. Build from a CRLF checkout:
on Windows, `* text=auto` in `.gitattributes` gives one whatever `core.autocrlf` is set to.

```
cd dotnet-addin\CSVReadWrite.AddIn
dotnet build -c Release
```

A Release build also refreshes `dist\` (see `Update-Dist.ps1`). `dist\` is committed, and CI
rebuilds it and fails if it differs. So after any edit under `CSVReadWrite.AddIn\`, even to a
comment, rebuild before committing.

Don't add `eol=crlf` rules to `.gitattributes`. Line endings reach the build output, so
reproducibility depends on building from a CRLF checkout.

## Test

```
dotnet run --project CSVReadWrite.AddIn.TestHarness
powershell -ExecutionPolicy Bypass -File vba\Run-SmokeTest.ps1
```

The harness tests the core without Excel. `Run-SmokeTest.ps1` needs the add-in installed. It
runs in its own hidden Excel and checks the installed add-in from a worksheet and from VBA. It
also needs Trust Center > Macro Settings > "Trust access to the VBA project object model".

## Install

Close Excel, then run:

```
powershell -ExecutionPolicy Bypass -File installer\Install.ps1
```

This installs the build in `dist\`, per-user, with no admin rights. Uninstall with `-Uninstall`,
or from Windows' Settings > Apps. The add-in needs 64-bit Excel. It replaces an install made by
the setup program that release 1.0.2 offered.

## Release

After a Release build with `dist\` committed, make the zip that users download and the hashes
for the release notes:

```
powershell -ExecutionPolicy Bypass -File New-ReleaseZip.ps1
```

It writes `CSVReadWrite-<version>.zip` to your Downloads folder, named from
`AssemblyInformationalVersion` in `src\AssemblyInfo.cs`, and prints the SHA-256 block to paste
into the release notes. The zip holds `Install.cmd`, `Install.ps1`, the three files from
`dist\` and the licence; `Install.ps1` finds the add-in files beside itself. Users' instructions
are on the documentation site's pages Installing the C# add-in and Security.

### The setup program (parked)

Release 1.0.2 offered a setup program instead of the zip, `CSVReadWrite-Setup-<version>.exe`,
made with Inno Setup 6.7.3 from `installer\CSVReadWrite.iss` by `New-ReleaseSetup.ps1`. Microsoft
Defender's machine-learning detection flagged it as `Trojan:Win32/Bearfoos.B!ml`, a false
positive common with unsigned installers, so releases went back to the zip. CI still builds the
setup program (it is reproducible: the same commit and Inno Setup version give the same file).
It can return once it is code-signed; its user documentation is in the v1.0.2 versions of
`docs/src/install-addin.md` and `docs/src/security.md`.
