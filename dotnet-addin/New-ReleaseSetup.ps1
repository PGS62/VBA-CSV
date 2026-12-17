# Makes a setup program, CSVReadWrite-Setup-<version>.exe, from installer\CSVReadWrite.iss and the
# add-in's files in dist\, and prints the hashes block for the release notes (Get-ReleaseHashes.ps1),
# with the setup program's own hash added.
#
# Parked: release 1.0.2 offered the setup program, but Microsoft Defender's machine-learning
# detection flagged it (Trojan:Win32/Bearfoos.B!ml, a false positive), so from 1.0.3 releases
# offer the zip again (New-ReleaseZip.ps1). The setup program can return once it is code-signed.
# CI still builds it, to keep this script and CSVReadWrite.iss working.
#
# Run it on the commit being released, after a Release build, with dist\ committed:
#
#     powershell -NoProfile -ExecutionPolicy Bypass -File dotnet-addin\New-ReleaseSetup.ps1
#
# It needs Inno Setup 6.7.3 (winget install JRSoftware.InnoSetup --scope user). <version> is the
# add-in's version (AssemblyInformationalVersion in src\AssemblyInfo.cs).
#
# The setup program is reproducible: the installed files are given the release commit's date,
# rather than whenever they were checked out, so the same commit and the same Inno Setup version
# give the same file, byte for byte, on any PC (see the documentation's Security page).

param(
    [string]$OutFolder = (Join-Path $env:USERPROFILE "Downloads"),
    [string]$Iscc = ""
)

$ErrorActionPreference = "Stop"

if ($Iscc -eq "") {
    $Iscc = @((Join-Path $env:LOCALAPPDATA "Programs\Inno Setup 6\ISCC.exe"),
              (Join-Path ${env:ProgramFiles(x86)} "Inno Setup 6\ISCC.exe"),
              (Join-Path $env:ProgramFiles "Inno Setup 6\ISCC.exe")) |
        Where-Object { Test-Path $_ -PathType Leaf } | Select-Object -First 1
    if (-not $Iscc) { throw "Cannot find Inno Setup's ISCC.exe: install it with winget install JRSoftware.InnoSetup --scope user, or give -Iscc." }
}

# The release commit's date and time (UTC), for the installed files.
$utc = [DateTime]::Parse((git -C $PSScriptRoot log -1 --format=%cI HEAD)).ToUniversalTime()
$fileDate = $utc.ToString("yyyy-MM-dd")
$fileTime = $utc.ToString("HH:mm:ss")

$distDll = Join-Path $PSScriptRoot "dist\CSVReadWrite.AddIn.dll"
$version = (Get-Item $distDll).VersionInfo.ProductVersion
if (-not (Test-Path $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder | Out-Null }
$setup = Join-Path $OutFolder "CSVReadWrite-Setup-$version.exe"

& $Iscc /Q /DRelease "/DOutputDir=$OutFolder" "/DFileDate=$fileDate" "/DFileTime=$fileTime" (Join-Path $PSScriptRoot "installer\CSVReadWrite.iss")
if ($LASTEXITCODE -ne 0) { throw "ISCC failed (exit code $LASTEXITCODE)" }

[Console]::Error.WriteLine("Wrote $setup")
& (Join-Path $PSScriptRoot "Get-ReleaseHashes.ps1") -DownloadPath $setup
