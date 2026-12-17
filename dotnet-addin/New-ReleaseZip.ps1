# Makes the zip that a release offers for download: the add-in's files from dist\, the
# installer (Install.cmd, which runs Install.ps1) and the licence, all in one folder. Users
# extract it and double-click Install.cmd (see the documentation's page Installing the C# add-in).
#
# Run it on the commit being released, after a Release build, with dist\ committed:
#
#     powershell -NoProfile -ExecutionPolicy Bypass -File dotnet-addin\New-ReleaseZip.ps1
#
# It writes CSVReadWrite-<version>.zip to -OutFolder (default: your Downloads folder), where
# <version> is the add-in's version (AssemblyInformationalVersion in src\AssemblyInfo.cs), and
# then prints the hashes block for the release notes (Get-ReleaseHashes.ps1), with the zip's
# own hash added.

param(
    [string]$OutFolder = (Join-Path $env:USERPROFILE "Downloads")
)

$ErrorActionPreference = "Stop"

$distDir = Join-Path $PSScriptRoot "dist"
$installerDir = Join-Path $PSScriptRoot "installer"
$version = (Get-Item (Join-Path $distDir "CSVReadWrite.AddIn.dll")).VersionInfo.ProductVersion
$name = "CSVReadWrite-$version"

$files = @(
    (Join-Path $installerDir "Install.cmd"),
    (Join-Path $installerDir "Install.ps1"),
    (Join-Path $distDir "CSVReadWrite.AddIn64-packed.xll"),
    (Join-Path $distDir "CSVReadWrite.AddIn.dll"),
    (Join-Path $distDir "CSVReadWrite.AddIn.tlb"),
    (Join-Path $PSScriptRoot "..\LICENSE")
)

# Built in a folder of its own name, so the zip extracts to one folder.
$stage = Join-Path ([IO.Path]::GetTempPath()) ([Guid]::NewGuid().ToString())
$folder = Join-Path $stage $name
New-Item -ItemType Directory -Path $folder | Out-Null
try {
    foreach ($f in $files) { Copy-Item -Path $f -Destination $folder }
    Rename-Item -Path (Join-Path $folder "LICENSE") -NewName "LICENSE.txt"
    if (-not (Test-Path $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder | Out-Null }
    $zip = Join-Path $OutFolder "$name.zip"
    if (Test-Path $zip) { Remove-Item $zip }
    # Entry by entry: Compress-Archive and ZipFile.CreateFromDirectory, in Windows PowerShell
    # 5.1, write "\" in the zip's paths, which the zip format doesn't allow.
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $archive = [IO.Compression.ZipFile]::Open($zip, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($f in Get-ChildItem -Path $folder -File | Sort-Object Name) {
            [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive, $f.FullName, "$name/$($f.Name)",
                [IO.Compression.CompressionLevel]::Optimal) | Out-Null
        }
    } finally {
        $archive.Dispose()
    }
} finally {
    Remove-Item -Path $stage -Recurse -Force
}

[Console]::Error.WriteLine("Wrote $zip")
& (Join-Path $PSScriptRoot "Get-ReleaseHashes.ps1") -DownloadPath $zip
