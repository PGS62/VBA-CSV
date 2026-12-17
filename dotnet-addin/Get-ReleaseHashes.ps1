# Prints the SHA-256 hashes of the add-in's files in dotnet-addin\dist\, as a Markdown block to
# paste into a release's notes on GitHub. The documentation's Security page
# (docs/src/security.md) tells users to compare these with Get-FileHash, or with their own build.
#
# Run it on the commit being released, after a Release build, with dist\ committed:
#
#     powershell -NoProfile -ExecutionPolicy Bypass -File dotnet-addin\Get-ReleaseHashes.ps1
#
# It warns if dist\ has uncommitted changes, since the hashes would then not match the release.
# New-ReleaseSetup.ps1 runs it with -SetupPath, to list the setup program's hash too.

param(
    [string]$SetupPath = ""
)

$ErrorActionPreference = "Stop"

$distDir = Join-Path $PSScriptRoot "dist"
$files = @("CSVReadWrite.AddIn64-packed.xll", "CSVReadWrite.AddIn.dll", "CSVReadWrite.AddIn.tlb")

$changes = git -C $PSScriptRoot status --porcelain -- dist
if ($changes) {
    [Console]::Error.WriteLine("WARNING: dotnet-addin\dist has uncommitted changes - these hashes won't match the release:")
    [Console]::Error.WriteLine(($changes -join "`n"))
}
$commit = git -C $PSScriptRoot rev-parse --short HEAD

Write-Output "### SHA-256 hashes"
Write-Output ""
Write-Output "Built from commit $commit. To check a downloaded file, run ``Get-FileHash <file>`` in PowerShell;"
Write-Output "to check the build itself, see https://pgs62.github.io/VBA-CSV/stable/security/."
Write-Output ""
Write-Output '```'
foreach ($f in $files) {
    $path = Join-Path $distDir $f
    if (-not (Test-Path $path -PathType Leaf)) { throw "Cannot find $path" }
    $hash = (Get-FileHash -Algorithm SHA256 -Path $path).Hash
    Write-Output ("{0}  {1}" -f $hash, $f)
}
if ($SetupPath -ne "") {
    Write-Output ("{0}  {1}" -f (Get-FileHash -Algorithm SHA256 -Path $SetupPath).Hash, (Split-Path $SetupPath -Leaf))
}
Write-Output '```'
