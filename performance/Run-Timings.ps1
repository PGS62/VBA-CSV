# Run-Timings.ps1
# Times CSVRead (the VBA module and the C# add-in) and Excel's IMPORTCSV on time-series CSV files of
# several sizes, for the documentation's Performance page. Writes the results as CSV.
#
# It makes the test files that don't exist yet (New-TimeSeriesCsv.ps1), then starts a new, hidden
# Excel of its own, loads the add-in from dotnet-addin\dist, puts modCSVReadWrite.bas, modTiming.bas
# and clsTimingEvents.cls into a new, unsaved workbook, and runs modTiming.StartTimings there. It
# quits that Excel at the end; any other Excel is left alone, but it is best to have no other work
# running while it times.
#
# Prerequisites: Excel with IMPORTCSV (in preview, at the time of writing, in the Beta Channel);
# the add-in built (dotnet build -c Release); Trust Center -> Macro Settings -> [x] Trust access to
# the VBA project object model.
#
#   Run-Timings.ps1                      all sizes, three runs each
#   Run-Timings.ps1 -Sizes 1000x10 -Runs 1

param(
    [string[]]$Sizes = @('1000x10', '10000x10', '100000x10', '1000000x10', '1000x100', '1000x1000', '1000x10000'),
    [int]$Runs = 3,
    [string]$DataFolder = (Join-Path $env:TEMP 'VBA-CSV\Performance'),
    [string]$ResultsFile = (Join-Path $PSScriptRoot 'results.csv')
)
$ErrorActionPreference = 'Stop'

$repo = Split-Path $PSScriptRoot
$xll = Join-Path $repo 'dotnet-addin\dist\CSVReadWrite.AddIn64-packed.xll'
$modules = @(
    (Join-Path $repo 'vba\VBA-CSV.xlsm\VBA\modCSVReadWrite.bas'),
    (Join-Path $PSScriptRoot 'modTiming.bas'),
    (Join-Path $PSScriptRoot 'clsTimingEvents.cls')
)
if (-not (Test-Path $xll)) { throw "Can't find $xll. Build the add-in first." }

# The test files. (With powershell -File, "-Sizes a,b" arrives as one string.)
$Sizes = $Sizes | ForEach-Object { $_ -split ',' } | Where-Object { $_ }
New-Item -ItemType Directory -Force $DataFolder | Out-Null
$specs = foreach ($s in $Sizes) {
    $rows, $cols = $s -split 'x' | ForEach-Object { [int]$_ }
    $path = Join-Path $DataFolder ("ts_{0}x{1}.csv" -f $rows, $cols)
    if (-not (Test-Path $path)) {
        Write-Host "Writing $path"
        & (Join-Path $PSScriptRoot 'New-TimeSeriesCsv.ps1') -Rows $rows -Cols $cols -Path $path | Out-Null
    }
    [pscustomobject]@{ Rows = $rows; Cols = $cols; Path = $path; Bytes = (Get-Item $path).Length }
}
# Read each file once, so that every timing finds it in Windows' file cache.
foreach ($s in $specs) { [void][IO.File]::ReadAllBytes($s.Path) }

# VBA's Import needs CRLF line endings; a checkout may have LF.
$importFolder = Join-Path $env:TEMP 'VBA-CSV\PerformanceImport'
New-Item -ItemType Directory -Force $importFolder | Out-Null
$imports = foreach ($m in $modules) {
    $target = Join-Path $importFolder (Split-Path $m -Leaf)
    $bytes = [IO.File]::ReadAllBytes($m)
    $text = [Text.Encoding]::GetEncoding(1252).GetString($bytes) -replace "`r?`n", "`r`n"
    [IO.File]::WriteAllBytes($target, [Text.Encoding]::GetEncoding(1252).GetBytes($text))
    $target
}

$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object Id)
$xl = New-Object -ComObject Excel.Application
$mine = @(Get-Process EXCEL | Where-Object { $before -notcontains $_.Id } | ForEach-Object Id)

# Excel rejects calls while it is busy; retry them.
function Invoke-Excel([scriptblock]$Call) {
    for ($i = 0; ; $i++) {
        try { return & $Call }
        catch {
            # RPC_E_CALL_REJECTED or RPC_E_SERVERCALL_RETRYLATER (the COM exception arrives wrapped)
            if ($_.Exception.ToString() -notmatch '0x80010001|0x8001010A' -or $i -ge 600) { throw }
            Start-Sleep -Milliseconds 500
        }
    }
}

try {
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    "Excel $($xl.Version) build $($xl.Build)"
    if (-not $xl.RegisterXLL($xll)) { throw "Excel didn't load $xll" }
    $wb = $xl.Workbooks.Add()
    $refs = $wb.VBProject.References
    [void]$refs.AddFromGuid('{420B2830-E718-11CF-893D-00A0C9054228}', 1, 0)   # Microsoft Scripting Runtime
    [void]$refs.AddFromGuid('{3F4DACA7-160D-11D2-A8E9-00104B365C9F}', 5, 5)   # Microsoft VBScript Regular Expressions 5.5
    [void]$refs.AddFromGuid('{B691E011-1797-432E-907A-4D8C69339129}', 6, 1)   # Microsoft ActiveX Data Objects 6.1
    foreach ($f in $imports) { [void]$wb.VBProject.VBComponents.Import($f) }
    $book = "'" + $wb.Name + "'!"

    $files = ($specs | ForEach-Object { "{0},{1},{2}" -f $_.Rows, $_.Cols, $_.Path }) -join '|'
    $tmpResults = Join-Path $importFolder 'results.csv'
    [void]$xl.Run($book + 'StartTimings', $files, $Runs, $tmpResults)

    $last = ''
    while (-not (Invoke-Excel { $xl.Run($book + 'TimingsDone') })) {
        Start-Sleep -Seconds 2
        $p = Invoke-Excel { $xl.Run($book + 'TimingsProgress') }
        if ($p -ne $last) { "$(Get-Date -Format HH:mm:ss) task $p"; $last = $p }
    }
    $build = $xl.Build
}
finally {
    try { $wb.Close($false) } catch {}
    try { $xl.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($xl)
    Start-Sleep -Seconds 3
    foreach ($p in $mine) { if (Get-Process -Id $p -ErrorAction SilentlyContinue) { Stop-Process -Id $p -Force } }
}

# Add the file sizes and the PC to the results.
$cpu = (Get-CimInstance Win32_Processor | Select-Object -First 1).Name.Trim()
$ram = [math]::Round((Get-CimInstance Win32_ComputerSystem).TotalPhysicalMemory / 1GB)
$results = Import-Csv $tmpResults | ForEach-Object {
    $r = $_
    $spec = $specs | Where-Object { $_.Rows -eq [int]$r.Rows -and $_.Cols -eq [int]$r.Cols }
    $r | Add-Member -NotePropertyName Bytes -NotePropertyValue $spec.Bytes -PassThru
}
$results | Export-Csv $ResultsFile -NoTypeInformation
@"
Date: $(Get-Date -Format 'yyyy-MM-dd HH:mm')
Excel build: 16.0.$build
Add-in: $((Get-Item (Join-Path $repo 'dotnet-addin\dist\CSVReadWrite.AddIn.dll')).VersionInfo.ProductVersion)
CPU: $cpu
RAM: $ram GB
Runs: $Runs
"@ | Set-Content ([IO.Path]::ChangeExtension($ResultsFile, '.txt'))
"Wrote $ResultsFile"
$results | Group-Object Method, Rows, Cols | ForEach-Object {
    $t = $_.Group | Where-Object { [double]$_.Seconds -ge 0 } | ForEach-Object { [double]$_.Seconds } | Measure-Object -Minimum
    "{0,-30} best {1:0.000} s" -f $_.Name, $t.Minimum
}
