# Compare-CSVRead.ps1
# Compares the C# CSVRead (the installed add-in, through COM) with the VBA original
# (vba\VBA-CSV.xlsm\VBA\modCSVReadWrite.bas, unmodified) and, with -Benchmark, times them.
#
# Runs in its own invisible Excel, in a new workbook that is never saved: it imports
# modCSVReadWrite.bas and modCompare.bas there and calls modCompare's functions.
#
#   -Benchmark   also time VBA against C# (COM early- and late-bound, and worksheet formulas)
#   -Reps n      repetitions per timing (default 3)
#   -MaxBytesForVariants n   files up to this size are also compared with ~20 argument variants
#
# Prerequisites: the add-in built (Release) and installed with Excel closed; Trust Center ->
# Macro Settings -> [x] Trust access to the VBA project object model.

param(
    [switch]$Benchmark,
    [int]$Reps = 3,
    [int]$MaxBytesForVariants = 300000,
    # ConvertTypes for the timings: FALSE (the default) or a string such as "NDB"
    [string]$ConvertTypes = "",
    [switch]$SkipComparison,
    # Compare CSVWrite (instead of CSVRead)
    [switch]$Write,
    # Don't load the XLL (the comparison only needs the COM server; the worksheet timings need it)
    [switch]$NoXll,
    # Time CSVWrite (VBA, COM, worksheet) on generated data
    [switch]$WriteBenchmark
)

$ErrorActionPreference = "Stop"

$repo = (Resolve-Path (Join-Path $PSScriptRoot "..\..")).Path
$testFolder = Join-Path $repo "testfiles\"
$distDll = Join-Path $PSScriptRoot "..\dist\CSVReadWrite.AddIn.dll"
$installDir = Join-Path $env:APPDATA "Microsoft\AddIns\CSVReadWrite"
$installedDll = Join-Path $installDir "CSVReadWrite.AddIn.dll"
$installedXll = Join-Path $installDir "CSVReadWrite.AddIn64-packed.xll"

# CreateObject loads the installed DLL, not dist's: make sure that is the latest build.
if (-not (Test-Path $installedDll) -or
    (Get-FileHash $installedDll).Hash -ne (Get-FileHash $distDll).Hash) {
    throw "The installed CSVReadWrite.AddIn.dll differs from dotnet-addin\dist. Close Excel and run dotnet-addin\installer\Install.ps1, then re-run."
}

# The modules to import, with CRLF line endings (the VBE needs them), in a temp folder.
$work = Join-Path $env:TEMP "CSVReadWrite-compare"
New-Item -ItemType Directory -Force -Path $work | Out-Null
$latin1 = [Text.Encoding]::GetEncoding(1252)
foreach ($src in @((Join-Path $repo "vba\VBA-CSV.xlsm\VBA\modCSVReadWrite.bas"), (Join-Path $PSScriptRoot "modCompare.bas"))) {
    $text = [IO.File]::ReadAllText($src, $latin1) -replace "`r?`n", "`r`n"
    [IO.File]::WriteAllText((Join-Path $work (Split-Path $src -Leaf)), $text, $latin1)
}

$excel = New-Object -ComObject Excel.Application
Add-Type -Namespace Win32 -Name User32 -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint processId);'
$excelPid = [uint32]0
[void][Win32.User32]::GetWindowThreadProcessId([System.IntPtr]$excel.Hwnd, [ref]$excelPid)
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.AutomationSecurity = 1  # msoAutomationSecurityLow

# Excel rejects calls while busy (RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER): retry.
function Invoke-WhenExcelReady([scriptblock]$Call) {
    for ($i = 0; $i -lt 100; $i++) {
        try { return & $Call }
        catch {
            if ($_.Exception.Message -notmatch "0x80010001|0x8001010A|rejected") { throw }
            Start-Sleep -Milliseconds 200
        }
    }
    throw "Excel stayed busy"
}

try {
    if (-not $NoXll) {
        if (-not (Invoke-WhenExcelReady { $excel.RegisterXLL($installedXll) })) { throw "RegisterXLL failed: $installedXll" }
    }
    $wb = Invoke-WhenExcelReady { $excel.Workbooks.Add() }
    $project = $wb.VBProject
    # The references modCSVReadWrite.bas needs, and the add-in's type library.
    [void]$project.References.AddFromGuid("{420B2830-E718-11CF-893D-00A0C9054228}", 1, 0)  # Scripting
    [void]$project.References.AddFromGuid("{3F4DACA7-160D-11D2-A8E9-00104B365C9F}", 5, 5)  # VBScript_RegExp_55
    [void]$project.References.AddFromGuid("{B691E011-1797-432E-907A-4D8C69339129}", 6, 1)  # ADODB
    [void]$project.References.AddFromGuid("{d85ebf58-dede-433e-ad43-c40752fce507}", 1, 0)  # CSVReadWrite
    [void]$project.VBComponents.Import((Join-Path $work "modCSVReadWrite.bas"))
    [void]$project.VBComponents.Import((Join-Path $work "modCompare.bas"))
    $book = "'" + $wb.Name + "'!"

    if ($Write) {
        Write-Host "Comparing VBA and C# CSVWrite ..."
        $start = Get-Date
        $log = Invoke-WhenExcelReady { $excel.Run($book + "modCompare.RunWriteComparisons") }
        Write-Host $log
        Write-Host ("Comparison took {0:N0} s" -f ((Get-Date) - $start).TotalSeconds)
    }
    elseif (-not $SkipComparison) {
        Write-Host "Comparing VBA and C# CSVRead on $testFolder ..."
        $start = Get-Date
        $log = Invoke-WhenExcelReady { $excel.Run($book + "modCompare.RunComparisons", $testFolder, $MaxBytesForVariants) }
        Write-Host $log
        Write-Host ("Comparison took {0:N0} s" -f ((Get-Date) - $start).TotalSeconds)
    }

    if ($Benchmark) {
        # Generated files, in the temp folder
        $gen = Join-Path $work "bench"
        New-Item -ItemType Directory -Force -Path $gen | Out-Null
        $rnd = New-Object System.Random 1
        $specs = @(
            @{ Name = "numbers_100000x10.csv"; Rows = 100000; Cols = 10; Field = { $rnd.NextDouble().ToString("R", [Globalization.CultureInfo]::InvariantCulture) } },
            @{ Name = "quoted_100000x10.csv"; Rows = 100000; Cols = 10; Field = { '"text, with ""quotes"" ' + $rnd.Next(1000) + '"' } },
            @{ Name = "short_1000x1000.csv"; Rows = 1000; Cols = 1000; Field = { [string]$rnd.Next(100) } }
        )
        foreach ($s in $specs) {
            $path = Join-Path $gen $s.Name
            if (-not (Test-Path $path)) {
                $sb = New-Object System.Text.StringBuilder
                $fields = New-Object string[] $s.Cols
                for ($r = 0; $r -lt $s.Rows; $r++) {
                    for ($c = 0; $c -lt $s.Cols; $c++) { $fields[$c] = & $s.Field }
                    [void]$sb.Append([string]::Join(",", $fields)).Append("`r`n")
                }
                [IO.File]::WriteAllText($path, $sb.ToString(), [Text.Encoding]::ASCII)
            }
        }

        $files = @((Join-Path $testFolder "pandas_zeros.csv"), (Join-Path $testFolder "Fielding.csv"),
            (Join-Path $testFolder "FL_insurance_sample.csv"), (Join-Path $testFolder "SacramentocrimeJanuary2006.csv"),
            (Join-Path $testFolder "Chars_1_to_65535_UTF-16_LE_BOM.csv")) +
            @($specs | ForEach-Object { Join-Path $gen $_.Name })

        Write-Host ""
        $ctLabel = if ($ConvertTypes -eq "") { "FALSE" } else { $ConvertTypes }
        $ctArg = if ($ConvertTypes -eq "") { $false } else { $ConvertTypes }
        # e.g. , "NDB" - the ConvertTypes argument of the worksheet formulas
        $ctFormula = if ($ConvertTypes -eq "") { "" } else { ", ""$ConvertTypes""" }
        Write-Host "Seconds per call, mean of $Reps, interleaved (ConvertTypes $ctLabel):"
        Write-Host "File`tRows x cols`tVBA`tC# early`tC# late`tSpeed-up`tResults"
        foreach ($f in $files) {
            Write-Host (Invoke-WhenExcelReady { $excel.Run($book + "modCompare.TimeFile", $f, $Reps, $ctArg) })
        }

        # =CSVRead entered now is the VBA function imported above (a formula entered in the session
        # calls the workbook's own function); the add-in's is reached through its hidden alias CSVRead_DNA.
        Write-Host ""
        Write-Host "Worksheet formula, seconds per calculation, mean of ${Reps}:"
        foreach ($f in $files) {
            $leaf = Split-Path $f -Leaf
            $vbaF = "=CSVRead(""$f""$ctFormula)"
            $dnaF = "=CSVRead_DNA(""$f""$ctFormula)"
            $tV = Invoke-WhenExcelReady { $excel.Run($book + "modCompare.TimeFormula", $vbaF, $Reps) }
            $tD = Invoke-WhenExcelReady { $excel.Run($book + "modCompare.TimeFormula", $dnaF, $Reps) }
            Write-Host "$leaf`tVBA $tV`tC# $tD"
        }
    }

    if ($WriteBenchmark) {
        Write-Host ""
        Write-Host "CSVWrite to file, seconds per call, mean of ${Reps}:"
        foreach ($spec in @(@("random", 1000, 1000), @("round", 1000, 1000), @("text", 1000, 1000), @("round", 10, 10))) {
            Write-Host (Invoke-WhenExcelReady { $excel.Run($book + "modCompare.TimeWrite", $spec[0], $spec[1], $spec[2], $Reps) })
        }
    }

    Invoke-WhenExcelReady { $wb.Close($false) }
} finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    # An Excel started by automation doesn't exit while ExcelDna.IntelliSense 1.9 is loaded.
    # End it - this is only ever the Excel started above.
    if ($excelPid -ne 0) {
        $process = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
        if ($process -and -not $process.WaitForExit(5000)) {
            Stop-Process -Id $excelPid -Force -ErrorAction SilentlyContinue
        }
    }
}
