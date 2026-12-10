# Run-SmokeTest.ps1
# TEMPORARY (Phase 1 of the port): checks the installed add-in end to end in a fresh, invisible
# Excel - the worksheet function CSVReadWriteSmokeTest, and the COM method of the same name
# called from VBA both late-bound (CreateObject) and early-bound (Tools > References).
#
# Nothing is saved: the VBA is put into a new, unsaved workbook in this script's own Excel.
#
# Prerequisites:
#   - dotnet build -c Release in dotnet-addin\CSVReadWrite.AddIn (refreshes dotnet-addin\dist)
#   - Excel closed, then dotnet-addin\installer\Install.ps1
#   - Excel Trust Center -> Macro Settings -> [x] Trust access to the VBA project object model

$ErrorActionPreference = "Stop"

$distDll = Join-Path $PSScriptRoot "..\dist\CSVReadWrite.AddIn.dll"
$installDir = Join-Path $env:APPDATA "Microsoft\AddIns\CSVReadWrite"
$installedDll = Join-Path $installDir "CSVReadWrite.AddIn.dll"
$installedXll = Join-Path $installDir "CSVReadWrite.AddIn64-packed.xll"

# CreateObject loads the installed DLL, not dist's, so a rebuilt but uninstalled dist would
# test the old code.
if (-not (Test-Path $installedDll) -or
    (Get-FileHash $installedDll).Hash -ne (Get-FileHash $distDll).Hash) {
    throw "The installed CSVReadWrite.AddIn.dll differs from dotnet-addin\dist. Close Excel and run dotnet-addin\installer\Install.ps1, then re-run."
}

$vba = @'
Option Explicit

' Describes a result: an error string as it is, an array as its bounds and contents.
Private Function Describe(r As Variant) As String
    Dim i As Long, j As Long, s As String
    If Not IsArray(r) Then
        Describe = "scalar: " & CStr(r)
        Exit Function
    End If
    s = "(" & LBound(r, 1) & " To " & UBound(r, 1) & ", " & LBound(r, 2) & " To " & UBound(r, 2) & ")"
    For i = LBound(r, 1) To UBound(r, 1)
        s = s & " | " & r(i, 1) & "=" & r(i, 2)
    Next i
    Describe = s
End Function

Public Function SmokeLate() As String
    Dim o As Object, r As Variant, s As String
    Set o = CreateObject("CSVReadWrite.ComServer")
    r = o.CSVReadWriteSmokeTest(Array(1, 2, 3))
    s = "array arg: " & Describe(r)
    r = o.CSVReadWriteSmokeTest()
    s = s & vbLf & "omitted: " & Describe(r)
    r = o.CSVReadWriteSmokeTest("error")
    s = s & vbLf & "error: " & Describe(r)
    SmokeLate = s
End Function

Public Function SmokeEarly() As String
    Dim o As New CSVReadWrite.ComServer, r As Variant, s As String
    Dim a(1 To 2, 1 To 3) As Variant
    r = o.CSVReadWriteSmokeTest(a)
    s = "array arg: " & Describe(r)
    r = o.CSVReadWriteSmokeTest()
    s = s & vbLf & "omitted: " & Describe(r)
    r = o.CSVReadWriteSmokeTest("error")
    s = s & vbLf & "error: " & Describe(r)
    SmokeEarly = s
End Function
'@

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

$failures = 0
function Check([string]$Name, [bool]$Ok, $Observed) {
    if ($Ok) { Write-Host "PASS $Name" }
    else { Write-Host "FAIL $Name - observed: $Observed"; $script:failures++ }
}

try {
    # An Excel started by automation doesn't load the add-ins listed in the registry.
    $registered = Invoke-WhenExcelReady { $excel.RegisterXLL($installedXll) }
    Check "RegisterXLL $installedXll" ([bool]$registered) $registered

    $wb = Invoke-WhenExcelReady { $excel.Workbooks.Add() }
    $ws = $wb.Worksheets.Item(1)

    # --- Worksheet path. Setting Formula2 returns once the cell has calculated.
    $ws.Range("D1:F2").Value2 = 7
    $ws.Range("A1").Formula2 = "=CSVReadWriteSmokeTest(D1:F2)"
    $v = $ws.Range("A1:B4").Value2
    Check "worksheet: Caller" ($v[2, 2] -eq "Worksheet") $v[2, 2]
    Check "worksheet: Version" ($v[1, 2] -like "0.*") $v[1, 2]
    Check "worksheet: range arrives as a 2x3 zero-based array" ($v[4, 2] -eq "(0 To 1, 0 To 2)") $v[4, 2]
    $ws.Range("A1").Formula2 = "=CSVReadWriteSmokeTest()"
    Check "worksheet: omitted argument arrives as null" ($ws.Range("B3").Value2 -eq "(none)") $ws.Range("B3").Value2
    $ws.Range("A1").Formula2 = "=CSVReadWriteSmokeTest(H1)"
    Check "worksheet: blank cell arrives as null" ($ws.Range("B3").Value2 -eq "(none)") $ws.Range("B3").Value2
    $ws.Range("A1").Formula2 = "=CSVReadWriteSmokeTest(""error"")"
    Check "worksheet: error string" ($ws.Range("A1").Value2 -like "#CSVReadWriteSmokeTest: *!") $ws.Range("A1").Value2
    $ws.Range("A1").Formula2 = "=CSVReadWriteSmokeTest(1/0)"
    Check "worksheet: #DIV/0! passed through" ($ws.Range("A1").Text -eq "#DIV/0!") $ws.Range("A1").Text

    # --- VBA path, late- and early-bound.
    $project = $wb.VBProject
    [void]$project.References.AddFromGuid("{d85ebf58-dede-433e-ad43-c40752fce507}", 1, 0)
    $module = $project.VBComponents.Add(1)  # vbext_ct_StdModule
    # With "Require Variable Declaration" on, a new module already holds Option Explicit, and a
    # second one would not compile. The VBE also needs CRLF line endings (a here-string has LF).
    $code = $module.CodeModule
    if ($code.CountOfLines -gt 0) { $code.DeleteLines(1, $code.CountOfLines) }
    $code.AddFromString(($vba -replace "`r?`n", "`r`n"))
    $moduleName = $module.Name

    foreach ($binding in @("Late", "Early")) {
        $s = [string](Invoke-WhenExcelReady { $excel.Run("'" + $wb.Name + "'!$moduleName.Smoke$binding") })
        Write-Host "--- VBA $binding-bound:"
        Write-Host $s
        Check "VBA ${binding}: result is 1-based" ($s -match "array arg: \(1 To 4, 1 To 2\)") $s
        Check "VBA ${binding}: Caller is COM" ($s -match "Caller=COM") $s
        Check "VBA ${binding}: omitted argument arrives as null" ($s -match "omitted: .*DataType=\(none\)") $s
        Check "VBA ${binding}: error string" ($s -match "error: scalar: #CSVReadWriteSmokeTest: .*!") $s
        # The core sees a VBA array with its own bounds: Array(1, 2, 3) is (0 To 2), a(1 To 2, 1 To 3) is 1-based.
        $expectedShape = $(if ($binding -eq "Late") { "DataShape=\(0 To 2\)" } else { "DataShape=\(1 To 2, 1 To 3\)" })
        Check "VBA ${binding}: array argument keeps its bounds" ($s -match $expectedShape) $s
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

Write-Host ""
if ($failures -eq 0) { Write-Host "SMOKE TEST PASSED"; exit 0 }
Write-Host "SMOKE TEST: $failures FAILURE(S)"
exit 1
