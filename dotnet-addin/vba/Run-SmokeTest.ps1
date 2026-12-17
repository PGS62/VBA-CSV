# Run-SmokeTest.ps1
# Checks the installed add-in end to end in a fresh, invisible Excel: the worksheet functions
# CSVRead and CSVWrite (and their hidden aliases CSVRead_DNA and CSVWrite_DNA), and the COM methods CSVRead and CSVWrite called from VBA both
# late-bound (CreateObject) and early-bound (Tools > References). A check of the install and of
# the marshalling on each path; the tests of CSVRead and CSVWrite themselves are in VBA-CSV.xlsm.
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

# What CSVRead() and CSVWrite() (no arguments) and the COM class's Version give.
$versionLine = "CSVReadWrite $((Get-Item $installedDll).VersionInfo.ProductVersion) (C# add-in). Documentation: https://pgs62.github.io/VBA-CSV/stable/"

# Each function returns one line per check: "name|observed", checked below.
$vba = @'
Option Explicit

Private Function Describe(r As Variant) As String
    Dim i As Long, j As Long, s As String
    If Not IsArray(r) Then
        Describe = TypeName(r) & " " & CStr(r)
        Exit Function
    End If
    s = "(" & LBound(r, 1) & " To " & UBound(r, 1) & ", " & LBound(r, 2) & " To " & UBound(r, 2) & ")"
    For i = LBound(r, 1) To UBound(r, 1)
        For j = LBound(r, 2) To UBound(r, 2)
            s = s & " " & TypeName(r(i, j)) & ":" & CStr(r(i, j))
        Next j
    Next i
    Describe = s
End Function

Private Function Checks(o As Object) As String
    Dim r As Variant, s As String, hr As Variant
    r = o.CSVRead("a,b" & vbLf & "1,2024-01-31" & vbLf, True)
    s = "read|" & Describe(r)
    r = o.CSVRead("a,b" & vbLf & "1,2" & vbLf, True, , , , , , 1, , , , , , , , , , , hr)
    s = s & vbLf & "headerrow|" & Describe(hr)
    r = o.CSVWrite(Array(1, "x", True))
    s = s & vbLf & "write|" & Replace(r, vbLf, "\n")
    r = o.CSVWrite(1, , , , , """x")
    s = s & vbLf & "error|" & r
    r = o.CSVRead("a,,b")
    s = s & vbLf & "missing|" & Describe(r)
    s = s & vbLf & "version|" & o.Version
    Checks = s
End Function

Public Function SmokeLate() As String
    SmokeLate = Checks(CreateObject("CSVReadWrite.ComServer"))
End Function

Public Function SmokeEarly() As String
    ' Early-bound calls, omitted arguments included (they arrive as DISP_E_PARAMNOTFOUND).
    Dim o As New CSVReadWrite.ComServer, r As Variant, s As String, hr As Variant
    r = o.CSVRead("a,b" & vbLf & "1,2024-01-31" & vbLf, True)
    s = "read|" & Describe(r)
    r = o.CSVRead("a,b" & vbLf & "1,2" & vbLf, True, HeaderRowNum:=1, HeaderRow:=hr)
    s = s & vbLf & "headerrow|" & Describe(hr)
    r = o.CSVWrite(Array(1, "x", True))
    s = s & vbLf & "write|" & Replace(r, vbLf, "\n")
    r = o.CSVWrite(1, Delimiter:="""x")
    s = s & vbLf & "error|" & r
    r = o.CSVRead("a,,b")
    s = s & vbLf & "missing|" & Describe(r)
    s = s & vbLf & "version|" & o.Version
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
    $ws.Range("D1").Value2 = "a"; $ws.Range("E1").Value2 = "b"
    $ws.Range("D2").Value2 = 1.5; $ws.Range("E2").Formula = "=DATE(2024,1,31)"
    $ws.Range("A1").Formula2 = "=CSVWrite(D1:E2)"
    $expected = "`"a`",`"b`"`n1.5,2024-01-31`n"
    Check "worksheet: CSVWrite of a range (date cell written as a date)" ($ws.Range("A1").Value2 -ceq $expected) $ws.Range("A1").Value2
    $ws.Range("A3").Formula2 = "=CSVRead(A1,TRUE)"
    $v = $ws.Range("A3:B4").Value2
    Check "worksheet: CSVRead spills a converted 2x2" ($v[1, 1] -eq "a" -and $v[2, 1] -eq 1.5 -and $v[2, 2] -eq 45322) ($v | Out-String)
    $ws.Range("A6").Formula2 = "=CSVWrite(1,,,,,""""""x"")"
    Check "worksheet: error string" ($ws.Range("A6").Value2 -eq "#CSVWrite: Delimiter cannot start with a double quote, line feed or carriage return!") $ws.Range("A6").Value2
    $ws.Range("A7").Formula2 = "=CSVRead(1/0)"
    Check "worksheet: an argument of the wrong type gives an error naming it" ($ws.Range("A7").Value2 -eq "#CSVRead: FileName must be a string, but is #DIV/0!!") $ws.Range("A7").Text
    $ws.Range("A8").Formula2 = "=CSVWrite_DNA(1.5)&CSVRead_DNA(""x"")"
    Check "worksheet: the hidden aliases CSVWrite_DNA and CSVRead_DNA" ($ws.Range("A8").Value2 -eq "1.5`nx") $ws.Range("A8").Value2
    # ShowMissingsAs defaults to "" on the worksheet (Empty would spill as 0 and count in AVERAGE),
    # also when given as a blank cell (Z1); an explicit value still applies. Arg 16 = 15 commas.
    $ws.Range("A9").Formula2 = "=ISTEXT(INDEX(CSVRead(""a,,b""),1,2))"
    Check "worksheet: a missing field is """" when ShowMissingsAs is omitted" ($ws.Range("A9").Value2 -eq $true) $ws.Range("A9").Text
    # (AVERAGE of the array itself skips Empty; of the spilled cells, an Empty spilled as 0 counts.)
    $ws.Range("A15").Formula2 = "=CSVRead(""1,,3"",TRUE)"
    $ws.Range("A10").Formula2 = "=AVERAGE(A15#)"
    Check "worksheet: AVERAGE of the spilled cells ignores missing fields" ($ws.Range("A10").Value2 -eq 2) $ws.Range("A10").Text
    $ws.Range("A11").Formula2 = "=ISTEXT(INDEX(CSVRead(""a,,b"",,,,,,,,,,,,,,,Z1),1,2))"
    Check "worksheet: a missing field is """" when ShowMissingsAs is a blank cell" ($ws.Range("A11").Value2 -eq $true) $ws.Range("A11").Text
    $ws.Range("A12").Formula2 = "=LET(x,INDEX(CSVRead(""a,b""&CHAR(10)&""c""),2,2),AND(ISTEXT(x),x=""""))"
    Check "worksheet: short lines are padded with """"" ($ws.Range("A12").Value2 -eq $true) $ws.Range("A12").Text
    $ws.Range("A13").Formula2 = "=INDEX(CSVRead(""a,,b"",,,,,,,,,,,,,,,0),1,2)"
    # With no arguments, CSVRead and CSVWrite return the version line; a blank cell isn't "no arguments".
    $ws.Range("A16").Formula2 = "=CSVRead()"
    Check "worksheet: CSVRead() gives the version" ($ws.Range("A16").Value2 -ceq $versionLine) $ws.Range("A16").Text
    $ws.Range("A17").Formula2 = "=CSVWrite()"
    Check "worksheet: CSVWrite() gives the version" ($ws.Range("A17").Value2 -ceq $versionLine) $ws.Range("A17").Text
    $ws.Range("A18").Formula2 = "=CSVRead(Z1)"
    Check "worksheet: CSVRead of a blank cell is still """"" ($ws.Range("A18").Value2 -ceq "") $ws.Range("A18").Text
    Check "worksheet: an explicit ShowMissingsAs still applies" ($ws.Range("A13").Value2 -is [double] -and $ws.Range("A13").Value2 -eq 0) $ws.Range("A13").Text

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
        $r = @{}
        foreach ($line in $s -split "`n") { $k, $val = $line -split "\|", 2; $r[$k] = $val }
        Check "VBA ${binding}: CSVRead result is 1-based and converted" ($r["read"] -eq "(1 To 2, 1 To 2) String:a String:b Double:1 Date:$((Get-Date -Year 2024 -Month 1 -Day 31).ToShortDateString())") $r["read"]
        Check "VBA ${binding}: HeaderRow returned ByRef" ($r["headerrow"] -eq "(1 To 1, 1 To 2) String:a String:b") $r["headerrow"]
        Check "VBA ${binding}: CSVWrite of a 1-D array" ($r["write"] -eq '1\n"x"\nTrue\n') $r["write"]
        Check "VBA ${binding}: error string" ($r["error"] -eq "#CSVWrite: Delimiter cannot start with a double quote, line feed or carriage return!") $r["error"]
        Check "VBA ${binding}: Version" ($r["version"] -ceq $versionLine) $r["version"]
        Check "VBA ${binding}: a missing field is Empty when ShowMissingsAs is omitted" ($r["missing"] -eq "(1 To 1, 1 To 3) String:a Empty: String:b") $r["missing"]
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
