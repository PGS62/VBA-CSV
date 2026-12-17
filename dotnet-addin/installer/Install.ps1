# Installer for the CSVReadWrite Excel add-in (C#/Excel-DNA port of modCSVReadWrite.bas).
# Users run it from the release zip, by double-clicking Install.cmd (see ..\New-ReleaseZip.ps1);
# in the repository it installs the build in ..\dist. It replaces an install made by the setup
# program that release 1.0.2 offered (made from CSVReadWrite.iss: see ..\New-ReleaseSetup.ps1).
#
# Per-user, needs no admin rights:
#   - copies the add-in to %APPDATA%\Microsoft\AddIns\CSVReadWrite,
#   - makes Excel load it at startup (HKCU ...\Excel\Options\OPENn),
#   - registers CSVReadWrite.ComServer for COM, and its type library, under HKCU\Software\Classes
#     (written directly, not with RegAsm, which needs admin rights and needs
#     ExcelDna.Integration.dll resolvable),
#   - lists the add-in in Windows' Settings > Apps, from where it can be uninstalled.
#
# Non-interactive: all status goes to the output stream; a failure prints an error message and
# exits non-zero. Targets Windows PowerShell 5.1.
#
# Usage: powershell -ExecutionPolicy Bypass -File Install.ps1 [-Uninstall]
# or, in a release zip, double-click Install.cmd. Excel must be closed.
#
# The installed files are unblocked (see Copy-RequiredFile), so that Excel loads the add-in
# even if the files were downloaded with a browser.

[CmdletBinding()]
param(
    # Blank means the files beside this script, or else the committed build in ..\dist (resolved below: $PSScriptRoot isn't reliably
    # set while a param block's defaults are evaluated).
    [string]$XllSourcePath = "",
    [string]$DllSourcePath = "",
    [string]$TlbSourcePath = "",
    [string]$DestFolder = (Join-Path $env:APPDATA "Microsoft\AddIns\CSVReadWrite"),
    # Undo everything an install did. Run this way, from the copy of this script in the install
    # folder, by Windows' Settings > Apps (see Register-Uninstaller).
    [switch]$Uninstall,
    # Report the outcome in a message box too - for Settings > Apps, which runs this with no
    # console window to read.
    [switch]$ShowDialogs
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$ProductName = "CSVReadWrite"
$UninstallKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\CSVReadWrite"
# The Settings > Apps entry of an install made by the setup program: its AppId (CSVReadWrite.iss) + "_is1".
$SetupUninstallKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\{3F6D2A8E-5C41-4B7E-9A0D-8E2B7C1F4A63}_is1"

# These must match the [Guid] and [ProgId] attributes in ..\CSVReadWrite.AddIn\src\ComServer.cs
# and AssemblyInfo.cs. Update both places together.
$ProgId = "CSVReadWrite.ComServer"
$ClassName = "CSVReadWrite.AddIn.ComServer"
$Clsid = "{ec7e0c5e-5b80-472e-b6f9-5ae6df450855}"
$TypeLibGuid = "{d85ebf58-dede-433e-ad43-c40752fce507}"

function Show-Dialog {
    param([string]$Message, [string]$Icon)
    if (-not $ShowDialogs) { return }
    Add-Type -AssemblyName System.Windows.Forms
    # powershell.exe isn't DPI-aware, so on a scaled display Windows would stretch the dialog.
    Add-Type -Namespace Win32 -Name Dpi -MemberDefinition '[DllImport("user32.dll")] public static extern bool SetProcessDPIAware();'
    [Win32.Dpi]::SetProcessDPIAware() | Out-Null
    [System.Windows.Forms.Application]::EnableVisualStyles()
    [System.Windows.Forms.MessageBox]::Show($Message, $ProductName, "OK", $Icon) | Out-Null
}

# Report any failure as just its message, and exit non-zero.
trap {
    [Console]::Error.WriteLine("ERROR: " + $_.Exception.Message)
    Show-Dialog -Message $_.Exception.Message -Icon "Error"
    exit 1
}

# The add-in's files: beside this script in a release zip (see ..\New-ReleaseZip.ps1), or in
# ..\dist, the committed copy of the Release build (see ..\Update-Dist.ps1), in the repository.
$SourceFolder = $PSScriptRoot
if (-not (Test-Path -Path (Join-Path $SourceFolder "CSVReadWrite.AddIn64-packed.xll") -PathType Leaf)) {
    $SourceFolder = Join-Path $PSScriptRoot "..\dist"
}
if ($XllSourcePath -eq "") { $XllSourcePath = Join-Path $SourceFolder "CSVReadWrite.AddIn64-packed.xll" }
if ($DllSourcePath -eq "") { $DllSourcePath = Join-Path $SourceFolder "CSVReadWrite.AddIn.dll" }
if ($TlbSourcePath -eq "") { $TlbSourcePath = Join-Path $SourceFolder "CSVReadWrite.AddIn.tlb" }

$XllDestFileName = "CSVReadWrite.AddIn64-packed.xll"
$DllDestFileName = "CSVReadWrite.AddIn.dll"
$TlbDestFileName = "CSVReadWrite.AddIn.tlb"

function Test-RegValueExists {
    param([string]$Path, [string]$Name)
    if (-not (Test-Path -Path $Path)) { return $false }
    return $null -ne (Get-ItemProperty -Path $Path -Name $Name -ErrorAction SilentlyContinue)
}

function Get-RegValue {
    param([string]$Path, [string]$Name, [string]$Default = "")
    if (-not (Test-RegValueExists -Path $Path -Name $Name)) { return $Default }
    return (Get-ItemProperty -Path $Path -Name $Name).$Name
}

function Set-RegValue {
    param([string]$Path, [string]$Name, [string]$Value)
    if (-not (Test-Path -Path $Path)) { New-Item -Path $Path -Force | Out-Null }
    Set-ItemProperty -Path $Path -Name $Name -Value $Value -Type String
}

function Remove-RegValue {
    param([string]$Path, [string]$Name)
    Remove-ItemProperty -Path $Path -Name $Name -ErrorAction SilentlyContinue
}

# -----------------------------------------------------------------------------------------------
# Remove-ExcelAddinFromRegistry / Install-ExcelAddin: Excel loads the add-ins listed in the
# values OPEN, OPEN1, OPEN2, ... of ...\Excel\Options, which must stay consecutive. An entry is
# matched by its file name appearing anywhere in the value.
# -----------------------------------------------------------------------------------------------
function Remove-ExcelAddinFromRegistry {
    param([string]$RegPath, [string]$AddinNameFragment)

    $i = 0
    $numAddins = 0
    while ($true) {
        $i++
        $valueName = "OPEN" + $(if ($i -gt 1) { [string]($i - 1) } else { "" })
        if (Test-RegValueExists -Path $RegPath -Name $valueName) { $numAddins++ } else { break }
    }

    $allValues = @()
    $found = $false
    for ($j = 0; $j -lt $numAddins; $j++) {
        $valueName = "OPEN" + $(if ($j -gt 0) { [string]$j } else { "" })
        $value = Get-RegValue -Path $RegPath -Name $valueName -Default ""
        $allValues += [PSCustomObject]@{ Name = $valueName; Value = $value }
        if ($value.ToLower().Contains($AddinNameFragment.ToLower())) { $found = $true }
    }
    if (-not $found) { return $null }

    $removedValue = ($allValues | Where-Object { $_.Value.ToLower().Contains($AddinNameFragment.ToLower()) } | Select-Object -First 1).Value

    foreach ($entry in $allValues) { Remove-RegValue -Path $RegPath -Name $entry.Name }

    $k = 0
    foreach ($entry in $allValues) {
        if (-not $entry.Value.ToLower().Contains($AddinNameFragment.ToLower())) {
            $k++
            $valueName = "OPEN" + $(if ($k -gt 1) { [string]($k - 1) } else { "" })
            Set-RegValue -Path $RegPath -Name $valueName -Value $entry.Value
        }
    }
    return $removedValue
}

function Install-ExcelAddin {
    param([string]$RegPath, [string]$AddinFullName)

    $i = 0
    $numAddins = 0
    while ($true) {
        $i++
        $valueName = "OPEN" + $(if ($i -gt 1) { [string]($i - 1) } else { "" })
        if (Test-RegValueExists -Path $RegPath -Name $valueName) {
            $numAddins++
            $existing = Get-RegValue -Path $RegPath -Name $valueName -Default ""
            if ($existing.ToLower().Contains($AddinFullName.ToLower())) { return }
        } else {
            break
        }
    }
    $valueName = "OPEN" + $(if ($numAddins -gt 0) { [string]$numAddins } else { "" })
    Set-RegValue -Path $RegPath -Name $valueName -Value "/R `"$AddinFullName`""
}

# Excel's version, from Excel itself: reading the registry is unreliable on machines that have
# had several Office versions installed.
function Get-OfficeVersion {
    $excelApp = New-Object -ComObject Excel.Application
    try {
        $excelApp.Visible = $false
        return $excelApp.Version
    } finally {
        $excelApp.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excelApp) | Out-Null
    }
}

# -----------------------------------------------------------------------------------------------
# Register-ComServer: the registry entries RegAsm /codebase would write, but under HKCU. A
# ComVisible, ClassInterface(None) class needs only CLSID, ProgID and InprocServer32; no
# Interface registration, as the object lives in Excel's own process and thread.
# -----------------------------------------------------------------------------------------------
function Register-ComServer {
    param([string]$DllPath)

    $progIdPath = "HKCU:\Software\Classes\$ProgId"
    Set-RegValue -Path $progIdPath -Name "(Default)" -Value $ProgId
    Set-RegValue -Path "$progIdPath\CLSID" -Name "(Default)" -Value $Clsid

    $clsidPath = "HKCU:\Software\Classes\CLSID\$Clsid"
    Set-RegValue -Path $clsidPath -Name "(Default)" -Value $ProgId
    Set-RegValue -Path "$clsidPath\ProgId" -Name "(Default)" -Value $ProgId

    $inprocPath = "$clsidPath\InprocServer32"
    Set-RegValue -Path $inprocPath -Name "(Default)" -Value "mscoree.dll"
    Set-RegValue -Path $inprocPath -Name "ThreadingModel" -Value "Both"
    Set-RegValue -Path $inprocPath -Name "Class" -Value $ClassName
    Set-RegValue -Path $inprocPath -Name "Assembly" -Value "CSVReadWrite.AddIn, Version=0.0.0.0, Culture=neutral, PublicKeyToken=null"
    Set-RegValue -Path $inprocPath -Name "RuntimeVersion" -Value "v4.0.30319"
    Set-RegValue -Path $inprocPath -Name "CodeBase" -Value ([uri]$DllPath).AbsoluteUri
}

# -----------------------------------------------------------------------------------------------
# Register-TypeLib: lists "CSVReadWrite" in the VBA editor's Tools > References. A VBA project
# records the reference by GUID and version, not by path. The version is 1.0 because the
# assembly version is 0.0.0.0.
# -----------------------------------------------------------------------------------------------
function Register-TypeLib {
    param([string]$TlbPath)
    $versionPath = "HKCU:\Software\Classes\TypeLib\$TypeLibGuid\1.0"
    Set-RegValue -Path $versionPath -Name "(Default)" -Value $ProductName
    Set-RegValue -Path "$versionPath\FLAGS" -Name "(Default)" -Value "0"
    Set-RegValue -Path "$versionPath\HELPDIR" -Name "(Default)" -Value (Split-Path $TlbPath)
    Set-RegValue -Path "$versionPath\0\win64" -Name "(Default)" -Value $TlbPath
}

# The PE "Machine" field of EXCEL.EXE (0x014C = x86, 0x8664 = x64, 0xAA64 = ARM64), or $null if
# EXCEL.EXE can't be found. Office's own bitness registry values aren't consistent.
function Get-ExcelMachineType {
    $appPathKey = "Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe"
    $excelPath = Get-RegValue -Path $appPathKey -Name "(Default)"
    if ($excelPath -eq "" -or -not (Test-Path -Path $excelPath -PathType Leaf)) { return $null }
    $stream = [System.IO.File]::OpenRead($excelPath)
    try {
        $reader = New-Object System.IO.BinaryReader($stream)
        $stream.Position = 0x3C
        $stream.Position = $reader.ReadInt32() + 4
        return $reader.ReadUInt16()
    } finally {
        $stream.Dispose()
    }
}

# Lists the add-in in Settings > Apps (per-user entry, no admin rights needed).
function Register-Uninstaller {
    param([string]$Folder, [string]$Version)
    $script = Join-Path $Folder "Install.ps1"
    $powershell = Join-Path $env:SystemRoot "System32\WindowsPowerShell\v1.0\powershell.exe"
    $url = "https://github.com/PGS62/VBA-CSV"
    $sizeKb = [int][math]::Ceiling(((Get-ChildItem -Path $Folder -File | Measure-Object -Property Length -Sum).Sum) / 1KB)

    if (-not (Test-Path -Path $UninstallKey)) { New-Item -Path $UninstallKey -Force | Out-Null }
    Set-ItemProperty -Path $UninstallKey -Name "DisplayName" -Value $ProductName
    Set-ItemProperty -Path $UninstallKey -Name "DisplayVersion" -Value $Version
    Set-ItemProperty -Path $UninstallKey -Name "Publisher" -Value "github.com/PGS62/VBA-CSV"
    Set-ItemProperty -Path $UninstallKey -Name "Comments" -Value "Excel add-in for reading and writing CSV files"
    Set-ItemProperty -Path $UninstallKey -Name "URLInfoAbout" -Value $url
    Set-ItemProperty -Path $UninstallKey -Name "HelpLink" -Value "https://pgs62.github.io/VBA-CSV/"
    Set-ItemProperty -Path $UninstallKey -Name "InstallLocation" -Value $Folder
    Set-ItemProperty -Path $UninstallKey -Name "InstallDate" -Value (Get-Date -Format "yyyyMMdd")
    Set-ItemProperty -Path $UninstallKey -Name "UninstallString" `
        -Value "`"$powershell`" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$script`" -Uninstall -ShowDialogs"
    Set-ItemProperty -Path $UninstallKey -Name "EstimatedSize" -Value $sizeKb -Type DWord
    Set-ItemProperty -Path $UninstallKey -Name "NoModify" -Value 1 -Type DWord
    Set-ItemProperty -Path $UninstallKey -Name "NoRepair" -Value 1 -Type DWord
}

# Removes an install made by the setup program, by running its uninstaller silently (it returns
# when it has finished). Call it before anything starts Excel: the uninstaller won't run while
# EXCEL.EXE is running, and an Excel started by automation can linger after Quit.
function Remove-SetupInstall {
    if (-not (Test-Path -Path $SetupUninstallKey)) { return }
    $uninstaller = (Get-ItemProperty -Path $SetupUninstallKey).UninstallString.Trim('"')
    if (-not (Test-Path -Path $uninstaller -PathType Leaf)) {
        throw "CSVReadWrite was installed by the setup program, but its uninstaller is missing ($uninstaller). Remove the registry key $SetupUninstallKey and try again."
    }
    Write-Output "Uninstalling the copy installed by the setup program..."
    $process = Start-Process -FilePath $uninstaller -ArgumentList "/VERYSILENT", "/SUPPRESSMSGBOXES", "/NORESTART" -Wait -PassThru
    if ($process.ExitCode -ne 0 -or (Test-Path -Path $SetupUninstallKey)) {
        throw "The setup program's uninstaller failed (exit code $($process.ExitCode)). Uninstall CSVReadWrite from Settings > Apps, then try again."
    }
}

# Undoes an install: the auto-load entry (for every Office version, so Excel needn't be started
# to ask its version), the COM and type library registrations, the Settings > Apps entry and
# the install folder.
function Invoke-Uninstall {
    Remove-SetupInstall
    $officeKey = "HKCU:\Software\Microsoft\Office"
    if (Test-Path -Path $officeKey) {
        foreach ($version in Get-ChildItem -Path $officeKey) {
            $regPath = Join-Path $version.PSPath "Excel\Options"
            if (Test-Path -Path $regPath) {
                if ($null -ne (Remove-ExcelAddinFromRegistry -RegPath $regPath -AddinNameFragment $XllDestFileName)) {
                    Write-Output "Removed the add-in from Excel's add-ins (Office $($version.PSChildName))."
                }
            }
        }
    }
    foreach ($key in @("HKCU:\Software\Classes\$ProgId",
                       "HKCU:\Software\Classes\CLSID\$Clsid",
                       "HKCU:\Software\Classes\TypeLib\$TypeLibGuid",
                       $UninstallKey)) {
        if (Test-Path -Path $key) {
            Remove-Item -Path $key -Recurse -Force
            Write-Output "Removed registry key $key"
        }
    }
    if (Test-Path -Path $DestFolder) {
        Remove-Item -Path $DestFolder -Recurse -Force
        Write-Output "Deleted $DestFolder"
    }
    $done = "The CSVReadWrite Excel add-in has been uninstalled."
    Write-Output ""
    Write-Output $done
    Show-Dialog -Message $done -Icon "Information"
}

function Copy-RequiredFile {
    param([string]$SourcePath, [string]$DestPath)
    if (-not (Test-Path -Path $SourcePath -PathType Leaf)) {
        throw "Cannot find file: $SourcePath - it should be committed in dotnet-addin\dist\ (refresh it with dotnet build -c Release in dotnet-addin\CSVReadWrite.AddIn)."
    }
    if (Test-Path -Path $DestPath -PathType Leaf) {
        try { Set-ItemProperty -Path $DestPath -Name IsReadOnly -Value $false -ErrorAction Stop } catch {}
    }
    Copy-Item -Path $SourcePath -Destination $DestPath -Force
    # A file downloaded with a browser (or extracted from a downloaded zip) carries a mark saying
    # it came from the internet, and the copy keeps it. Excel won't load an .xll so marked, so
    # remove it from the installed copy: running this installer is the decision to trust it.
    Unblock-File -Path $DestPath
}

#***************************************************************************************
# Effective start of this script.
#***************************************************************************************

if (Get-Process -Name "EXCEL" -ErrorAction SilentlyContinue) {
    throw "Excel is currently running. Close every Excel window (check Task Manager for a background EXCEL.EXE process too), then try again."
}

if ($Uninstall) {
    Invoke-Uninstall
    exit 0
}

# The copy of this script in the install folder is there to uninstall; installing from it would
# copy the add-in's files onto themselves.
if ((Test-Path -Path $DestFolder) -and (Test-Path -Path $XllSourcePath) -and
    (Resolve-Path (Split-Path $XllSourcePath)).Path.TrimEnd('\') -eq (Resolve-Path $DestFolder).Path.TrimEnd('\')) {
    throw "This is the copy of the installer in the install folder, which can only uninstall. To install, run the installer from the folder you downloaded."
}

$machineType = Get-ExcelMachineType
if ($machineType -eq 0x014C) {
    throw "This is 32-bit Excel. CSVReadWrite requires 64-bit Excel (the default for Microsoft 365) - nothing has been installed."
}
if ($null -eq $machineType) {
    Write-Output "Could not locate EXCEL.EXE to check whether Excel is 64-bit - continuing (CSVReadWrite requires 64-bit Excel)."
}

Remove-SetupInstall

Write-Output "Detecting Office version..."
$officeVersion = Get-OfficeVersion
$regPath = "HKCU:\Software\Microsoft\Office\$officeVersion\Excel\Options"
Write-Output "Found Office version $officeVersion"

Write-Output "Installing to $DestFolder"
if (-not (Test-Path -Path $DestFolder)) { New-Item -ItemType Directory -Path $DestFolder -Force | Out-Null }

$xllDestPath = Join-Path $DestFolder $XllDestFileName
$dllDestPath = Join-Path $DestFolder $DllDestFileName
$tlbDestPath = Join-Path $DestFolder $TlbDestFileName

Copy-RequiredFile -SourcePath $XllSourcePath -DestPath $xllDestPath
Copy-RequiredFile -SourcePath $DllSourcePath -DestPath $dllDestPath
Copy-RequiredFile -SourcePath $TlbSourcePath -DestPath $tlbDestPath

Remove-ExcelAddinFromRegistry -RegPath $regPath -AddinNameFragment $XllDestFileName | Out-Null
Install-ExcelAddin -RegPath $regPath -AddinFullName $xllDestPath
Write-Output "Registered $xllDestPath to auto-load with Excel."

Register-ComServer -DllPath $dllDestPath
Write-Output "Registered $ProgId for COM (CreateObject(""$ProgId""))."

Register-TypeLib -TlbPath $tlbDestPath
Write-Output "Registered its type library (VBA editor: Tools > References > $ProductName)."

# The installed version (AssemblyInformationalVersion, which .NET reports as ProductVersion),
# written last, so it exists only after a complete install.
$installedVersion = (Get-Item $dllDestPath).VersionInfo.ProductVersion
[IO.File]::WriteAllText((Join-Path $DestFolder "version.txt"), $installedVersion)

# A copy of this script, run with -Uninstall by the Settings > Apps entry.
Copy-Item -Path $PSCommandPath -Destination (Join-Path $DestFolder "Install.ps1") -Force
Unblock-File -Path (Join-Path $DestFolder "Install.ps1")
Register-Uninstaller -Folder $DestFolder -Version $installedVersion
Write-Output "Listed in Windows' Settings > Apps, from where it can be uninstalled."

Write-Output ""
Write-Output "CSVReadWrite $installedVersion is installed. It will load the next time Excel starts."
exit 0
