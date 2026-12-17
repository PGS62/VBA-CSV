; Inno Setup script for the CSVReadWrite Excel add-in: builds CSVReadWrite-Setup-<version>.exe,
; the installer that releases offer. Per-user, no admin rights. It does what Install.ps1 (used in
; development) does:
;   - copies the add-in to %APPDATA%\Microsoft\AddIns\CSVReadWrite,
;   - makes Excel load it at startup (HKCU ...\Excel\Options\OPENn),
;   - registers CSVReadWrite.ComServer for COM, and its type library, under HKCU\Software\Classes,
;   - lists it in Settings > Apps, with an uninstaller that undoes all of that.
;
; Build, from the repository root, after a Release build (dist\ up to date):
;
;     "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" dotnet-addin\installer\CSVReadWrite.iss
;
; For a release, use ..\New-ReleaseSetup.ps1 instead, which makes the build reproducible.
; The version is the DLL's ProductVersion (AssemblyInformationalVersion in src\AssemblyInfo.cs).
; Output goes to dotnet-addin\installer\Output (not committed), or to /DOutputDir=<folder>.

#define DistDir AddBackslash(SourcePath) + "..\dist"
#define AppVersion GetStringFileInfo(DistDir + "\CSVReadWrite.AddIn.dll", "ProductVersion")
; The date and time given to the installed files: the release commit's (New-ReleaseSetup.ps1 passes
; them), so that the setup program comes out the same wherever it is built. Otherwise the files'
; own dates are used, which depend on when they were checked out.
#ifndef FileDate
  #define FileDate "none"
  #define FileTime "none"
#endif
; A release is built with this Inno Setup version, so that anyone can rebuild it byte for byte.
#if defined(Release) && Ver != EncodeVer(6, 7, 3)
  #error A release must be built with Inno Setup 6.7.3 (see New-ReleaseSetup.ps1)
#endif
#ifndef OutputDir
  #define OutputDir AddBackslash(SourcePath) + "Output"
#endif

; Must match the [Guid] and [ProgId] attributes in ..\CSVReadWrite.AddIn\src\ComServer.cs and
; AssemblyInfo.cs, and Install.ps1. Update them together.
#define ProgId "CSVReadWrite.ComServer"
#define ClassName "CSVReadWrite.AddIn.ComServer"
#define Clsid "{ec7e0c5e-5b80-472e-b6f9-5ae6df450855}"
#define TypeLibGuid "{d85ebf58-dede-433e-ad43-c40752fce507}"
#define XllName "CSVReadWrite.AddIn64-packed.xll"

[Setup]
; Identifies the installation for upgrades and uninstall: never change it.
AppId={{3F6D2A8E-5C41-4B7E-9A0D-8E2B7C1F4A63}
AppName=CSVReadWrite
AppVersion={#AppVersion}
AppVerName=CSVReadWrite {#AppVersion}
AppPublisher=github.com/PGS62/VBA-CSV
AppPublisherURL=https://github.com/PGS62/VBA-CSV
AppSupportURL=https://pgs62.github.io/VBA-CSV/
AppUpdatesURL=https://github.com/PGS62/VBA-CSV/releases/latest
AppComments=Excel add-in for reading and writing CSV files
UninstallDisplayName=CSVReadWrite (Excel add-in)
; Per user, no admin rights; Excel's own add-ins folder, so no folder to choose.
PrivilegesRequired=lowest
DefaultDirName={userappdata}\Microsoft\AddIns\CSVReadWrite
DisableDirPage=yes
DisableProgramGroupPage=yes
; One page before installing: a welcome page, whose Next button reads Install. No licence page:
; the MIT License asks nothing of users, only that the notice go with the software, as
; LICENSE.txt does.
DisableWelcomePage=no
DisableReadyPage=yes
; The add-in is 64-bit only. 64-bit mode also makes the COM registration go to the 64-bit view
; of HKCU\Software\Classes, where 64-bit Excel looks.
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
WizardStyle=modern
OutputDir={#OutputDir}
OutputBaseFilename=CSVReadWrite-Setup-{#AppVersion}
; In UTC, so that a given FileDate/FileTime means the same in every time zone.
TimeStampsInUTC=yes
TouchDate={#FileDate}
TouchTime={#FileTime}
Compression=lzma2
SolidCompression=yes
; Excel is checked for explicitly (see InitializeSetup), with a clearer message.
CloseApplications=no

[Messages]
WelcomeLabel1=Install CSVReadWrite {#AppVersion}
WelcomeLabel2=This will install CSVReadWrite, the Excel add-in that provides the worksheet functions CSVRead and CSVWrite, which you can also call from VBA.%n%nExcel must be closed.%n%nCSVReadWrite is free, open-source software under the MIT License.
FinishedLabel=CSVReadWrite is installed. It will load the next time you start Excel.%n%nUse CSVRead and CSVWrite in worksheet formulas, or from VBA through CSVReadWrite.ComServer.

[Files]
Source: "{#DistDir}\{#XllName}"; DestDir: "{app}"; Flags: ignoreversion touch
Source: "{#DistDir}\CSVReadWrite.AddIn.dll"; DestDir: "{app}"; Flags: ignoreversion touch
Source: "{#DistDir}\CSVReadWrite.AddIn.tlb"; DestDir: "{app}"; Flags: ignoreversion touch
Source: "..\..\LICENSE"; DestDir: "{app}"; DestName: "LICENSE.txt"; Flags: ignoreversion touch

[InstallDelete]
; Left by installs made with Install.ps1, whose Settings > Apps entry is removed in code below.
Type: files; Name: "{app}\Install.ps1"
Type: files; Name: "{app}\version.txt"

[UninstallDelete]
; Written by Excel-DNA's IntelliSense when the add-in loads, not installed.
Type: files; Name: "{app}\*.intellisense.xml"
Type: dirifempty; Name: "{app}"

[Registry]
; COM: the entries RegAsm /codebase would write, but under HKCU. A ComVisible,
; ClassInterface(None) class needs only CLSID, ProgID and InprocServer32.
Root: HKCU; Subkey: "Software\Classes\{#ProgId}"; ValueType: string; ValueName: ""; ValueData: "{#ProgId}"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\{#ProgId}\CLSID"; ValueType: string; ValueName: ""; ValueData: "{{#Clsid}"
Root: HKCU; Subkey: "Software\Classes\CLSID\{{#Clsid}"; ValueType: string; ValueName: ""; ValueData: "{#ProgId}"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\CLSID\{{#Clsid}\ProgId"; ValueType: string; ValueName: ""; ValueData: "{#ProgId}"
Root: HKCU; Subkey: "Software\Classes\CLSID\{{#Clsid}\InprocServer32"; ValueType: string; ValueName: ""; ValueData: "mscoree.dll"
Root: HKCU; Subkey: "Software\Classes\CLSID\{{#Clsid}\InprocServer32"; ValueType: string; ValueName: "ThreadingModel"; ValueData: "Both"
Root: HKCU; Subkey: "Software\Classes\CLSID\{{#Clsid}\InprocServer32"; ValueType: string; ValueName: "Class"; ValueData: "{#ClassName}"
Root: HKCU; Subkey: "Software\Classes\CLSID\{{#Clsid}\InprocServer32"; ValueType: string; ValueName: "Assembly"; ValueData: "CSVReadWrite.AddIn, Version=0.0.0.0, Culture=neutral, PublicKeyToken=null"
Root: HKCU; Subkey: "Software\Classes\CLSID\{{#Clsid}\InprocServer32"; ValueType: string; ValueName: "RuntimeVersion"; ValueData: "v4.0.30319"
Root: HKCU; Subkey: "Software\Classes\CLSID\{{#Clsid}\InprocServer32"; ValueType: string; ValueName: "CodeBase"; ValueData: "{code:CodeBase}"
; The type library: lists "CSVReadWrite" in the VBA editor's Tools > References. Version 1.0
; because the assembly version is 0.0.0.0.
Root: HKCU; Subkey: "Software\Classes\TypeLib\{{#TypeLibGuid}"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\TypeLib\{{#TypeLibGuid}\1.0"; ValueType: string; ValueName: ""; ValueData: "CSVReadWrite"
Root: HKCU; Subkey: "Software\Classes\TypeLib\{{#TypeLibGuid}\1.0\FLAGS"; ValueType: string; ValueName: ""; ValueData: "0"
Root: HKCU; Subkey: "Software\Classes\TypeLib\{{#TypeLibGuid}\1.0\HELPDIR"; ValueType: string; ValueName: ""; ValueData: "{app}"
Root: HKCU; Subkey: "Software\Classes\TypeLib\{{#TypeLibGuid}\1.0\0\win64"; ValueType: string; ValueName: ""; ValueData: "{app}\CSVReadWrite.AddIn.tlb"

[Run]
Filename: "https://pgs62.github.io/VBA-CSV/stable/"; Description: "Open the documentation"; Flags: postinstall shellexec nowait skipifsilent unchecked

[Code]
const
  ExcelOptionsFmt = 'Software\Microsoft\Office\%s\Excel\Options';
  OldUninstallKey = 'Software\Microsoft\Windows\CurrentVersion\Uninstall\CSVReadWrite';

var
  OfficeVersion: String;  { e.g. '16.0', from EXCEL.EXE's file version }

{ ---- Excel running? ---------------------------------------------------------------------- }

function IsExcelRunning: Boolean;
var
  Locator, Service, Processes: Variant;
begin
  try
    Locator := CreateOleObject('WbemScripting.SWbemLocator');
    Service := Locator.ConnectServer('.', 'root\CIMV2');
    Processes := Service.ExecQuery('SELECT ProcessId FROM Win32_Process WHERE Name = ''EXCEL.EXE''');
    Result := Processes.Count > 0;
  except
    Result := FindWindowByClassName('XLMAIN') <> 0;
  end;
end;

{ False if the user gives up. Excel must be closed: it locks the add-in's files and rewrites its
  add-in list (the OPENn values) when it exits. }
function WaitForExcelToClose(const Action: String): Boolean;
begin
  Result := True;
  while IsExcelRunning do
  begin
    if SuppressibleMsgBox('Excel is running. Close every Excel window, then click Retry to ' + Action + '.' + #13#10#13#10 +
        'If no Excel window is open, Excel may still be running in the background: check Task Manager for EXCEL.EXE.',
        mbError, MB_RETRYCANCEL, IDCANCEL) = IDCANCEL then
    begin
      Result := False;
      Exit;
    end;
  end;
end;

{ ---- Which Excel? ------------------------------------------------------------------------ }

function GetExcelPath: String;
begin
  if not RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe', '', Result) then
    if not RegQueryStringValue(HKLM32, 'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe', '', Result) then
      Result := '';
  if (Result <> '') and not FileExists(Result) then
    Result := '';
end;

{ The PE header's Machine field: $014C x86, $8664 x64, $AA64 ARM64; 0 if unreadable.
  (Office's own bitness registry values aren't consistent.) }
function GetMachineType(const Path: String): Integer;
var
  Stream: TFileStream;
  Buffer: AnsiString;
  PeOffset: Integer;
begin
  Result := 0;
  try
    Stream := TFileStream.Create(Path, fmOpenRead or fmShareDenyNone);
    try
      SetLength(Buffer, 4);
      Stream.Position := $3C;
      Stream.ReadBuffer(Buffer, 4);
      PeOffset := Ord(Buffer[1]) + Ord(Buffer[2]) * $100 + Ord(Buffer[3]) * $10000 + Ord(Buffer[4]) * $1000000;
      Stream.Position := PeOffset + 4;
      SetLength(Buffer, 2);
      Stream.ReadBuffer(Buffer, 2);
      Result := Ord(Buffer[1]) + Ord(Buffer[2]) * $100;
    finally
      Stream.Free;
    end;
  except
    Result := 0;
  end;
end;

{ ---- Excel's add-in list: values OPEN, OPEN1, OPEN2, ... which must stay consecutive -------- }

function OpenValueName(I: Integer): String;
begin
  if I = 0 then Result := 'OPEN' else Result := 'OPEN' + IntToStr(I);
end;

{ Removes every entry whose text contains Fragment, renumbering the others. }
procedure RemoveExcelAddin(const RegPath, Fragment: String);
var
  Values: TArrayOfString;
  N, I, K: Integer;
  Found: Boolean;
begin
  N := 0;
  while RegValueExists(HKCU, RegPath, OpenValueName(N)) do N := N + 1;
  SetArrayLength(Values, N);
  Found := False;
  for I := 0 to N - 1 do
  begin
    RegQueryStringValue(HKCU, RegPath, OpenValueName(I), Values[I]);
    if Pos(Lowercase(Fragment), Lowercase(Values[I])) > 0 then Found := True;
  end;
  if not Found then Exit;
  for I := 0 to N - 1 do RegDeleteValue(HKCU, RegPath, OpenValueName(I));
  K := 0;
  for I := 0 to N - 1 do
    if Pos(Lowercase(Fragment), Lowercase(Values[I])) = 0 then
    begin
      RegWriteStringValue(HKCU, RegPath, OpenValueName(K), Values[I]);
      K := K + 1;
    end;
end;

procedure AddExcelAddin(const RegPath, FullName: String);
var
  N: Integer;
  Existing: String;
begin
  N := 0;
  while RegValueExists(HKCU, RegPath, OpenValueName(N)) do
  begin
    RegQueryStringValue(HKCU, RegPath, OpenValueName(N), Existing);
    if Pos(Lowercase(FullName), Lowercase(Existing)) > 0 then Exit;
    N := N + 1;
  end;
  RegWriteStringValue(HKCU, RegPath, OpenValueName(N), '/R "' + FullName + '"');
end;

{ ---- Values for [Registry] -------------------------------------------------------------- }

{ The DLL's location as RegAsm /codebase writes it: file:///C:/Users/... }
function CodeBase(Param: String): String;
begin
  Result := ExpandConstant('{app}\CSVReadWrite.AddIn.dll');
  StringChangeEx(Result, '\', '/', True);
  Result := 'file:///' + Result;
end;

{ ---- Install ---------------------------------------------------------------------------- }

function InitializeSetup: Boolean;
var
  ExcelPath: String;
  MS, LS: Cardinal;
begin
  Result := False;
  if not WaitForExcelToClose('continue') then Exit;

  ExcelPath := GetExcelPath;
  if ExcelPath = '' then
  begin
    if SuppressibleMsgBox('Excel could not be found on this PC. CSVReadWrite is an add-in for 64-bit Excel.' + #13#10#13#10 +
        'Install it anyway?', mbConfirmation, MB_YESNO, IDNO) = IDNO then Exit;
    OfficeVersion := '16.0';
  end
  else
  begin
    if GetMachineType(ExcelPath) = $014C then
    begin
      SuppressibleMsgBox('This PC has 32-bit Excel. CSVReadWrite needs 64-bit Excel (the default for Microsoft 365), ' +
        'so it has not been installed.' + #13#10#13#10 +
        'For 32-bit Excel, use the VBA version instead: see https://pgs62.github.io/VBA-CSV/', mbError, MB_OK, IDOK);
      Exit;
    end;
    if GetVersionNumbers(ExcelPath, MS, LS) then
      OfficeVersion := IntToStr(MS shr 16) + '.0'
    else
      OfficeVersion := '16.0';
  end;
  Result := True;
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  RegPath: String;
begin
  if CurStep = ssInstall then
  begin
    { The add-in may have been installed by Install.ps1, which made its own Settings > Apps entry. }
    if RegKeyExists(HKCU, OldUninstallKey) then
      RegDeleteKeyIncludingSubkeys(HKCU, OldUninstallKey);
  end
  else if CurStep = ssPostInstall then
  begin
    RegPath := Format(ExcelOptionsFmt, [OfficeVersion]);
    RemoveExcelAddin(RegPath, '{#XllName}');
    AddExcelAddin(RegPath, ExpandConstant('{app}\{#XllName}'));
  end;
end;

{ ---- Uninstall -------------------------------------------------------------------------- }

function InitializeUninstall: Boolean;
begin
  Result := WaitForExcelToClose('uninstall CSVReadWrite');
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
var
  Versions: TArrayOfString;
  I: Integer;
  RegPath: String;
begin
  if CurUninstallStep = usUninstall then
  begin
    { Every Office version's add-in list, so that Excel needn't be found. }
    if RegGetSubkeyNames(HKCU, 'Software\Microsoft\Office', Versions) then
      for I := 0 to GetArrayLength(Versions) - 1 do
      begin
        RegPath := Format(ExcelOptionsFmt, [Versions[I]]);
        if RegKeyExists(HKCU, RegPath) then
          RemoveExcelAddin(RegPath, '{#XllName}');
      end;
  end;
end;
