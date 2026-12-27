; Builds MailMergeSetup.exe. Run installer\Build-Installer.ps1, which passes AppVersion and Files.
; Everything is installed for the current user only, so no administrator rights are needed.

#define AddInClsid "{{2D9C1F54-6B1E-4F6E-8C34-5A7E1D90C3B2}"
#define PaneClsid "{{6E0F3B5C-7C0B-4E0B-9E57-0B8C5D2B7A41}"
#define DotNetCategory "{{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}"
#define AddInKey "Software\Microsoft\Office\PowerPoint\Addins\PowerPointMailMerge.AddIn"

[Setup]
AppId={{8B0C2A53-9E0D-4C55-A0E5-6D0B7B0B6C11}
AppName=PowerPoint Mail Merge
AppVersion={#AppVersion}
AppPublisher=PowerPoint Mail Merge
AppPublisherURL={#Repository}
AppSupportURL={#Repository}/issues
VersionInfoVersion={#AppVersion}
DefaultDirName={localappdata}\Programs\PowerPoint Mail Merge
DisableDirPage=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
MinVersion=10.0
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
SetupIconFile=MailMerge.ico
UninstallDisplayIcon={app}\MailMerge.ico
OutputBaseFilename=MailMergeSetup
SetupMutex=PowerPointMailMergeSetup
; Each version has its own folder, so nothing in use is ever replaced.
CloseApplications=no

[Messages]
FinishedLabel=Open PowerPoint, then choose Home > Mail Merge.%n%nIf PowerPoint is already open, close and reopen it first.

[Files]
Source: "{#Files}\*"; DestDir: "{app}\{#AppVersion}"; Flags: ignoreversion recursesubdirs
Source: "MailMerge.ico"; DestDir: "{app}"; Flags: ignoreversion
Source: "THIRD-PARTY-NOTICES.txt"; DestDir: "{app}\{#AppVersion}"; Flags: ignoreversion

[Registry]
Root: HKCU; Subkey: "Software\Classes\PowerPointMailMerge.AddIn"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\PowerPointMailMerge.AddIn\CLSID"; ValueType: string; ValueData: "{#AddInClsid}"
Root: HKCU; Subkey: "Software\Classes\PowerPointMailMerge.Pane"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Classes\PowerPointMailMerge.Pane\CLSID"; ValueType: string; ValueData: "{#PaneClsid}"
; 32-bit and 64-bit Office read different places, so both are filled in.
#define Clsid AddInClsid
#define ClassName "PowerPointMailMerge.Desktop.AddIn"
#define ProgId "PowerPointMailMerge.AddIn"
#define Root "HKCU32"
#define When "Always"
#include "RegisterClass.iss"
#define Root "HKCU64"
#define When "IsWin64"
#include "RegisterClass.iss"
#define Clsid PaneClsid
#define ClassName "PowerPointMailMerge.Desktop.PaneControl"
#define ProgId "PowerPointMailMerge.Pane"
#define Root "HKCU32"
#define When "Always"
#include "RegisterClass.iss"
#define Root "HKCU64"
#define When "IsWin64"
#include "RegisterClass.iss"
; Last, so PowerPoint only sees the add-in once it is complete.
Root: HKCU; Subkey: "{#AddInKey}"; ValueType: string; ValueName: "FriendlyName"; ValueData: "PowerPoint Mail Merge"; Flags: uninsdeletekey
Root: HKCU; Subkey: "{#AddInKey}"; ValueType: string; ValueName: "Description"; ValueData: "Creates a personalized PDF for each person in a list."
Root: HKCU; Subkey: "{#AddInKey}"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: "3"

[UninstallDelete]
Type: filesandordirs; Name: "{app}"

[Code]
const
  WebViewKey = 'Software\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}';
  WebViewPage = 'https://developer.microsoft.com/microsoft-edge/webview2/#download';
  PowerPointKey = 'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\powerpnt.exe';

function Always: Boolean;
begin
  Result := True;
end;

function CodeBase(Param: String): String;
begin
  Result := ExpandConstant('{app}\{#AppVersion}\PowerPointMailMerge.Desktop.dll');
  StringChangeEx(Result, '\', '/', True);
  Result := 'file:///' + Result;
end;

function HasWebView: Boolean;
var
  Version: String;
begin
  Result := (RegQueryStringValue(HKLM32, WebViewKey, 'pv', Version) or RegQueryStringValue(HKCU, WebViewKey, 'pv', Version))
    and (Version <> '') and (Version <> '0.0.0.0');
end;

function HasPowerPoint: Boolean;
begin
  Result := RegKeyExists(HKLM32, PowerPointKey) or (IsWin64 and RegKeyExists(HKLM64, PowerPointKey)) or RegKeyExists(HKCU, PowerPointKey);
end;

function InitializeSetup: Boolean;
var
  Release: Cardinal;
begin
  Result := RegQueryDWordValue(HKLM, 'SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full', 'Release', Release) and (Release >= 528040);
  if not Result then
    SuppressibleMsgBox('Mail Merge needs .NET Framework 4.8. Install it through Windows Update, then run this again.', mbError, MB_OK, IDOK)
  else if not HasPowerPoint then
    Result := SuppressibleMsgBox('PowerPoint for Windows was not found on this PC. Mail Merge cannot run without it.' + #13#10#13#10 + 'Install anyway?', mbConfirmation, MB_YESNO, IDYES) = IDYES;
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  Code: Integer;
begin
  if (CurStep = ssPostInstall) and not HasWebView then
    if SuppressibleMsgBox('Mail Merge also needs Microsoft Edge WebView2 Runtime, which is missing on this PC.' + #13#10#13#10 + 'Open Microsoft''s download page now?', mbConfirmation, MB_YESNO, IDNO) = IDYES then
      ShellExecAsOriginalUser('open', WebViewPage, '', '', SW_SHOWNORMAL, ewNoWait, Code);
end;

function PowerPointIsRunning: Boolean;
var
  Locator, Service, Found: Variant;
begin
  Result := False;
  try
    Locator := CreateOleObject('WbemScripting.SWbemLocator');
    Service := Locator.ConnectServer('.', 'root\CIMV2');
    Found := Service.ExecQuery('SELECT ProcessId FROM Win32_Process WHERE Name = ''POWERPNT.EXE''');
    Result := Found.Count > 0;
  except
    Log(GetExceptionMessage);
  end;
end;

function InitializeUninstall: Boolean;
begin
  Result := True;
  while Result and PowerPointIsRunning do
    Result := SuppressibleMsgBox('Close PowerPoint, then choose Retry.', mbError, MB_RETRYCANCEL, IDCANCEL) = IDRETRY;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usPostUninstall then
    if SuppressibleMsgBox('Also delete your saved details, email message and sent history from this PC?', mbConfirmation, MB_YESNO or MB_DEFBUTTON2, IDNO) = IDYES then
      DelTree(ExpandConstant('{localappdata}\PowerPointMailMerge'), True, True, True);
end;
