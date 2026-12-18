#ifndef AppVersion
  #error AppVersion must be supplied by build.ps1
#endif
#ifndef AppExecutable
  #error AppExecutable must be supplied by build.ps1
#endif
#define RegistryKey "Software\Microsoft\Windows\CurrentVersion\Run"

[Setup]
AppId=QuickFolders
AppName=QuickFolders
AppVersion={#AppVersion}
AppPublisher=Voltura AB
AppPublisherURL=https://voltura.github.io/QuickFolders/
VersionInfoVersion={#AppVersion}
VersionInfoCompany=Voltura AB
VersionInfoDescription=QuickFolders Setup
DefaultDirName={localappdata}\QuickFolders
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableReadyPage=yes
PrivilegesRequired=lowest
MinVersion=10.0.22000
SetupIconFile=icon.ico
UninstallDisplayIcon={app}\QuickFolders.exe
OutputBaseFilename=QuickFolders-Setup
WizardStyle=modern dynamic
Compression=lzma2
SolidCompression=yes
AppMutex=6E56B35E-17AB-4601-9D7C-52DE524B7A2D
#ifdef SignRelease
SignTool=release
SignedUninstaller=yes
#endif

[Files]
Source: "{#AppExecutable}"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{userprograms}\QuickFolders"; Filename: "{app}\QuickFolders.exe"

[Registry]
Root: HKCU; Subkey: "{#RegistryKey}"; ValueType: string; ValueName: "QuickFolders"; ValueData: """{app}\QuickFolders.exe"""; Check: StartWithWindowsSelected
Root: HKCU; Subkey: "{#RegistryKey}"; ValueType: none; ValueName: "QuickFolders"; Flags: deletevalue; Check: not StartWithWindowsSelected

[Run]
Filename: "{app}\QuickFolders.exe"; Description: "Launch QuickFolders"; Flags: nowait postinstall skipifsilent

[Messages]
HelpTextNote=/STARTWITHWINDOWS=0 or =1%nChoose whether QuickFolders starts when you sign in.

[Code]
const
  RunKey = '{#RegistryKey}';
  UninstallKey = 'Software\Microsoft\Windows\CurrentVersion\Uninstall\QuickFolders';
  ConfigFile = '{userappdata}\QuickFolders\QuickFolders.config';
  HistoryFile = '{localappdata}\QuickFolders\RecentFolders.json';
  StartParameter = '/STARTWITHWINDOWS=';

var
  StartupPage: TInputOptionWizardPage;

procedure InitializeWizard;
var
  I: Integer;
  Argument, StartupCommand: String;
  StartWithWindows: Boolean;
begin
  StartWithWindows := True;
  if RegKeyExists(HKCU, UninstallKey) or RegKeyExists(HKCU, UninstallKey + '_is1') then
    StartWithWindows := RegQueryStringValue(HKCU, RunKey, 'QuickFolders', StartupCommand) and
      (Trim(StartupCommand) <> '');

  for I := 1 to ParamCount do
  begin
    Argument := ParamStr(I);
    if CompareText(Argument, StartParameter + '0') = 0 then
      StartWithWindows := False
    else if CompareText(Argument, StartParameter + '1') = 0 then
      StartWithWindows := True;
  end;

  StartupPage := CreateInputOptionPage(wpSelectDir, 'Start with Windows',
    'Choose when QuickFolders starts.',
    'QuickFolders can start at sign-in. You can also manage startup in Windows Settings.', False, False);
  StartupPage.Add('Start with Windows');
  StartupPage.Values[0] := StartWithWindows;
end;

function StartWithWindowsSelected: Boolean;
begin
  Result := StartupPage.Values[0];
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  OldLocation: String;
begin
  if (CurStep = ssPostInstall) and
    RegQueryStringValue(HKCU, UninstallKey, 'InstallLocation', OldLocation) and
    (CompareText(RemoveBackslashUnlessRoot(OldLocation), ExpandConstant('{app}')) = 0) then
  begin
    // The old NSIS uninstaller would remove the files we just installed.
    DeleteFile(ExpandConstant('{app}\Uninstall.exe'));
    RegDeleteKeyIncludingSubkeys(HKCU, UninstallKey);
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
var
  StartupCommand, AppPath: String;
begin
  if CurUninstallStep <> usPostUninstall then
    Exit;

  AppPath := ExpandConstant('{app}\QuickFolders.exe');
  if RegQueryStringValue(HKCU, RunKey, 'QuickFolders', StartupCommand) and
    ((CompareText(StartupCommand, AppPath) = 0) or (CompareText(StartupCommand, '"' + AppPath + '"') = 0)) then
    RegDeleteValue(HKCU, RunKey, 'QuickFolders');

  if not UninstallSilent and (FileExists(ExpandConstant(ConfigFile)) or FileExists(ExpandConstant(HistoryFile))) and
    (MsgBox('Do you also want to remove QuickFolders settings and recent folder history?', mbConfirmation, MB_YESNO) = IDYES) then
  begin
    DeleteFile(ExpandConstant(ConfigFile));
    DeleteFile(ExpandConstant(HistoryFile));
    DeleteFile(ExpandConstant(HistoryFile) + '.tmp');
    RemoveDir(ExpandConstant('{userappdata}\QuickFolders'));
    RegDeleteValue(HKCU, 'Software\QuickFolders\TrayPromotion', AppPath);
  end;
end;
