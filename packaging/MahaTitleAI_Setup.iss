; MahaTitle AI Desktop Workbench — Industry-Standard Windows Installer (Inno Setup 6)

#define MyAppName "MahaTitle AI"
#define MyAppVersion "1.0.25"
#define MyAppPublisher "JM Associates"
#define MyAppExeName "MahaTitleAI.exe"
#define MyAppMutex "MahaTitleAI_SingleInstance_Mutex"

[Setup]
AppId={{8E3C6B2D-7F54-4B1E-9C8A-5D2E1A4B90F1}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} v{#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppMutex={#MyAppMutex}
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
AllowNoIcons=yes
OutputDir=..\dist_installer
OutputBaseFilename=MahaTitleAI_Setup_v{#MyAppVersion}
SetupIconFile=..\assets\mahatitle.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName} v{#MyAppVersion}
Compression=lzma2/ultra64
SolidCompression=yes
LZMAUseSeparateProcess=yes
WizardStyle=modern
CloseApplications=yes
CloseApplicationsFilter=*.exe
RestartApplications=no
VersionInfoVersion={#MyAppVersion}.0
VersionInfoCompany={#MyAppPublisher}
VersionInfoProductName={#MyAppName}
VersionInfoDescription={#MyAppName} Legal Title Investigation & Portal Verification Setup

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Dirs]
; Client-writable workspace in Documents so reports, downloaded_data & client folders never hit Program Files UAC
Name: "{userdocs}\{#MyAppName}"; Flags: uninsneveruninstall
Name: "{userdocs}\{#MyAppName}\customer_documents"; Flags: uninsneveruninstall
Name: "{userdocs}\{#MyAppName}\uploads"; Flags: uninsneveruninstall
Name: "{userdocs}\{#MyAppName}\output"; Flags: uninsneveruninstall

[Files]
Source: "..\dist\MahaTitleAI\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#MyAppName} Workbench"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\{#MyAppExeName}"
Name: "{group}\Open Client Documents & Reports"; Filename: "{userdocs}\{#MyAppName}"
Name: "{group}\{cm:UninstallProgram,{#MyAppName}}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon; IconFilename: "{app}\{#MyAppExeName}"

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent

[Code]
procedure StopRunningAppIfNeeded();
var
  ResultCode: Integer;
begin
  if CheckForMutexes('{#MyAppMutex}') then
  begin
    Exec('taskkill.exe', '/F /IM {#MyAppExeName}', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
    Sleep(700);
  end;
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  StopRunningAppIfNeeded();
  Result := '';
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usUninstall then
    StopRunningAppIfNeeded();
end;

function InitializeSetup(): Boolean;
var
  HasEdge, HasChrome: Boolean;
begin
  HasEdge := FileExists(ExpandConstant('{commonpf32}\Microsoft\Edge\Application\msedge.exe'))
          or FileExists(ExpandConstant('{commonpf64}\Microsoft\Edge\Application\msedge.exe'));
  HasChrome := FileExists(ExpandConstant('{commonpf64}\Google\Chrome\Application\chrome.exe'))
            or FileExists(ExpandConstant('{commonpf32}\Google\Chrome\Application\chrome.exe'))
            or FileExists(ExpandConstant('{localappdata}\Google\Chrome\Application\chrome.exe'));
  if (not HasEdge) and (not HasChrome) then
  begin
    if MsgBox('Microsoft Edge or Google Chrome was not detected on this PC.' + #13#10 +
              'MahaTitle AI uses Edge/Chrome for live IGR/GRAS/MahaRERA portal automation.' + #13#10#13#10 +
              'Continue installation anyway?', mbConfirmation, MB_YESNO) = IDNO then
    begin
      Result := False;
      Exit;
    end;
  end;
  Result := True;
end;
