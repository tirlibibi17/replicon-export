; Inno Setup 6 script for Replicon Export.
; Built by GitHub Actions:  iscc /DMyAppVersion=1.2.3 installer\replicon.iss
; Expects dist\RepliconExport\ (PyInstaller one-folder output) and replicon.ico.

#ifndef MyAppVersion
  #define MyAppVersion "0.0.0"
#endif
#define MyAppName "Replicon Export"
#define MyAppExe "RepliconExport.exe"
#define MyAppUrl "https://github.com/tirlibibi17/replicon-export"

[Setup]
AppId={{C70F6992-A26D-4B6B-AAE5-5BBF6BE3571E}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher=tirlibibi17
AppPublisherURL={#MyAppUrl}
AppSupportURL={#MyAppUrl}/issues
AppUpdatesURL={#MyAppUrl}/releases
; Per-user install by default: no admin rights needed (works on locked-down PCs).
; The first page lets an admin choose "all users" instead.
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
DefaultDirName={autopf}\RepliconExport
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
SetupIconFile=..\replicon.ico
LicenseFile=..\LICENSE
UninstallDisplayIcon={app}\{#MyAppExe}
UninstallDisplayName={#MyAppName}
OutputDir=..\dist
OutputBaseFilename=RepliconExport-Setup-{#MyAppVersion}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0

[Languages]
Name: "french"; MessagesFile: "compiler:Languages\French.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[CustomMessages]
english.DesktopTask=Create a desktop shortcut
french.DesktopTask=Créer un raccourci sur le bureau
english.LaunchApp=Start Replicon Export now
french.LaunchApp=Lancer Replicon Export maintenant

[Tasks]
Name: "desktopicon"; Description: "{cm:DesktopTask}"; Flags: unchecked

[InstallDelete]
; An upgrade replaces the whole program folder, so files dropped by a newer
; build of a library do not linger
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "..\dist\RepliconExport\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExe}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExe}"; Description: "{cm:LaunchApp}"; Flags: nowait postinstall skipifsilent
; After an update started from the app (Mises à jour): silent install, then
; start the app again
Filename: "{app}\{#MyAppExe}"; Flags: nowait runasoriginaluser; Check: ShouldRelaunch

[Code]
// /RELAUNCH=1 is passed by updater.py when the app installs its own update
function ShouldRelaunch(): Boolean;
begin
  Result := ExpandConstant('{param:RELAUNCH|0}') = '1';
end;

procedure StopRunningApp();
var
  ResultCode: Integer;
begin
  Exec(ExpandConstant('{sys}\taskkill.exe'), '/F /IM {#MyAppExe}', '', SW_HIDE,
       ewWaitUntilTerminated, ResultCode);
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  StopRunningApp();
  Result := '';
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  // Settings, the saved Replicon session and the log stay in
  // %LOCALAPPDATA%\RepliconExport; exported files in Documents are kept.
  if CurUninstallStep = usUninstall then
    StopRunningApp();
end;
