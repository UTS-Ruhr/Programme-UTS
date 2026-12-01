; Inno-Setup-Skript fuer das Installationsprogramm der Auftragsverarbeitung.
;
; Erwartet den fertigen PyInstaller-Build unter dist\Auftragsverarbeitung\.
; Bauen (macht die GitHub-Actions-Pipeline automatisch):
;   iscc /DMyAppVersion=1.0.0 installer\auftragsverarbeitung.iss
; Ergebnis: dist\installer\Auftragsverarbeitung-Setup-<Version>.exe

#ifndef MyAppVersion
  #define MyAppVersion "0.0.0"
#endif

#define MyAppName "UTS Auftragsverarbeitung"
#define MyAppExeName "Auftragsverarbeitung.exe"
#define MyAppPublisher "Umformtechnik Stade"

[Setup]
AppId={{6C1E7A52-3F0B-4C8E-9A4D-2B7E5F1C9D31}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
; Installation ohne Administratorrechte moeglich (dann im Benutzerprofil).
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=..\dist\installer
OutputBaseFilename=Auftragsverarbeitung-Setup-{#MyAppVersion}
SetupIconFile=auftragsverarbeitung.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
; Laufende Instanz vor dem Update schliessen.
CloseApplications=yes

[Languages]
Name: "german"; MessagesFile: "compiler:Languages\German.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
; Alte Programmdateien bei Updates vollstaendig ersetzen. Einstellungen und
; Stammdaten liegen in %APPDATA%\Auftragsverarbeitung und bleiben erhalten.
Source: "..\dist\Auftragsverarbeitung\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[InstallDelete]
Type: filesandordirs; Name: "{app}\_internal"

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\{cm:UninstallProgram,{#MyAppName}}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#MyAppName}}"; Flags: nowait postinstall skipifsilent
