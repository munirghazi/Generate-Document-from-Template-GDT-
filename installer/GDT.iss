; -----------------------------------------------------------------
;  Inno Setup script for "Generate Document from Template (GDT)"
;
;  Produces a single setup.exe that:
;   - installs the app to Program Files (or per-user, configurable)
;   - creates Start Menu and (optional) Desktop shortcuts
;   - registers an uninstaller
;   - cleans up properly on uninstall
;
;  Build with:
;     "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" installer\GDT.iss
; -----------------------------------------------------------------

#define MyAppName        "Generate Document from Template"
#define MyAppShortName   "GDT"
#define MyAppVersion     "1.0.0"
#define MyAppPublisher   "GDT"
#define MyAppExeName     "GDT.exe"

[Setup]
AppId={{A6D2F0E1-9C2B-4E7F-9B6A-3F1E2C5A7D8B}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\{#MyAppShortName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
OutputDir=..\share
OutputBaseFilename=GDT_Setup_{#MyAppVersion}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
ArchitecturesInstallIn64BitMode=x64compatible
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName}
SetupIconFile=
ShowLanguageDialog=auto
DisableWelcomePage=no

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Create a &desktop shortcut"; GroupDescription: "Additional shortcuts:"; Flags: unchecked

[Files]
; Main executable
Source: "..\dist\GDT\{#MyAppExeName}"; DestDir: "{app}"; Flags: ignoreversion
; Bundled runtime (_internal folder from PyInstaller --onedir)
Source: "..\dist\GDT\_internal\*"; DestDir: "{app}\_internal"; Flags: ignoreversion recursesubdirs createallsubdirs
; Documentation
Source: "..\README.md";       DestDir: "{app}"; Flags: ignoreversion
Source: "..\HOW_TO_RUN.txt";  DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\Read me"; Filename: "{app}\README.md"
Name: "{group}\Uninstall {#MyAppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Launch {#MyAppName}"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
Type: filesandordirs; Name: "{app}\_internal"
