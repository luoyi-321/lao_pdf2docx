; Inno Setup script — compiled by build_windows.bat (or: ISCC packaging\installer.iss)
#define AppName "Lao PDF to Word"
#define AppVersion "1.0.0"
#define AppExe "LaoPDF2Word.exe"

[Setup]
AppId={{8C1E7B54-3A0F-4C55-9E7D-6B1F2A9D4E21}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher=lao_pdf2docx
DefaultDirName={autopf}\LaoPDF2Word
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
; per-user install: no administrator rights needed
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=..\dist
OutputBaseFilename=LaoPDF2Word-Setup-{#AppVersion}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
UninstallDisplayName={#AppName}

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; GroupDescription: "Shortcuts:"

[Files]
Source: "..\dist\LaoPDF2Word\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\{#AppExe}"
Name: "{group}\Uninstall {#AppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExe}"; Description: "Start {#AppName} now"; Flags: nowait postinstall skipifsilent
