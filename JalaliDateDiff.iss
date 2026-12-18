\
#define MyAppName "JalaliDateDiff"
#define MyAppVersion "1.0.0"
#define MyAppPublisher "JalaliDateDiff"
#define MyAppExeName "JalaliDateDiff.exe"

[Setup]
AppId={{A9E24B4B-8E2B-4E74-93D2-0D0B9E6B7F21}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\JalaliDateDiff
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
OutputDir=installer_output
OutputBaseFilename=JalaliDateDiff-Setup
Compression=lzma
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64
PrivilegesRequired=admin
UninstallDisplayIcon={app}\{#MyAppExeName}

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Create a desktop shortcut"; GroupDescription: "Additional shortcuts:"; Flags: unchecked

[Files]
Source: "dist\JalaliDateDiff.exe"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\JalaliDateDiff"; Filename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\JalaliDateDiff"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Launch JalaliDateDiff"; Flags: postinstall nowait skipifsilent
