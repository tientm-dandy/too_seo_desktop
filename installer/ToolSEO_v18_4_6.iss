#define MyAppName "ToolSEO"
#define MyAppVersion "18.4.6"
#define MyAppExeName "ToolSEO.exe"
#define MySetupName "ToolSEO_v18.4.6_Setup"

[Setup]
; New app ID: do not replace legacy Tool SEO v1.4 installation.
AppId={{F36D8862-1C5D-4E26-9D4B-6526EA8CE4A6}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} v{#MyAppVersion}
DefaultDirName={localappdata}\Programs\ToolSEO
DefaultGroupName=ToolSEO
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=..\release
OutputBaseFilename={#MySetupName}
SetupIconFile=..\assets\cat_icon.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes
RestartApplications=no
SetupLogging=yes
VersionInfoVersion=18.4.6.0
VersionInfoProductName=ToolSEO
VersionInfoProductVersion=18.4.6
VersionInfoDescription=ToolSEO v18.4.6 Setup

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
; Unlike the previous portable build, users can UNCHECK Desktop icon.
Name: "desktopicon"; Description: "Tạo biểu tượng ToolSEO trên Desktop"; GroupDescription: "Shortcut:"; Flags: checkedonce

[Files]
; Package the entire PyInstaller ONEDIR directory into ONE Setup.exe.
Source: "..\dist\ToolSEO\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\ToolSEO v18.4.6"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"
Name: "{autodesktop}\ToolSEO v18.4.6"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Mở ToolSEO v18.4.6"; Flags: nowait postinstall skipifsilent
