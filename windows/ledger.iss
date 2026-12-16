#define Version "1.16.7"
[Setup]
AppId=BKTC.LedgerWeb.Windows
AppName=上海康肯营业管理系统
SetupIconFile=..\branding\app.ico
AppVersion={#Version}
AppPublisher=BKTC
DefaultDirName={localappdata}\Programs\LedgerWeb
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableWelcomePage=yes
DisableReadyPage=yes
DisableFinishedPage=yes
UninstallDisplayIcon={app}\runtime\LedgerWeb.exe
OutputDir=..\installer
OutputBaseFilename=LedgerWeb-{#Version}-Windows-x64-Setup
Compression=lzma2
SolidCompression=yes
CloseApplications=yes
RestartApplications=no
SetupLogging=yes
[InstallDelete]
Type: files; Name: "{userdesktop}\Ledger Web.lnk"
Type: files; Name: "{userprograms}\Ledger Web.lnk"
Type: files; Name: "{app}\LedgerWeb.exe"
[Files]
Source: "..\dist\LedgerWeb\*"; DestDir: "{app}\runtime"; Flags: recursesubdirs ignoreversion
[Icons]
Name: "{userprograms}\上海康肯营业管理系统"; Filename: "{app}\runtime\LedgerWeb.exe"
Name: "{userdesktop}\上海康肯营业管理系统"; Filename: "{app}\runtime\LedgerWeb.exe"
[Registry]
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Run"; ValueType: string; ValueName: "LedgerWeb"; ValueData: """{app}\runtime\LedgerWeb.exe"" --background"; Flags: uninsdeletevalue
[Run]
Filename: "{app}\runtime\LedgerWeb.exe"; Flags: nowait skipifsilent
Filename: "{app}\runtime\LedgerWeb.exe"; Parameters: "--background"; Flags: nowait; Check: WizardSilent
