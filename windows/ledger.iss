#define Version "1.16.1"
[Setup]
AppId=BKTC.LedgerWeb.Windows
AppName=Ledger Web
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
UninstallDisplayIcon={app}\LedgerWeb.exe
OutputDir=..\installer
OutputBaseFilename=LedgerWeb-{#Version}-Windows-x64-Setup
Compression=lzma2
SolidCompression=yes
CloseApplications=yes
RestartApplications=no
SetupLogging=yes
[Files]
Source: "..\dist\LedgerWeb\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion
[Icons]
Name: "{userprograms}\Ledger Web"; Filename: "{app}\LedgerWeb.exe"
Name: "{userdesktop}\Ledger Web"; Filename: "{app}\LedgerWeb.exe"
[Registry]
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Run"; ValueType: string; ValueName: "LedgerWeb"; ValueData: """{app}\LedgerWeb.exe"" --background"; Flags: uninsdeletevalue
[Run]
Filename: "{app}\LedgerWeb.exe"; Flags: nowait skipifsilent
Filename: "{app}\LedgerWeb.exe"; Parameters: "--background"; Flags: nowait; Check: WizardSilent
