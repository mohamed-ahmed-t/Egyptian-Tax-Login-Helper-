[Setup]
AppName=AutoLogin
AppVersion=1.0
DefaultDirName={localappdata}\AutoLogin
PrivilegesRequired=lowest
OutputDir=setup
OutputBaseFilename=AutoLogin-Setup
DisableProgramGroupPage=yes

[Files]
Source: "dist\AutoLogin.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "config.json"; DestDir: "{app}"; Flags: ignoreversion
Source: "clients.xlsx"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall
Source: "README.md"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autodesktop}\AutoLogin"; Filename: "{app}\AutoLogin.exe"
Name: "{autodesktop}\AutoLogin clients"; Filename: "{app}\clients.xlsx"

[Run]
Filename: "{app}\AutoLogin.exe"; Description: "Open AutoLogin"; Flags: nowait postinstall skipifsilent
