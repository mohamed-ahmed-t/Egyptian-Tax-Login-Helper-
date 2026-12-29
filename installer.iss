#define AppName "Egyptian Tax Login Helper"
#define AppExe "Egyptian-Tax-Login-Helper.exe"

[Setup]
AppName={#AppName}
AppVersion=1.0
DefaultDirName={localappdata}\EgyptianTaxLoginHelper
PrivilegesRequired=lowest
OutputDir=setup
OutputBaseFilename=Egyptian-Tax-Login-Helper-Setup
DisableProgramGroupPage=yes

[Files]
Source: "dist\Egyptian-Tax-Login-Helper\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "logo.png"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "config.json"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"

[Run]
Filename: "{app}\{#AppExe}"; Description: "Open {#AppName}"; Flags: nowait postinstall skipifsilent
