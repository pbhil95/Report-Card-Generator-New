; Script for JNV Report Card Generator Installer
; Save this as "JNV_Installer.iss"

#define MyAppName "JNV Report Card Generator XI"
#define MyAppVersion "2.0"
#define MyAppPublisher "Pankaj Bhilingwal PGT CS"
#define MyAppExeName "ReportCard_XI.exe"

[Setup]
AppId={{c2b72a65-b54a-47a1-b9e1-957dc4fef65d}}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={userdocs}\{#MyAppName}
DefaultGroupName={#MyAppName}
AllowNoIcons=yes
OutputDir=.\Installer_Output
OutputBaseFilename=XI_v2.0
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName}
PrivilegesRequired=none              
PrivilegesRequiredOverridesAllowed=dialog

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
; User options during install
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked
Name: "quicklaunchicon"; Description: "{cm:CreateQuickLaunchIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked; OnlyBelowVersion: 6.1; Check: not IsAdminInstallMode

[Files]
; Main executable
Source: ".\ReportCard_XI.exe"; DestDir: "{app}"; Flags: ignoreversion

; Critical: _internal folder (Python runtime)
Source: ".\_internal\*"; DestDir: "{app}\_internal"; Flags: ignoreversion recursesubdirs createallsubdirs

; IMAGES - Add these lines ⬇️
Source: ".\logo.png"; DestDir: "{app}"; Flags: ignoreversion
Source: ".\watermark.jpg"; DestDir: "{app}"; Flags: ignoreversion

; Create empty folders that will be populated by user
Source: ".\photos\*"; DestDir: "{app}\photos"; Flags: ignoreversion recursesubdirs createallsubdirs; Check: DirExists(ExpandConstant('{src}\photos'))

; Documentation
Source: ".\README.txt"; DestDir: "{app}"; Flags: ignoreversion isreadme

[Dirs]
; Ensure these folders exist (will be created empty if not in source)
Name: "{app}\photos"
Name: "{app}\output_reports"

[Icons]
; Start Menu shortcuts
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\{cm:UninstallProgram,{#MyAppName}}"; Filename: "{uninstallexe}"

; Desktop shortcut (if user selected the task)
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
; Optional: Launch after install
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
; Clean up user data on uninstall (optional - remove if you want to keep user files)
Type: filesandordirs; Name: "{app}\output_reports"