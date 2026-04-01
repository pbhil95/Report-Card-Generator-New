; Script for JNV Report Card Generator Installer
; Save this as "JNV_Installer.iss"

#define MyAppName "JNV Report Card IX"
#define MyAppVersion "3.0"
#define MyAppPublisher "Pankaj Bhilingwal PGT CS"
#define MyAppExeName "ReportCard_IX.exe"

[Setup]
AppId={{ae4a657a-cb40-442f-a21e-ae479befe522}}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={userdocs}\{#MyAppName}
DefaultGroupName={#MyAppName}
AllowNoIcons=yes
OutputDir=.\Installer_Output
OutputBaseFilename=IX_v3.0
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
Source: ".\ReportCard_IX.exe"; DestDir: "{app}"; Flags: ignoreversion

; Critical: _internal folder (Python runtime)
Source: ".\_internal\*"; DestDir: "{app}\_internal"; Flags: ignoreversion recursesubdirs createallsubdirs

; HTML Templates
Source: ".\templates\*"; DestDir: "{app}\templates"; Flags: ignoreversion recursesubdirs createallsubdirs

; IMAGES - Add these lines ⬇️
Source: ".\logo.png"; DestDir: "{app}"; Flags: ignoreversion
Source: ".\watermark.jpg"; DestDir: "{app}"; Flags: ignoreversion
Source: ".\subjects_config.json"; DestDir: "{app}"; Flags: ignoreversion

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