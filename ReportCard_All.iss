; ============================================================
; ReportCard_All.iss
; Unified Inno Setup installer for all three JNV Report Card formats.
;
; Before running this script:
;   1. Build all three exes:  python build_all.py
;   2. Open this .iss in Inno Setup Compiler and click Build -> Compile.
;
; Output:  .\Installer_Output\JNV_ReportCards_All_v4.0.exe
; ============================================================

#define AppVersion    "4.0"
#define AppPublisher  "JNV"
#define AppURL        "https://jnv.gov.in"

; -- Source folders (relative to this .iss) ----------------------------------
#define SrcVI    "ReportCard VI-VIII\dist\VI-VIII"
#define SrcIX    "ReportCard IX\dist\ReportCard_IX"
#define SrcXI    "ReportCard XI\dist\ReportCard_XI"

; -- Install-time base folder inside Documents --------------------------------
#define DocsBase "{userdocs}\JNV Report Cards"

[Setup]
AppId={{B7F3E291-4D12-4C8A-9A5F-D8E2C1A047B6}
AppName=JNV Report Card Suite
AppVersion={#AppVersion}
AppPublisher={#AppPublisher}
AppPublisherURL={#AppURL}
AppSupportURL={#AppURL}
AppUpdatesURL={#AppURL}
DefaultDirName={autopf}\JNV Report Card Suite
DefaultGroupName=JNV Report Card Suite
AllowNoIcons=yes
OutputDir=.\Installer_Output
OutputBaseFilename=JNV_ReportCards_All_v{#AppVersion}
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
LicenseFile=
; No license file -- remove the line above if you add one
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=commandline
DisableProgramGroupPage=yes
UninstallDisplayName=JNV Report Card Suite
UninstallDisplayIcon={app}\unins000.exe

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

; ============================================================
; COMPONENTS  (user ticks what they want to install)
; ============================================================
[Types]
Name: "full";    Description: "Full installation (all three formats)"
Name: "custom";  Description: "Custom installation";         Flags: iscustom

[Components]
Name: "vi";   Description: "Class VI-VIII Report Card";  Types: full custom
Name: "ix";   Description: "Class IX Report Card";       Types: full custom
Name: "xi";   Description: "Class XI Report Card";       Types: full custom

; ============================================================
; FILES
; ============================================================
[Files]

; -- SHARED TEMPLATES ---------------------------------------------------------
; All three formats look for shared templates at:
;   {userdocs}\JNV Report Cards\shared\templates\
; so install them once here, shared by all formats.
Source: "shared\templates\*"; DestDir: "{userdocs}\JNV Report Cards\shared\templates"; Flags: ignoreversion recursesubdirs createallsubdirs
; Shared PyInstaller runtime (_internal)
; Install once, then create per-app _internal links in [Code].
Source: "{#SrcXI}\_internal\*"; DestDir: "{userdocs}\JNV Report Cards\_shared_internal"; Components: vi ix xi; Flags: ignoreversion recursesubdirs createallsubdirs


; -- CLASS VI-VIII ------------------------------------------------------------
; Main executable
Source: "{#SrcVI}\VI-VIII.exe";           DestDir: "{userdocs}\JNV Report Cards\VI-VIII"; Components: vi; Flags: ignoreversion

; Templates (Jinja2 HTML/CSS - copied to user docs so they are writeable)
Source: "ReportCard VI-VIII\templates\*"; DestDir: "{userdocs}\JNV Report Cards\VI-VIII\templates"; Components: vi; Flags: ignoreversion recursesubdirs createallsubdirs

; Logo / watermark assets (include whichever exist)
Source: "ReportCard VI-VIII\logo.png";      DestDir: "{userdocs}\JNV Report Cards\VI-VIII"; Components: vi; Flags: ignoreversion skipifsourcedoesntexist
Source: "ReportCard VI-VIII\logo.jpg";      DestDir: "{userdocs}\JNV Report Cards\VI-VIII"; Components: vi; Flags: ignoreversion skipifsourcedoesntexist
Source: "ReportCard VI-VIII\watermark.png"; DestDir: "{userdocs}\JNV Report Cards\VI-VIII"; Components: vi; Flags: ignoreversion skipifsourcedoesntexist
Source: "ReportCard VI-VIII\watermark.jpg"; DestDir: "{userdocs}\JNV Report Cards\VI-VIII"; Components: vi; Flags: ignoreversion skipifsourcedoesntexist

; Subject configuration (installed only if missing, so user edits are preserved)
Source: "ReportCard VI-VIII\subjects_config.json"; DestDir: "{userdocs}\JNV Report Cards\VI-VIII"; Components: vi; Flags: ignoreversion onlyifdoesntexist

; README
Source: "ReportCard VI-VIII\README.txt"; DestDir: "{userdocs}\JNV Report Cards\VI-VIII"; Components: vi; Flags: ignoreversion skipifsourcedoesntexist isreadme


; -- CLASS IX -----------------------------------------------------------------
Source: "{#SrcIX}\ReportCard_IX.exe";     DestDir: "{userdocs}\JNV Report Cards\IX"; Components: ix; Flags: ignoreversion

Source: "ReportCard IX\templates\*";      DestDir: "{userdocs}\JNV Report Cards\IX\templates"; Components: ix; Flags: ignoreversion recursesubdirs createallsubdirs

Source: "ReportCard IX\logo.png";         DestDir: "{userdocs}\JNV Report Cards\IX"; Components: ix; Flags: ignoreversion skipifsourcedoesntexist
Source: "ReportCard IX\logo.jpg";         DestDir: "{userdocs}\JNV Report Cards\IX"; Components: ix; Flags: ignoreversion skipifsourcedoesntexist
Source: "ReportCard IX\watermark.png";    DestDir: "{userdocs}\JNV Report Cards\IX"; Components: ix; Flags: ignoreversion skipifsourcedoesntexist
Source: "ReportCard IX\watermark.jpg";    DestDir: "{userdocs}\JNV Report Cards\IX"; Components: ix; Flags: ignoreversion skipifsourcedoesntexist

Source: "ReportCard IX\subjects_config.json"; DestDir: "{userdocs}\JNV Report Cards\IX"; Components: ix; Flags: ignoreversion onlyifdoesntexist

Source: "ReportCard IX\README.txt";       DestDir: "{userdocs}\JNV Report Cards\IX"; Components: ix; Flags: ignoreversion skipifsourcedoesntexist isreadme


; -- CLASS XI -----------------------------------------------------------------
Source: "{#SrcXI}\ReportCard_XI.exe";     DestDir: "{userdocs}\JNV Report Cards\XI"; Components: xi; Flags: ignoreversion
Source: "ReportCard XI\templates\*";      DestDir: "{userdocs}\JNV Report Cards\XI\templates"; Components: xi; Flags: ignoreversion recursesubdirs createallsubdirs


Source: "ReportCard XI\logo.png";         DestDir: "{userdocs}\JNV Report Cards\XI"; Components: xi; Flags: ignoreversion skipifsourcedoesntexist
Source: "ReportCard XI\logo.jpg";         DestDir: "{userdocs}\JNV Report Cards\XI"; Components: xi; Flags: ignoreversion skipifsourcedoesntexist
Source: "ReportCard XI\watermark.png";    DestDir: "{userdocs}\JNV Report Cards\XI"; Components: xi; Flags: ignoreversion skipifsourcedoesntexist
Source: "ReportCard XI\watermark.jpg";    DestDir: "{userdocs}\JNV Report Cards\XI"; Components: xi; Flags: ignoreversion skipifsourcedoesntexist

Source: "ReportCard XI\README.txt";       DestDir: "{userdocs}\JNV Report Cards\XI"; Components: xi; Flags: ignoreversion skipifsourcedoesntexist isreadme


; ============================================================
; DIRECTORIES  (created even if empty, so the app can write here)
; ============================================================
[Dirs]
; VI-VIII
Name: "{userdocs}\JNV Report Cards\VI-VIII\photos";         Components: vi; Permissions: users-modify
Name: "{userdocs}\JNV Report Cards\VI-VIII\output_reports"; Components: vi; Permissions: users-modify

; IX
Name: "{userdocs}\JNV Report Cards\IX\photos";              Components: ix; Permissions: users-modify
Name: "{userdocs}\JNV Report Cards\IX\output_reports";      Components: ix; Permissions: users-modify

; XI
Name: "{userdocs}\JNV Report Cards\XI\photos";              Components: xi; Permissions: users-modify
Name: "{userdocs}\JNV Report Cards\XI\output_reports";      Components: xi; Permissions: users-modify


; ============================================================
; DESKTOP SHORTCUTS  (optional task -- shown on installer page)
; ============================================================
[Tasks]
Name: "desktopicon_vi"; Description: "Create Desktop shortcut for Class VI-VIII"; GroupDescription: "Desktop shortcuts:"; Components: vi; Flags: unchecked
Name: "desktopicon_ix"; Description: "Create Desktop shortcut for Class IX";      GroupDescription: "Desktop shortcuts:"; Components: ix; Flags: unchecked
Name: "desktopicon_xi"; Description: "Create Desktop shortcut for Class XI";      GroupDescription: "Desktop shortcuts:"; Components: xi; Flags: unchecked

; ============================================================
; ALL SHORTCUTS  (Start Menu + Desktop -- single [Icons] section)
; ============================================================
[Icons]
; VI-VIII -- Start Menu
Name: "{group}\Class VI-VIII Report Card"; Filename: "{userdocs}\JNV Report Cards\VI-VIII\VI-VIII.exe"; WorkingDir: "{userdocs}\JNV Report Cards\VI-VIII"; Components: vi
Name: "{group}\Class VI-VIII -- Open Reports Folder"; Filename: "{userdocs}\JNV Report Cards\VI-VIII\output_reports"; Components: vi

; IX -- Start Menu
Name: "{group}\Class IX Report Card"; Filename: "{userdocs}\JNV Report Cards\IX\ReportCard_IX.exe"; WorkingDir: "{userdocs}\JNV Report Cards\IX"; Components: ix
Name: "{group}\Class IX -- Open Reports Folder"; Filename: "{userdocs}\JNV Report Cards\IX\output_reports"; Components: ix

; XI -- Start Menu
Name: "{group}\Class XI Report Card"; Filename: "{userdocs}\JNV Report Cards\XI\ReportCard_XI.exe"; WorkingDir: "{userdocs}\JNV Report Cards\XI"; Components: xi
Name: "{group}\Class XI -- Open Reports Folder"; Filename: "{userdocs}\JNV Report Cards\XI\output_reports"; Components: xi

; Uninstall entry in Start Menu
Name: "{group}\Uninstall JNV Report Card Suite"; Filename: "{uninstallexe}"

; Desktop shortcuts (only created when user ticked the task above)
Name: "{autodesktop}\Class VI-VIII Report Card"; Filename: "{userdocs}\JNV Report Cards\VI-VIII\VI-VIII.exe";  WorkingDir: "{userdocs}\JNV Report Cards\VI-VIII"; Tasks: desktopicon_vi; Components: vi
Name: "{autodesktop}\Class IX Report Card";      Filename: "{userdocs}\JNV Report Cards\IX\ReportCard_IX.exe"; WorkingDir: "{userdocs}\JNV Report Cards\IX";      Tasks: desktopicon_ix; Components: ix
Name: "{autodesktop}\Class XI Report Card";      Filename: "{userdocs}\JNV Report Cards\XI\ReportCard_XI.exe"; WorkingDir: "{userdocs}\JNV Report Cards\XI";      Tasks: desktopicon_xi; Components: xi


; ============================================================
; POST-INSTALL: LAUNCH  (optional)
; ============================================================
[Run]
Filename: "{userdocs}\JNV Report Cards\VI-VIII\VI-VIII.exe";     Description: "Launch Class VI-VIII Report Card now"; WorkingDir: "{userdocs}\JNV Report Cards\VI-VIII"; Flags: nowait postinstall skipifsilent; Components: vi
Filename: "{userdocs}\JNV Report Cards\IX\ReportCard_IX.exe";    Description: "Launch Class IX Report Card now";      WorkingDir: "{userdocs}\JNV Report Cards\IX";      Flags: nowait postinstall skipifsilent; Components: ix
Filename: "{userdocs}\JNV Report Cards\XI\ReportCard_XI.exe";    Description: "Launch Class XI Report Card now";      WorkingDir: "{userdocs}\JNV Report Cards\XI";      Flags: nowait postinstall skipifsilent; Components: xi


; ============================================================
; UNINSTALL CLEANUP  (remove folders the app writes to)
; ============================================================
[UninstallDelete]
; Remove the entire install dirs (including user-generated reports)
; Change Type to "filesandordirs" only if you want a clean uninstall.
; Using "dirifempty" here so user report data is NOT deleted automatically.
Type: filesandordirs; Name: "{userdocs}\JNV Report Cards\VI-VIII\_internal"; Components: vi
Type: dirifempty; Name: "{userdocs}\JNV Report Cards\VI-VIII\output_reports"; Components: vi
Type: dirifempty; Name: "{userdocs}\JNV Report Cards\VI-VIII\photos";          Components: vi
Type: dirifempty; Name: "{userdocs}\JNV Report Cards\VI-VIII";                 Components: vi

Type: filesandordirs; Name: "{userdocs}\JNV Report Cards\IX\_internal";                      Components: ix
Type: dirifempty; Name: "{userdocs}\JNV Report Cards\IX\output_reports";       Components: ix
Type: dirifempty; Name: "{userdocs}\JNV Report Cards\IX\photos";               Components: ix
Type: dirifempty; Name: "{userdocs}\JNV Report Cards\IX";                      Components: ix

Type: filesandordirs; Name: "{userdocs}\JNV Report Cards\XI\_internal";                      Components: xi
Type: dirifempty; Name: "{userdocs}\JNV Report Cards\XI\output_reports";       Components: xi
Type: dirifempty; Name: "{userdocs}\JNV Report Cards\XI\photos";               Components: xi
Type: dirifempty; Name: "{userdocs}\JNV Report Cards\XI";                      Components: xi

Type: filesandordirs; Name: "{userdocs}\JNV Report Cards\_shared_internal"
Type: dirifempty; Name: "{userdocs}\JNV Report Cards\shared\templates"
Type: dirifempty; Name: "{userdocs}\JNV Report Cards\shared"
Type: dirifempty; Name: "{userdocs}\JNV Report Cards"

[Code]
function CreateHardLink(lpFileName, lpExistingFileName: string; lpSecurityAttributes: Integer): Boolean;
  external 'CreateHardLinkW@kernel32.dll stdcall';

procedure HardLinkDirRecursive(const SrcDir, DstDir: string);
var
  FindRec: TFindRec;
  SrcPath: string;
  DstPath: string;
begin
  ForceDirectories(DstDir);

  if FindFirst(AddBackslash(SrcDir) + '*', FindRec) then
  begin
    try
      repeat
        if (FindRec.Name <> '.') and (FindRec.Name <> '..') then
        begin
          SrcPath := AddBackslash(SrcDir) + FindRec.Name;
          DstPath := AddBackslash(DstDir) + FindRec.Name;
          if (FindRec.Attributes and FILE_ATTRIBUTE_DIRECTORY) <> 0 then
            HardLinkDirRecursive(SrcPath, DstPath)
          else
          begin
            if not CreateHardLink(DstPath, SrcPath, 0) then
            begin
              // Fallback for non-NTFS / restricted systems
              if not CopyFile(SrcPath, DstPath, False) then
                Log('Failed to link/copy: ' + SrcPath + ' -> ' + DstPath);
            end;
          end;
        end;
      until not FindNext(FindRec);
    finally
      FindClose(FindRec);
    end;
  end;
end;

procedure EnsureInternalForApp(const AppDir: string);
var
  SharedInternal: string;
  LinkDir: string;
begin
  SharedInternal := ExpandConstant('{userdocs}\JNV Report Cards\_shared_internal');
  LinkDir := AddBackslash(AppDir) + '_internal';

  if not DirExists(SharedInternal) then
  begin
    Log('Shared runtime not found: ' + SharedInternal);
    Exit;
  end;

  // Always refresh _internal so a Python version upgrade (e.g. 3.13 -> 3.14)
  // replaces the old DLLs instead of leaving a stale copy behind.
  if DirExists(LinkDir) then
  begin
    Log('Removing stale _internal before refresh: ' + LinkDir);
    DelTree(LinkDir, True, True, True);
  end;

  Log('Creating _internal from shared runtime (hard-link mode): ' + LinkDir);
  HardLinkDirRecursive(SharedInternal, LinkDir);
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    if WizardIsComponentSelected('vi') then
      EnsureInternalForApp(ExpandConstant('{userdocs}\JNV Report Cards\VI-VIII'));
    if WizardIsComponentSelected('ix') then
      EnsureInternalForApp(ExpandConstant('{userdocs}\JNV Report Cards\IX'));
    if WizardIsComponentSelected('xi') then
      EnsureInternalForApp(ExpandConstant('{userdocs}\JNV Report Cards\XI'));
  end;
end;


