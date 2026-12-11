; ==============================================================================
; Inno Setup 6 Installer Script for LedgerFlow
; Target Platform: 64-bit Windows 10 and Windows 11
; Installation Scope: Per-user (non-elevated, no administrator privileges required)
; ==============================================================================

#define MyAppName "LedgerFlow"
#define MyAppVersion "1.1.0"
#define MyAppPublisher "LedgerFlow"
#define MyAppExeName "LedgerFlow.exe"
#define MyAppId "{{49BF509E-4C3D-4A60-9341-40D7E71C8A37}"

[Setup]
; --- Application Identity ---
AppId={#MyAppId}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}

; --- Base Paths & Compiler Resolution ---
; SourceDir is anchored to the project root (..) relative to this script directory.
; All relative source paths below resolve cleanly from the project root.
SourceDir=..
OutputDir=dist\installer
OutputBaseFilename=LedgerFlow_Setup_v{#MyAppVersion}
SetupIconFile=assets\gst_pdf_excel.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName}

; --- Target Architecture & OS Requirements ---
; Targets 64-bit Windows 10 and Windows 11.
; 'x64compatible' supports native 64-bit x86-64 and Arm64 (under Windows 11 emulation).
; (For Inno Setup versions 6.0 to 6.2, replace 'x64compatible' with 'x64')
MinVersion=10.0
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible

; --- Installation Scope & Destination Directory ---
; Non-administrative, per-user installation without UAC elevation.
; Binary and runtime files install into the user's local Programs directory.
; This is completely distinct from the persistent data directory (%LOCALAPPDATA%\GST_PDF_Excel).
PrivilegesRequired=lowest
DefaultDirName={localappdata}\Programs\LedgerFlow
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes

; --- Packaging & Compression ---
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
; Desktop shortcut is optional and unchecked by default
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
; Copy complete staged onedir distribution into {app}.
; Recurses subdirectories to preserve the '_internal' folder and all dependencies.
; NOTE: Points strictly to PyInstaller output 'dist\LedgerFlow\*'.
Source: "dist\LedgerFlow\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
; Start Menu shortcut targeting the installed executable
Name: "{autoprograms}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\{#MyAppExeName}"
; Optional desktop shortcut targeting the installed executable
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
; Optional post-install launch
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent

; ==============================================================================
; USER DATA SAFETY GUARANTEE:
; - No files are installed into %LOCALAPPDATA%\GST_PDF_Excel (persistent data dir).
; - No [UninstallDelete] or [InstallDelete] directives are defined.
; - Uninstaller removes only files and folders deployed into {app}.
; - SQLite database (history.db), logs (app.log), and workbook backups are preserved.
; ==============================================================================
