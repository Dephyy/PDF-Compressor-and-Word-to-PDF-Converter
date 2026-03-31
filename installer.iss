; Inno Setup installer for the packaged PyInstaller EXE.
; Build requirements:
;   - Install Inno Setup on this PC
;   - Run: ISCC.exe installer.iss
;
; Install note:
;   Word -> PDF requires Microsoft Word installed (COM automation).

[Setup]
AppName=PDF Compressor
AppVersion=1.0
AppPublisher=PDF Compressor
DefaultDirName={autopf}\PDF Compressor
DefaultGroupName=PDF Compressor
OutputBaseFilename=PDF_Compressor_Installer
Compression=lzma
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64
SetupIconFile=app_icon.ico

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Create a desktop icon"; GroupDescription: "Additional icons"; Flags: unchecked

[Files]
; PyInstaller output (built with --name "PDF Compressor" and -F)
Source: "dist\PDF Compressor.exe"; DestDir: "{app}"; Flags: ignoreversion

; Application icon used by the installer + shortcuts
Source: "app_icon.ico"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\PDF Compressor"; Filename: "{app}\PDF Compressor.exe"; IconFilename: "{app}\app_icon.ico"
Name: "{commondesktop}\PDF Compressor"; Filename: "{app}\PDF Compressor.exe"; IconFilename: "{app}\app_icon.ico"; Tasks: desktopicon

[Run]
; Uncomment to launch after install:
; Filename: "{app}\PDF Compressor.exe"; Description: "Launch PDF Compressor"; Flags: nowait postinstall skipifsilent

[Code]
procedure InitializeWizard;
var
  S: string;
begin
  S := 'Note: Word → PDF conversion needs Microsoft Word installed on the target computer.' + #13#10 +
       'If Word is not installed, the Word tab will show an error.';
  MsgBox(S, mbInformation, MB_OK);
end;

