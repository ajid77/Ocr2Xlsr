[Setup]
AppId={{8E2E4C9A-5B3F-4D7E-9A12-3F4E5D6C7B8A}
AppName=Sistem Automasi Resit Kerajaan (v2.6.0)
AppVersion=2.6.0
AppPublisher=Unit Kutipan Balik, Bahagian Biasiswa, KPT
DefaultDirName=C:\Ocr2Xlsr
DefaultGroupName=Sistem Automasi Resit Kerajaan
DisableProgramGroupPage=yes
OutputDir=.\installer_output
OutputBaseFilename=Ocr2Xlsr_Setup_v2.6.0
Compression=lzma2/ultra64
SolidCompression=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
WizardStyle=modern
PrivilegesRequired=lowest
UninstallDisplayIcon={app}\ResitMasterlist_v2.6.0.exe

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Dirs]
Name: "{app}"; Permissions: users-modify
Name: "C:\Ocr2Xlsr"; Permissions: users-modify

[Files]
Source: "ResitMasterlist_v2.6.0.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "BlueBearRunning.gif"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "README.md"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
; Jika mahu sertakan folder Tesseract-OCR sekali dalam installer, nyahkomen baris di bawah:
; Source: "Tesseract-OCR\*"; DestDir: "{app}\Tesseract-OCR"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Sistem Automasi Resit Kerajaan v2.6.0"; Filename: "{app}\ResitMasterlist_v2.6.0.exe"
Name: "{autodesktop}\Sistem Automasi Resit Kerajaan v2.6.0"; Filename: "{app}\ResitMasterlist_v2.6.0.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\ResitMasterlist_v2.6.0.exe"; Description: "Jalankan Sistem Automasi Resit Kerajaan v2.6.0 sekarang"; Flags: nowait postinstall skipifsilent