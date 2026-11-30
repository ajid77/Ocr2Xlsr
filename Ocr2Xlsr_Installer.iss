[Setup]
AppId={{8F4E9A21-7C52-4B8D-9E10-KPT2026RESIT}
AppName=Sistem Automasi Resit Kerajaan (Ocr2Xlsr)
AppVersion=1.03
AppVerName=Sistem Automasi Resit Kerajaan (Ocr2Xlsr) v1.03
AppPublisher=Unit Kutipan Balik, Seksyen Kewangan dan Pentadbiran, Bahagian Biasiswa, KPT
DefaultDirName=C:\Ocr2Xlsr
DisableDirPage=no
DefaultGroupName=Sistem Resit Kerajaan (KPT)
OutputDir=InstallerOutput
OutputBaseFilename=Setup_Sistem_Resit_Kerajaan_v1.03
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
PrivilegesRequired=admin
CloseApplications=yes
UsePreviousAppDir=yes
VersionInfoVersion=1.0.3.0

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"
Name: "copysamples"; Description: "Sertakan fail sampel (RESIT MASTERLIST 2026.xlsx & fail PDF) ke dalam C:\Ocr2Xlsr"; GroupDescription: "Fail Sampel & Masterlist:"

[Dirs]
Name: "{app}"; Permissions: users-modify

[Files]
; 1. Fail Aplikasi Utama (sentiasa dikemas kini ke versi 1.03 yang baharu)
Source: "dist\Sistem_Resit_Kerajaan.exe"; DestDir: "{app}"; Flags: ignoreversion

; 2. Fail Masterlist & Sampel PDF (Dilindungi: TIDAK akan menimpa fail sedia ada & TIDAK dipadam semasa uninstall)
Source: "SampleFiles\RESIT MASTERLIST 2026.xlsx"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall; Tasks: copysamples
Source: "SampleFiles\sharp_20261126_085601.pdf"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall; Tasks: copysamples
Source: "SampleFiles\sharp_20261126_085635.pdf"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall; Tasks: copysamples
Source: "SampleFiles\sharp_20261126_085717.pdf"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall; Tasks: copysamples
Source: "SampleFiles\sharp_20261126_085816.pdf"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall; Tasks: copysamples

; Pilihan tambahan: Jika anda mahu sertakan RESIT JUMAAT.pdf sebagai sampel ujian, buang tanda ';' di bawah dan letakkan failnya dalam SampleFiles\
; Source: "SampleFiles\RESIT JUMAAT.pdf"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall; Tasks: copysamples

[Icons]
Name: "{group}\Sistem Resit Kerajaan v1.03"; Filename: "{app}\Sistem_Resit_Kerajaan.exe"
Name: "{autodesktop}\Sistem Resit Kerajaan"; Filename: "{app}\Sistem_Resit_Kerajaan.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\Sistem_Resit_Kerajaan.exe"; Description: "Lancarkan Sistem Resit Kerajaan v1.03 sekarang"; Flags: nowait postinstall skipifsilent