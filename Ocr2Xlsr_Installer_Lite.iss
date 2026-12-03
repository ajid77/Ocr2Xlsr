[Setup]
AppId={{8F4E9A21-7C52-4B8D-9E10-KPT2026RESIT}
AppName=Sistem Automasi Resit Kerajaan (Ocr2Xlsr)
AppVersion=1.03
AppVerName=Sistem Automasi Resit Kerajaan (Ocr2Xlsr) v1.03 (Lite)
AppPublisher=Unit Kutipan Balik, Seksyen Kewangan dan Penguatkuasaan, Bahagian Biasiswa, KPT
DefaultDirName=C:\Ocr2Xlsr
DisableDirPage=no
DefaultGroupName=Sistem Resit Kerajaan (KPT)
OutputDir=InstallerOutput
OutputBaseFilename=Setup_Sistem_Resit_Kerajaan_v1.03_Lite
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
; 1. Fail Aplikasi Utama Versi Ringan (~35-45 MB)
Source: "dist\Sistem_Resit_Kerajaan.exe"; DestDir: "{app}"; Flags: ignoreversion

; 2. Fail Masterlist & Sampel PDF (Dilindungi daripada ditimpa/dipadam)
Source: "SampleFiles\RESIT MASTERLIST 2026.xlsx"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall; Tasks: copysamples
Source: "SampleFiles\sharp_20261126_085601.pdf"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall; Tasks: copysamples
Source: "SampleFiles\sharp_20261126_085635.pdf"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall; Tasks: copysamples
Source: "SampleFiles\sharp_20261126_085717.pdf"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall; Tasks: copysamples
Source: "SampleFiles\sharp_20261126_085816.pdf"; DestDir: "{app}"; Flags: onlyifdoesntexist uninsneveruninstall; Tasks: copysamples

[Icons]
Name: "{group}\Sistem Resit Kerajaan v1.03"; Filename: "{app}\Sistem_Resit_Kerajaan.exe"
Name: "{autodesktop}\Sistem Resit Kerajaan"; Filename: "{app}\Sistem_Resit_Kerajaan.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\Sistem_Resit_Kerajaan.exe"; Description: "Lancarkan Sistem Resit Kerajaan v1.03 sekarang"; Flags: nowait postinstall skipifsilent

[Code]
var
  DownloadPage: TDownloadWizardPage;

function TesseractBelumDipasang(): Boolean;
begin
  Result := not FileExists(ExpandConstant('{commonpf64}\Tesseract-OCR\tesseract.exe')) and
            not FileExists(ExpandConstant('{commonpf32}\Tesseract-OCR\tesseract.exe'));
end;

function OnDownloadProgress(const Url, FileName: String; const Progress, ProgressMax: Int64): Boolean;
begin
  if Progress = ProgressMax then
    Log(Format('Berjaya dimuat turun: %s', [FileName]));
  Result := True;
end;

procedure InitializeWizard;
begin
  DownloadPage := CreateDownloadPage(
    'Memuat Turun Komponen OCR',
    'Sila tunggu sementara sistem menyediakan enjin Tesseract OCR (diperlukan sekali sahaja)...',
    @OnDownloadProgress
  );
end;

function NextButtonClick(CurPageID: Integer): Boolean;
var
  ResultCode: Integer;
  TesseractSetupPath: String;
begin
  if CurPageID = wpReady then
  begin
    if TesseractBelumDipasang() then
    begin
      DownloadPage.Clear;
      DownloadPage.Add(
        'https://github.com/UB-Mannheim/tesseract/releases/download/v5.4.0.20240606/tesseract-ocr-w64-setup-5.4.0.20240606.exe',
        'tesseract_setup.exe',
        ''
      );
      DownloadPage.Show;
      try
        try
          DownloadPage.Download;
          TesseractSetupPath := ExpandConstant('{tmp}\tesseract_setup.exe');
          // Pasang Tesseract OCR secara senyap (/S) ke lokasi lalai
          if not Exec(TesseractSetupPath, '/S', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
          begin
            MsgBox('Pemasangan automatik Tesseract OCR gagal (Kod: ' + IntToStr(ResultCode) + '). Anda boleh memasangnya secara manual nanti.', mbError, MB_OK);
          end;
          Result := True;
        except
          if DownloadPage.AbortedByUser then
            Log('Muat turun dibatalkan oleh pengguna.')
          else
            SuppressibleMsgBox(AddPeriod(GetExceptionMessage), mbCriticalError, MB_OK, IDOK);
          Result := False;
        end;
      finally
        DownloadPage.Hide;
      end;
    end
    else
      Result := True;
  end
  else
    Result := True;
end;