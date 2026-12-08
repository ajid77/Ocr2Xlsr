#define MyAppName "Sistem Automasi Resit Kerajaan (ENJIN 3.0)"
#define MyAppVersion "3.0.0"
#define MyAppPublisher "Unit Kutipan Balik, Bahagian Biasiswa, KPT"
#define MyAppExeName "ResitMasterlist_v3.0.0.exe"
#define MyAppPyScript "resit_gui_app_v3_0_0.py"
#define MyAppId "{{8E2E4C9A-5B3F-4D7E-9A12-3F4E5D6C7B8A}"

[Setup]
AppId={#MyAppId}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName=C:\Ocr2Xlsr
DefaultGroupName=Sistem Automasi Resit Kerajaan
DisableProgramGroupPage=yes
OutputDir=.\installer_output
OutputBaseFilename=Ocr2Xlsr_Setup_v3.0.0_UltraLight
Compression=lzma2/ultra64
SolidCompression=yes
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
WizardStyle=modern
WizardSizePercent=115,115
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
CloseApplications=yes
UninstallDisplayName={#MyAppName} v{#MyAppVersion}
UninstallDisplayIcon={app}\{#MyAppExeName}

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Dirs]
Name: "{app}"; Permissions: users-modify
Name: "C:\Ocr2Xlsr"; Permissions: users-modify

[InstallDelete]
; Bersihkan binari & skrip versi terdahulu sahaja (Fail Excel & PDF pengguna TIDAK disentuh)
Type: files; Name: "{app}\ResitMasterlist_v2.*.exe"
Type: files; Name: "{app}\resit_gui_app_v2_*.py"
Type: files; Name: "{app}\Sistem_Resit_Kerajaan.spec"

[Files]
; Pelancar EXE Ultra-Light + Skrip Utama ENJIN 3.0 (Wajib ada bersama untuk Pilihan B)
Source: "{#MyAppExeName}"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#MyAppPyScript}"; DestDir: "{app}"; Flags: ignoreversion
Source: "BlueBearRunning.gif"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist
Source: "README.md"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist

[Icons]
Name: "{group}\{#MyAppName} v{#MyAppVersion}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"
Name: "{autodesktop}\{#MyAppName} v{#MyAppVersion}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Jalankan {#MyAppName} v{#MyAppVersion} sekarang"; WorkingDir: "{app}"; Flags: nowait postinstall skipifsilent

[Code]
var
  DepPage: TWizardPage;
  StatusMemo: TNewMemo;
  ChkInstallPipDeps: TNewCheckBox;
  ChkInstallTesseract: TNewCheckBox;
  ChkInstallPython: TNewCheckBox;
  BtnInstallNow: TNewButton;
  BtnRecheck: TNewButton;

  PythonExePath: String;
  TesseractExePath: String;
  HasPython: Boolean;
  HasTkinter: Boolean;
  HasPyMuPDF: Boolean;
  HasPytesseract: Boolean;
  HasPillow: Boolean;
  HasOpenpyxl: Boolean;
  HasTesseract: Boolean;
  MissingPipPackages: String;

{ -------------------------------------------------------------------
  1. NYAHPASANG VERSI TERDAHULU SECARA AUTOMATIK
  ------------------------------------------------------------------- }
function GetUninstallString(): String;
var
  sUnInstPath: String;
  sUnInstallString: String;
begin
  sUnInstPath := 'Software\Microsoft\Windows\CurrentVersion\Uninstall\{8E2E4C9A-5B3F-4D7E-9A12-3F4E5D6C7B8A}_is1';
  sUnInstallString := '';
  if not RegQueryStringValue(HKCU, sUnInstPath, 'UninstallString', sUnInstallString) then
    RegQueryStringValue(HKLM, sUnInstPath, 'UninstallString', sUnInstallString);
  Result := sUnInstallString;
end;

function RemoveQuotesCustom(const S: String): String;
begin
  Result := RemoveQuotes(S);
end;

function UninstallPreviousVersion(): Boolean;
var
  sUnInstallString: String;
  iResultCode: Integer;
begin
  Result := True;
  sUnInstallString := GetUninstallString();
  if sUnInstallString <> '' then
  begin
    if MsgBox(
      'Versi terdahulu Sistem Automasi Resit Kerajaan dikesan pada PC ini.' + #13#10 + #13#10 +
      'Adakah anda mahu menyahpasang (uninstall) versi lama terlebih dahulu sebelum memasang ENJIN 3.0?' + #13#10 +
      '(Fail RESIT MASTERLIST Excel dan PDF anda tidak akan dipadam).',
      mbConfirmation, MB_YESNO) = IDYES then
    begin
      sUnInstallString := RemoveQuotesCustom(sUnInstallString);
      if not Exec(sUnInstallString, '/SILENT /NORESTART /SUPPRESSMSGBOXES', '', SW_HIDE, ewWaitUntilTerminated, iResultCode) then
      begin
        MsgBox('Gagal menjalankan uninstaller versi lama secara automatik (Kod: ' + IntToStr(iResultCode) + '). Pemasangan akan diteruskan dengan menimpa fail lama.', mbInformation, MB_OK);
      end;
    end;
  end;
end;

{ -------------------------------------------------------------------
  2. PENGESANAN PYTHON, PAKEJ PIP & TESSERACT-OCR PADA PC
  ------------------------------------------------------------------- }
function FindPythonExecutable(): String;
var
  ResultCode: Integer;
  TempOutFile, LineVal, LocalAppData: String;
  Lines: TArrayOfString;
begin
  Result := '';
  TempOutFile := ExpandConstant('{tmp}\py_loc.txt');

  { Cuba kesan python.exe melalui arahan where }
  if Exec(ExpandConstant('{cmd}'), '/C where python > "' + TempOutFile + '" 2>nul', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
  begin
    if (ResultCode = 0) and LoadStringsFromFile(TempOutFile, Lines) then
    begin
      if GetArrayLength(Lines) > 0 then
      begin
        LineVal := Trim(Lines[0]);
        if (LineVal <> '') and (Pos('WindowsApps', LineVal) = 0) and FileExists(LineVal) then
        begin
          Result := LineVal;
          Exit;
        end;
      end;
    end;
  end;

  { Semak lokasi pemasangan lazim Python di Windows }
  LocalAppData := ExpandConstant('{localappdata}');
  if FileExists(LocalAppData + '\Programs\Python\Python313\python.exe') then Result := LocalAppData + '\Programs\Python\Python313\python.exe'
  else if FileExists(LocalAppData + '\Programs\Python\Python312\python.exe') then Result := LocalAppData + '\Programs\Python\Python312\python.exe'
  else if FileExists(LocalAppData + '\Programs\Python\Python311\python.exe') then Result := LocalAppData + '\Programs\Python\Python311\python.exe'
  else if FileExists(LocalAppData + '\Programs\Python\Python310\python.exe') then Result := LocalAppData + '\Programs\Python\Python310\python.exe'
  else if FileExists('C:\Python313\python.exe') then Result := 'C:\Python313\python.exe'
  else if FileExists('C:\Python312\python.exe') then Result := 'C:\Python312\python.exe'
  else if FileExists('C:\Python311\python.exe') then Result := 'C:\Python311\python.exe';
end;

function CheckPythonModule(const PyExe, ModImportExpr: String): Boolean;
var
  ResultCode: Integer;
begin
  Result := False;
  if PyExe = '' then Exit;
  if Exec(PyExe, '-c "' + ModImportExpr + '"', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
    Result := (ResultCode = 0);
end;

function FindTesseractExecutable(): String;
var
  ResultCode: Integer;
  TempOutFile, LineVal, LocalAppData: String;
  Lines: TArrayOfString;
begin
  Result := '';
  LocalAppData := ExpandConstant('{localappdata}');

  if FileExists('C:\Program Files\Tesseract-OCR\tesseract.exe') then
    Result := 'C:\Program Files\Tesseract-OCR\tesseract.exe'
  else if FileExists('C:\Program Files (x86)\Tesseract-OCR\tesseract.exe') then
    Result := 'C:\Program Files (x86)\Tesseract-OCR\tesseract.exe'
  else if FileExists(LocalAppData + '\Programs\Tesseract-OCR\tesseract.exe') then
    Result := LocalAppData + '\Programs\Tesseract-OCR\tesseract.exe'
  else if FileExists(LocalAppData + '\Tesseract-OCR\tesseract.exe') then
    Result := LocalAppData + '\Tesseract-OCR\tesseract.exe'
  else
  begin
    TempOutFile := ExpandConstant('{tmp}\tess_loc.txt');
    if Exec(ExpandConstant('{cmd}'), '/C where tesseract > "' + TempOutFile + '" 2>nul', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
    begin
      if (ResultCode = 0) and LoadStringsFromFile(TempOutFile, Lines) then
      begin
        if GetArrayLength(Lines) > 0 then
        begin
          LineVal := Trim(Lines[0]);
          if FileExists(LineVal) then Result := LineVal;
        end;
      end;
    end;
  end;
end;

function StatusTag(const IsOk: Boolean): String;
begin
  if IsOk then
    Result := '[OK - TERPASANG]'
  else
    Result := '[TIADA - PERLU DIPASANG]';
end;

procedure ScanAllDependencies();
var
  Report: String;
  AllPipOk: Boolean;
begin
  PythonExePath := FindPythonExecutable();
  HasPython := (PythonExePath <> '');

  if HasPython then
  begin
    HasTkinter := CheckPythonModule(PythonExePath, 'import tkinter');
    HasPyMuPDF := CheckPythonModule(PythonExePath, 'import pymupdf') or CheckPythonModule(PythonExePath, 'import fitz');
    HasPytesseract := CheckPythonModule(PythonExePath, 'import pytesseract');
    HasPillow := CheckPythonModule(PythonExePath, 'import PIL');
    HasOpenpyxl := CheckPythonModule(PythonExePath, 'import openpyxl');
  end
  else
  begin
    HasTkinter := False;
    HasPyMuPDF := False;
    HasPytesseract := False;
    HasPillow := False;
    HasOpenpyxl := False;
  end;

  MissingPipPackages := '';
  if not HasPyMuPDF then MissingPipPackages := MissingPipPackages + ' pymupdf';
  if not HasPytesseract then MissingPipPackages := MissingPipPackages + ' pytesseract';
  if not HasPillow then MissingPipPackages := MissingPipPackages + ' pillow';
  if not HasOpenpyxl then MissingPipPackages := MissingPipPackages + ' openpyxl';
  MissingPipPackages := Trim(MissingPipPackages);
  AllPipOk := (MissingPipPackages = '') and HasPython;

  TesseractExePath := FindTesseractExecutable();
  HasTesseract := (TesseractExePath <> '');

  Report :=
    'HASIL SEMAKAN DEPENDENCIES PC INI (MOD PELANCAR ULTRA-LIGHT):' + #13#10 +
    '=================================================================' + #13#10 +
    '1. Python 3 Runtime   : ' + StatusTag(HasPython) + #13#10;
  if HasPython then
    Report := Report + '   -> Lokasi: ' + PythonExePath + #13#10;

  Report := Report +
    '   - Modul GUI tkinter: ' + StatusTag(HasTkinter) + #13#10 +
    '2. Pustaka Python (pip):' + #13#10 +
    '   - PyMuPDF (fitz)   : ' + StatusTag(HasPyMuPDF) + #13#10 +
    '   - pytesseract      : ' + StatusTag(HasPytesseract) + #13#10 +
    '   - Pillow (PIL)     : ' + StatusTag(HasPillow) + #13#10 +
    '   - openpyxl         : ' + StatusTag(HasOpenpyxl) + #13#10 +
    '3. Enjin Tesseract-OCR: ' + StatusTag(HasTesseract) + #13#10;
  if HasTesseract then
    Report := Report + '   -> Lokasi: ' + TesseractExePath + #13#10;

  Report := Report + '=================================================================' + #13#10;
  if HasPython and AllPipOk and HasTesseract then
    Report := Report + 'STATUS KESELURUHAN: LENGKAP! Semua dependencies telah tersedia di PC ini. Klik [Next] untuk meneruskan pemasangan.'
  else
    Report := Report + 'STATUS KESELURUHAN: ADA KOMPONEN YANG BELUM LENGKAP.' + #13#10 +
              'Tandakan pilihan di bawah dan klik [Pasang Dependencies Terpilih Sekarang], atau pasang semasa klik [Next].';

  if Assigned(StatusMemo) then
    StatusMemo.Text := Report;

  if Assigned(ChkInstallPython) then
  begin
    ChkInstallPython.Enabled := not HasPython;
    ChkInstallPython.Checked := not HasPython;
  end;

  if Assigned(ChkInstallPipDeps) then
  begin
    ChkInstallPipDeps.Enabled := HasPython and (MissingPipPackages <> '');
    ChkInstallPipDeps.Checked := HasPython and (MissingPipPackages <> '');
    if MissingPipPackages <> '' then
      ChkInstallPipDeps.Caption := 'Pasang pakej Python yang tiada melalui pip (' + MissingPipPackages + ')'
    else
      ChkInstallPipDeps.Caption := 'Semua pakej Python (pymupdf, pytesseract, pillow, openpyxl) sudah lengkap';
  end;

  if Assigned(ChkInstallTesseract) then
  begin
    ChkInstallTesseract.Enabled := not HasTesseract;
    ChkInstallTesseract.Checked := not HasTesseract;
  end;

  if Assigned(BtnInstallNow) then
    BtnInstallNow.Enabled := (not HasPython) or (MissingPipPackages <> '') or (not HasTesseract);
end;

{ -------------------------------------------------------------------
  3. PEMASANGAN DEPENDENCIES YANG TIADA (PIP / WINGET / WEB FALLBACK)
  ------------------------------------------------------------------- }
procedure RunMissingDependencyInstallers();
var
  ResultCode, ErrCode: Integer;
begin
  { A. Pasang Python 3 jika tiada }
  if (not HasPython) and Assigned(ChkInstallPython) and ChkInstallPython.Checked then
  begin
    if Exec(ExpandConstant('{cmd}'), '/C winget --version >nul 2>&1', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) and (ResultCode = 0) then
    begin
      Exec(ExpandConstant('{cmd}'), '/C echo Memasang Python 3.12 melalui Winget... && winget install -e --id Python.Python.3.12 --accept-package-agreements --accept-source-agreements && pause', '', SW_SHOWNORMAL, ewWaitUntilTerminated, ResultCode);
    end
    else
    begin
      MsgBox('Winget tidak dijumpai. Halaman muat turun rasmi Python akan dibuka. Sila pasang Python 3 (tandakan "Add Python to PATH"), kemudian klik [Semak Semula Status].', mbInformation, MB_OK);
      ShellExec('open', 'https://www.python.org/downloads/', '', '', SW_SHOWNORMAL, ewNoWait, ErrCode);
    end;
    ScanAllDependencies();
  end;

  { B. Pasang Pakej Python melalui pip jika ada yang tiada }
  if HasPython and (MissingPipPackages <> '') and Assigned(ChkInstallPipDeps) and ChkInstallPipDeps.Checked then
  begin
    Exec(
      ExpandConstant('{cmd}'),
      '/C echo Memasang pakej Python yang diperlukan: ' + MissingPipPackages + '... && "' + PythonExePath + '" -m pip install --upgrade ' + MissingPipPackages + ' && echo. && echo Selesai! Sila tutup atau tekan sebarang kekunci. && pause',
      '',
      SW_SHOWNORMAL,
      ewWaitUntilTerminated,
      ResultCode
    );
  end;

  { C. Pasang Tesseract-OCR jika tiada }
  if (not HasTesseract) and Assigned(ChkInstallTesseract) and ChkInstallTesseract.Checked then
  begin
    if FileExists(ExpandConstant('{src}\tesseract-ocr-setup.exe')) then
    begin
      Exec(ExpandConstant('{src}\tesseract-ocr-setup.exe'), '', '', SW_SHOWNORMAL, ewWaitUntilTerminated, ResultCode);
    end
    else if Exec(ExpandConstant('{cmd}'), '/C winget --version >nul 2>&1', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) and (ResultCode = 0) then
    begin
      Exec(ExpandConstant('{cmd}'), '/C echo Memasang Tesseract-OCR (UB-Mannheim) melalui Winget... && winget install -e --id UB-Mannheim.TesseractOCR --accept-package-agreements --accept-source-agreements && pause', '', SW_SHOWNORMAL, ewWaitUntilTerminated, ResultCode);
    end
    else
    begin
      MsgBox('Pemasang Tesseract-OCR tidak dijumpai secara tempatan/Winget. Halaman muat turun rasmi UB-Mannheim Tesseract-OCR akan dibuka.', mbInformation, MB_OK);
      ShellExec('open', 'https://github.com/UB-Mannheim/tesseract/wiki', '', '', SW_SHOWNORMAL, ewNoWait, ErrCode);
    end;
  end;

  ScanAllDependencies();
end;

procedure OnBtnInstallNowClick(Sender: TObject);
begin
  RunMissingDependencyInstallers();
end;

procedure OnBtnRecheckClick(Sender: TObject);
begin
  ScanAllDependencies();
end;

{ -------------------------------------------------------------------
  4. HOOK WIZARD INNO SETUP
  ------------------------------------------------------------------- }
function InitializeSetup(): Boolean;
begin
  Result := UninstallPreviousVersion();
end;

procedure InitializeWizard();
begin
  DepPage := CreateCustomPage(
    wpSelectDir,
    'Semakan Keperluan Sistem & Dependencies (ENJIN 3.0)',
    'Memastikan Python 3, pustaka Python, dan Tesseract-OCR tersedia untuk Pelancar Ultra-Light.'
  );

  StatusMemo := TNewMemo.Create(WizardForm);
  StatusMemo.Parent := DepPage.Surface;
  StatusMemo.Left := 0;
  StatusMemo.Top := 0;
  StatusMemo.Width := DepPage.SurfaceWidth;
  StatusMemo.Height := ScaleY(162);
  StatusMemo.ReadOnly := True;
  StatusMemo.ScrollBars := ssVertical;
  StatusMemo.Font.Name := 'Consolas';
  StatusMemo.Font.Size := 8;

  ChkInstallPython := TNewCheckBox.Create(WizardForm);
  ChkInstallPython.Parent := DepPage.Surface;
  ChkInstallPython.Left := 0;
  ChkInstallPython.Top := StatusMemo.Top + StatusMemo.Height + ScaleY(8);
  ChkInstallPython.Width := DepPage.SurfaceWidth;
  ChkInstallPython.Caption := 'Pasang Python 3 terlebih dahulu (melalui Winget / muat turun rasmi)';

  ChkInstallPipDeps := TNewCheckBox.Create(WizardForm);
  ChkInstallPipDeps.Parent := DepPage.Surface;
  ChkInstallPipDeps.Left := 0;
  ChkInstallPipDeps.Top := ChkInstallPython.Top + ScaleY(22);
  ChkInstallPipDeps.Width := DepPage.SurfaceWidth;
  ChkInstallPipDeps.Caption := 'Pasang pakej Python yang tiada melalui pip';

  ChkInstallTesseract := TNewCheckBox.Create(WizardForm);
  ChkInstallTesseract.Parent := DepPage.Surface;
  ChkInstallTesseract.Left := 0;
  ChkInstallTesseract.Top := ChkInstallPipDeps.Top + ScaleY(22);
  ChkInstallTesseract.Width := DepPage.SurfaceWidth;
  ChkInstallTesseract.Caption := 'Pasang Tesseract-OCR terlebih dahulu (fail tempatan / Winget / UB-Mannheim)';

  BtnInstallNow := TNewButton.Create(WizardForm);
  BtnInstallNow.Parent := DepPage.Surface;
  BtnInstallNow.Left := 0;
  BtnInstallNow.Top := ChkInstallTesseract.Top + ScaleY(28);
  BtnInstallNow.Width := ScaleX(245);
  BtnInstallNow.Height := ScaleY(26);
  BtnInstallNow.Caption := 'Pasang Dependencies Terpilih Sekarang';
  BtnInstallNow.OnClick := @OnBtnInstallNowClick;

  BtnRecheck := TNewButton.Create(WizardForm);
  BtnRecheck.Parent := DepPage.Surface;
  BtnRecheck.Left := BtnInstallNow.Left + BtnInstallNow.Width + ScaleX(10);
  BtnRecheck.Top := BtnInstallNow.Top;
  BtnRecheck.Width := ScaleX(150);
  BtnRecheck.Height := ScaleY(26);
  BtnRecheck.Caption := 'Semak Semula Status';
  BtnRecheck.OnClick := @OnBtnRecheckClick;

  ScanAllDependencies();
end;

procedure CurPageChanged(CurPageID: Integer);
begin
  if CurPageID = DepPage.ID then
    ScanAllDependencies();
end;

function NextButtonClick(CurPageID: Integer): Boolean;
begin
  Result := True;
  if CurPageID = DepPage.ID then
  begin
    { Jika pengguna tandakan kotak pemasangan dan terus tekan Next, jalankan pemasangan dahulu }
    if (ChkInstallPython.Enabled and ChkInstallPython.Checked) or
       (ChkInstallPipDeps.Enabled and ChkInstallPipDeps.Checked) or
       (ChkInstallTesseract.Enabled and ChkInstallTesseract.Checked) then
    begin
      RunMissingDependencyInstallers();
    end;

    { Jika masih ada yang belum lengkap, beri pilihan sama ada mahu pasang dahulu atau teruskan juga }
    if (not HasPython) or (MissingPipPackages <> '') or (not HasTesseract) then
    begin
      if MsgBox(
        'Masih terdapat dependencies yang belum dikesan pada PC ini.' + #13#10 + #13#10 +
        '• Klik [Yes] untuk kembali ke menu semakan dan pasang dependencies terlebih dahulu (Disyorkan).' + #13#10 +
        '• Klik [No] untuk meneruskan pemasangan fail aplikasi sahaja.',
        mbConfirmation, MB_YESNO) = IDYES then
      begin
        Result := False;
      end;
    end;
  end;
end;