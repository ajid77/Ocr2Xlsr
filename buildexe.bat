@echo off
title Bina EXE - Sistem Automasi Resit Kerajaan v3.0.0 (ENJIN 3.0)
cd /d "%~dp0"

echo ========================================================
echo   MEMBINA FAIL EXE UNTUK VERSI 3.0.0 (ENJIN 3.0)
echo   Folder Kerja: %CD%
echo ========================================================
echo.

if not exist "resit_gui_app_v3_0_0.py" (
    echo [RALAT] Fail resit_gui_app_v3_0_0.py tidak dijumpai dalam folder ini!
    echo Sila pastikan resit_gui_app_v3_0_0.py berada di %CD%.
    pause
    exit /b 1
)

python -m PyInstaller --version >nul 2>&1
if errorlevel 1 (
    echo [INFO] PyInstaller belum dipasang. Memasang PyInstaller...
    python -m pip install pyinstaller
    if errorlevel 1 (
        echo [RALAT] Gagal memasang PyInstaller. Sila periksa sambungan internet atau Python.
        pause
        exit /b 1
    )
)

set "TESS_FLAG="
if exist "C:\Program Files\Tesseract-OCR\tesseract.exe" (
    set "TESS_FLAG=--add-data "C:\Program Files\Tesseract-OCR;Tesseract-OCR""
    echo [INFO] Tesseract OCR dikesan di C:\Program Files\Tesseract-OCR
) else (
    echo [PERHATIAN] Tesseract-OCR tidak dijumpai di lokasi lalai. EXE tetap dibina dan anda boleh pilih tesseract.exe melalui butang Tetapan OCR.
)

set "GIF_FLAG="
if exist "%CD%\BlueBearRunning.gif" (
    set "GIF_FLAG=--add-data "%CD%\BlueBearRunning.gif;.""
    echo [INFO] Animasi GIF BlueBearRunning.gif dikesan dan akan disertakan.
)

echo.
echo [PROSES] Menjana ResitMasterlist_v3.0.0.exe...
python -m PyInstaller --noconfirm --onefile --windowed --name "ResitMasterlist_v3.0.0" %TESS_FLAG% %GIF_FLAG% "resit_gui_app_v3_0_0.py"

if errorlevel 1 (
    echo.
    echo [RALAT] Proses binaan PyInstaller gagal. Sila semak mesej ralat di atas.
    pause
    exit /b 1
)

if exist "dist\ResitMasterlist_v3.0.0.exe" (
    copy /y "dist\ResitMasterlist_v3.0.0.exe" "%CD%\ResitMasterlist_v3.0.0.exe" >nul
)

echo.
echo ========================================================
echo   BERJAYA! Fail EXE telah sedia di:
echo   %CD%\ResitMasterlist_v3.0.0.exe
echo ========================================================
pause