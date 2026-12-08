@echo off
title Bina Pelancar EXE Ultra-Ringan - ENJIN 3.0
cd /d "%~dp0"

set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" (
    echo [RALAT] Pengkompil C# Windows tidak dijumpai di %CSC%.
    pause
    exit /b 1
)

for /f "delims=" %%P in ('python -c "import sys, os; p=os.path.join(os.path.dirname(sys.executable), 'pythonw.exe'); print(p if os.path.exists(p) else sys.executable)"') do set "PYW_PATH=%%P"

echo [INFO] Menggunakan Python PC: %PYW_PATH%

(
echo using System;
echo using System.Diagnostics;
echo using System.IO;
echo using System.Windows.Forms;
echo class Program {
echo     [STAThread]
echo     static void Main^(^) {
echo         string dir = AppDomain.CurrentDomain.BaseDirectory;
echo         string script = Path.Combine^(dir, "resit_gui_app_v3_0_0.py"^);
echo         if ^(!File.Exists^(script^)^) {
echo             MessageBox.Show^("Fail resit_gui_app_v3_0_0.py tidak dijumpai di:\n" + script, "Ralat Pelancar ENJIN 3.0", MessageBoxButtons.OK, MessageBoxIcon.Error^);
echo             return;
echo         }
echo         ProcessStartInfo psi = new ProcessStartInfo^(^);
echo         psi.FileName = @"%PYW_PATH%";
echo         psi.Arguments = "\"" + script + "\"";
echo         psi.WorkingDirectory = dir;
echo         psi.UseShellExecute = false;
echo         psi.CreateNoWindow = true;
echo         Process.Start^(psi^);
echo     }
echo }
) > "_launcher_v3.cs"

"%CSC%" /nologo /target:winexe /out:"ResitMasterlist_v3.0.0.exe" /r:System.Windows.Forms.dll "_launcher_v3.cs"
del /q "_launcher_v3.cs"

echo.
echo ========================================================
echo   BERJAYA! Pelancar EXE Ultra-Ringan sedia digunakan:
echo   %CD%\ResitMasterlist_v3.0.0.exe
for %%A in ("%CD%\ResitMasterlist_v3.0.0.exe") do echo   Saiz Fail: %%~zA bait
echo ========================================================
pause