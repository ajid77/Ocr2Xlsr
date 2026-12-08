@echo off
setlocal
title Bina Pelancar EXE Ultra-Light Dinamik - ENJIN 3.0 (v3.0.0)
cd /d "%~dp0"

echo ========================================================
echo   MEMBINA PELANCAR EXE ULTRA-LIGHT DINAMIK (ENJIN 3.0)
echo   (Serasi Di Mana-Mana PC Windows Yang Ada Python 3)
echo   Folder Kerja: %CD%
echo ========================================================
echo.

if not exist "resit_gui_app_v3_0_0.py" (
    echo [RALAT] Fail resit_gui_app_v3_0_0.py tidak dijumpai dalam folder ini!
    echo Sila pastikan resit_gui_app_v3_0_0.py berada di %CD%.
    pause
    exit /b 1
)

set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" (
    set "CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
)
if not exist "%CSC%" (
    echo [RALAT] Pengkompil C# Windows ^(csc.exe^) tidak dijumpai pada sistem ini.
    pause
    exit /b 1
)

echo [PROSES] Menjana kod sumber pelancar dinamik C#...

(
echo using System;
echo using System.Collections.Generic;
echo using System.Diagnostics;
echo using System.IO;
echo using System.Reflection;
echo using System.Windows.Forms;
echo.
echo [assembly: AssemblyTitle^("Sistem Automasi Resit Kerajaan - ENJIN 3.0"^)]
echo [assembly: AssemblyProduct^("Ocr2Xlsr ENJIN 3.0"^)]
echo [assembly: AssemblyCompany^("Unit Kutipan Balik, Bahagian Biasiswa, KPT"^)]
echo [assembly: AssemblyVersion^("3.0.0.0"^)]
echo [assembly: AssemblyFileVersion^("3.0.0.0"^)]
echo.
echo static class Program
echo {
echo     static bool IsUsablePython^(string exePath^)
echo     {
echo         if ^(string.IsNullOrEmpty^(exePath^) ^|^| !File.Exists^(exePath^)^)
echo             return false;
echo         // Elakkan stub kosong WindowsApps Microsoft Store yang tidak terpasang
echo         if ^(exePath.IndexOf^("WindowsApps", StringComparison.OrdinalIgnoreCase^) ^>= 0^)
echo         {
echo             try {
echo                 FileInfo fi = new FileInfo^(exePath^);
echo                 if ^(fi.Length == 0^) return false;
echo             } catch { return false; }
echo         }
echo         return true;
echo     }
echo.
echo     static string FindPythonRuntime^(^)
echo     {
echo         // 1. Semak dalam PATH sistem dan pengguna
echo         string pathEnv = Environment.GetEnvironmentVariable^("PATH"^) ?? "";
echo         string[] dirs = pathEnv.Split^(new char[] { ';' }, StringSplitOptions.RemoveEmptyEntries^);
echo         string[] exeNames = new string[] { "pythonw.exe", "python.exe" };
echo.
echo         foreach ^(string exe in exeNames^)
echo         {
echo             foreach ^(string d in dirs^)
echo             {
echo                 try {
echo                     string cleanDir = d.Trim^().Trim^('"'^);
echo                     if ^(cleanDir.IndexOf^("WindowsApps", StringComparison.OrdinalIgnoreCase^) ^>= 0^)
echo                         continue;
echo                     string candidate = Path.Combine^(cleanDir, exe^);
echo                     if ^(IsUsablePython^(candidate^)^)
echo                         return candidate;
echo                 } catch { }
echo             }
echo         }
echo.
echo         // 2. Semak lokasi pemasangan standard pengguna & sistem ^(Python 3.14 -> 3.8^)
echo         string localApp = Environment.GetFolderPath^(Environment.SpecialFolder.LocalApplicationData^);
echo         string progFiles = Environment.GetFolderPath^(Environment.SpecialFolder.ProgramFiles^);
echo         string progFiles86 = Environment.GetFolderPath^(Environment.SpecialFolder.ProgramFilesX86^);
echo         string[] versions = new string[] { "314", "313", "312", "311", "310", "39", "38" };
echo.
echo         List^<string^> roots = new List^<string^>^(^);
echo         if ^(!string.IsNullOrEmpty^(localApp^)^) roots.Add^(Path.Combine^(localApp, @"Programs\Python"^)^);
echo         if ^(!string.IsNullOrEmpty^(progFiles^)^) roots.Add^(progFiles^);
echo         if ^(!string.IsNullOrEmpty^(progFiles86^)^) roots.Add^(progFiles86^);
echo         roots.Add^(@"C:\"^);
echo.
echo         foreach ^(string ver in versions^)
echo         {
echo             foreach ^(string r in roots^)
echo             {
echo                 foreach ^(string exe in exeNames^)
echo                 {
echo                     try {
echo                         string cand = Path.Combine^(Path.Combine^(r, "Python" + ver^), exe^);
echo                         if ^(IsUsablePython^(cand^)^)
echo                             return cand;
echo                     } catch { }
echo                 }
echo             }
echo         }
echo.
echo         // 3. Fallback ke Windows Python Launcher ^(pyw.exe / py.exe^)
echo         string winDir = Environment.GetFolderPath^(Environment.SpecialFolder.Windows^);
echo         string pyw = Path.Combine^(winDir, "pyw.exe"^);
echo         if ^(File.Exists^(pyw^)^) return pyw;
echo         string py = Path.Combine^(winDir, "py.exe"^);
echo         if ^(File.Exists^(py^)^) return py;
echo.
echo         return "";
echo     }
echo.
echo     [STAThread]
echo     static void Main^(^)
echo     {
echo         string baseDir = AppDomain.CurrentDomain.BaseDirectory;
echo         string scriptPath = Path.Combine^(baseDir, "resit_gui_app_v3_0_0.py"^);
echo.
echo         if ^(!File.Exists^(scriptPath^)^)
echo         {
echo             MessageBox.Show^(
echo                 "Fail skrip utama 'resit_gui_app_v3_0_0.py' tidak dijumpai di:\n" + scriptPath +
echo                 "\n\nSila pastikan fail .py berada di dalam folder yang sama dengan pelancar EXE ini.",
echo                 "Ralat Pelancar ENJIN 3.0",
echo                 MessageBoxButtons.OK,
echo                 MessageBoxIcon.Error^);
echo             return;
echo         }
echo.
echo         string pyExe = FindPythonRuntime^(^);
echo         if ^(string.IsNullOrEmpty^(pyExe^)^)
echo         {
echo             MessageBox.Show^(
echo                 "Python 3 tidak dijumpai pada PC ini.\n\n" +
echo                 "Sila pasang Python 3 terlebih dahulu ^(atau jalankan semula Ocr2Xlsr_Setup_v3.0.0_UltraLight.exe untuk memasang dependencies^).",
echo                 "Python 3 Diperlukan - ENJIN 3.0",
echo                 MessageBoxButtons.OK,
echo                 MessageBoxIcon.Warning^);
echo             return;
echo         }
echo.
echo         try
echo         {
echo             ProcessStartInfo psi = new ProcessStartInfo^(^);
echo             psi.FileName = pyExe;
echo             psi.Arguments = "\"" + scriptPath + "\"";
echo             psi.WorkingDirectory = baseDir;
echo             psi.UseShellExecute = false;
echo             psi.CreateNoWindow = true;
echo             Process.Start^(psi^);
echo         }
echo         catch ^(Exception ex^)
echo         {
echo             MessageBox.Show^(
echo                 "Gagal melancarkan ENJIN 3.0 menggunakan:\n" + pyExe + "\n\nButiran Ralat:\n" + ex.Message,
echo                 "Ralat Pelancaran ENJIN 3.0",
echo                 MessageBoxButtons.OK,
echo                 MessageBoxIcon.Error^);
echo         }
echo     }
echo }
) > "_launcher_v3_dynamic.cs"

echo [PROSES] Mengkompilasi ResitMasterlist_v3.0.0.exe...
"%CSC%" /nologo /optimize+ /target:winexe /out:"ResitMasterlist_v3.0.0.exe" /r:System.Windows.Forms.dll "_launcher_v3_dynamic.cs"
set "BUILD_ERR=%ERRORLEVEL%"
del /q "_launcher_v3_dynamic.cs" >nul 2>&1

if not "%BUILD_ERR%"=="0" (
    echo.
    echo [RALAT] Kompilasi pelancar gagal ^(Kod: %BUILD_ERR%^).
    pause
    exit /b %BUILD_ERR%
)

echo.
echo ========================================================
echo   BERJAYA! Pelancar EXE Ultra-Light Dinamik sedia di:
echo   %CD%\ResitMasterlist_v3.0.0.exe
for %%A in ("%CD%\ResitMasterlist_v3.0.0.exe") do echo   Saiz Fail: %%~zA bait
echo ========================================================
pause