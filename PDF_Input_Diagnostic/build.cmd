@echo off
setlocal
cd /d "%~dp0"
if not exist dist mkdir dist
set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" exit /b 2
"%CSC%" /nologo /target:winexe /platform:x64 /optimize+ /codepage:65001 /out:dist\PDF_Input_Diagnostic_v1.0.exe /reference:System.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll Program.cs
exit /b %ERRORLEVEL%
