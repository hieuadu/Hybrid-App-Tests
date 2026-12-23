@echo off
setlocal
cd /d "%~dp0"
set "CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if not exist "%CSC%" (
  echo .NET Framework 4.x 64-bit C# compiler not found.
  exit /b 1
)
if not exist dist mkdir dist
"%CSC%" /nologo /target:winexe /platform:x64 /optimize+ /codepage:65001 /win32manifest:app.manifest /reference:System.dll /reference:System.Core.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll /reference:Microsoft.CSharp.dll /out:dist\Office_COM_Roundtrip_v1.1.0.exe Program.cs OfficeCom.cs ExtraCom.cs
if errorlevel 1 exit /b 1
exit /b 0
