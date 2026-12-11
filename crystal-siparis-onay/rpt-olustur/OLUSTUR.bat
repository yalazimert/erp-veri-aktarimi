@echo off
setlocal
cd /d "%~dp0"
set "XML=%~1"
set "BOS=%~2"
if "%XML%"=="" set "XML=%~dp0ornek-veri.xml"

set "CSC64=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
set "CSC32=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe"
set "REFS=/r:Microsoft.CSharp.dll /r:System.Data.dll /r:System.Xml.dll /r:System.Core.dll"

echo Derleniyor...
if exist "%CSC64%" "%CSC64%" /nologo /platform:x64 /out:RptOlustur_x64.exe %REFS% RptOlustur.cs
"%CSC32%" /nologo /platform:x86 /out:RptOlustur_x86.exe %REFS% RptOlustur.cs

if exist RptOlustur_x64.exe (
  echo.
  echo === 64 bit deneniyor ===
  if defined BOS (RptOlustur_x64.exe "%XML%" "%BOS%") else (RptOlustur_x64.exe "%XML%")
  if not errorlevel 1 goto bitti
  echo.
  echo === 64 bit olmadi, 32 bit deneniyor ===
)
if defined BOS (RptOlustur_x86.exe "%XML%" "%BOS%") else (RptOlustur_x86.exe "%XML%")

:bitti
echo.
pause
