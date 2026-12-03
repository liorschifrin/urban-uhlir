@echo off
rem Installs the Urban Uhlir Product Search add-in for Excel, for this Windows user only.
rem It adds one registry entry that tells Excel where manifest.xml is.
setlocal
set "MANIFEST=%~dp0manifest.xml"
title Install Urban Uhlir Product Search

echo "%~dp0" | find /i "\AppData\Local\Temp\" >nul && goto inzip
if not exist "%MANIFEST%" goto missing

reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "{{ADDIN_ID}}" /t REG_SZ /d "%MANIFEST%" /f >nul
if errorlevel 1 goto failed

echo.
echo  Done. The Urban Uhlir Product Search add-in is installed for Excel.
echo.
echo  Next:
echo    1. Close Excel completely if it is open.
echo    2. Open "Product Search test.xlsx" from this folder.
echo.
echo  Keep this folder where it is: Excel reads the add-in from here.
echo.
pause
exit /b 0

:inzip
echo.
echo  This is running from inside the zip file, which does not work.
echo  Right-click the zip file, choose "Extract All...", then run
echo  "Install for Windows.cmd" from the extracted folder.
echo.
pause
exit /b 1

:missing
echo.
echo  manifest.xml was not found next to this file.
echo  Extract the whole zip file first, then run this again from that folder.
echo.
pause
exit /b 1

:failed
echo.
echo  Installing failed: Windows did not allow the registry change.
echo.
pause
exit /b 1
