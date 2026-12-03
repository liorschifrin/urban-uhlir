@echo off
rem Removes the Urban Uhlir Product Search add-in from Excel for this Windows user.
title Uninstall Urban Uhlir Product Search
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "{{ADDIN_ID}}" /f >nul 2>&1
echo.
echo  The Urban Uhlir Product Search add-in is removed. Restart Excel to finish.
echo  You can now delete this folder.
echo.
pause
