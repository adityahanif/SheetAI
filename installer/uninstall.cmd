@echo off
rem Removes the SheetAI add-in registered by install.cmd.
setlocal
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "178e2617-d2f6-4b3d-ad27-6fe0f46332e6" /f >nul 2>&1
if exist "%LOCALAPPDATA%\SheetAI" rmdir /s /q "%LOCALAPPDATA%\SheetAI"
echo.
echo SheetAI has been removed. Restart Excel.
echo.
pause
