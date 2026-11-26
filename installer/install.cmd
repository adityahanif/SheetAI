@echo off
rem Installs the SheetAI add-in for Excel on Windows, for the current user only (no admin rights needed).
rem It copies manifest.xml to %LOCALAPPDATA%\SheetAI and registers it with Office.
setlocal
set "DEST=%LOCALAPPDATA%\SheetAI"
set "KEY=HKCU\Software\Microsoft\Office\16.0\WEF\Developer"
set "ID=178e2617-d2f6-4b3d-ad27-6fe0f46332e6"

if not exist "%~dp0manifest.xml" (
  echo manifest.xml was not found next to install.cmd. Unzip the whole folder first.
  goto :fail
)
if not exist "%DEST%" mkdir "%DEST%" || goto :fail
copy /y "%~dp0manifest.xml" "%DEST%\manifest.xml" >nul || goto :fail
reg add "%KEY%" /v "%ID%" /t REG_SZ /d "%DEST%\manifest.xml" /f >nul || goto :fail

echo.
echo SheetAI is installed.
echo Close Excel completely, open it again, then click Home ^> SheetAI.
echo.
pause
exit /b 0

:fail
echo.
echo Installation failed.
pause
exit /b 1
