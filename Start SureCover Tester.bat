@echo off
setlocal
set "SCRIPT=%~dp0SureCoverTester.ps1"
set "LOG=%TEMP%\SureCoverTester.log"

if not exist "%SCRIPT%" (
    echo SureCoverTester.ps1 was not found next to this file.
    echo.
    echo If you opened this from inside a ZIP file, right-click the ZIP,
    echo choose "Extract All...", and run "Start SureCover Tester.bat" from the extracted folder.
    echo.
    pause
    exit /b 1
)

rem Run in this window (it is hidden while the app is open) so that any start-up error is captured.
powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File "%SCRIPT%" 2> "%LOG%"
if errorlevel 1 (
    start "" notepad.exe "%LOG%"
)
